# app.py
import io
import os
import re
import csv
import json
import zipfile
import tempfile
import traceback

import streamlit as st
from pptx import Presentation
from openai import OpenAI
from notion_client import Client as NotionClient

# ─────────────────────────────────────────────────────────────
# 0. 설정값 / 상수
# ─────────────────────────────────────────────────────────────
st.set_page_config(page_title="온라인 세미나 영문화 파이프라인", page_icon="🎙️", layout="wide")

AUDIO_EXTS = {"m4a", "mp3", "wav", "mpa", "aac", "wma"}
MAX_TEXT = 2000  # Notion rich_text 항목당 최대 길이

# 모델이 반환하는 등급 토큰 → Notion select 옵션명(정확히 일치해야 함)
GRADE_MAP = {
    "없음": "없음",
    "A": "A (필러)",
    "B": "B (표현차이)",
    "C": "C (내용차이)",
}

# 상태(status) 옵션명
STATUS_STT = "STT+클린완료"
STATUS_DIFF = "Diff완료"

CLEAN_SYSTEM = (
    "너는 한국어 STT 전사 후처리기다. 입력된 전사문에서 의미를 절대 바꾸지 말고, "
    "'음', '어', '그' 같은 필러와 중복 발화, 명백한 오탈자만 정리해 자연스러운 문장으로 만들어라. "
    "내용 추가/삭제/요약 금지. 결과 텍스트만 출력."
)

DIFF_SYSTEM = (
    "너는 온라인 세미나 대본 검수 AI다. 같은 슬라이드의 '원본 대본(노트)'과 '실제 녹음 전사'를 비교한다.\n"
    "원칙: 실제 녹음이 사실 기준(ground truth)이다. 대본은 보정 대상이며, 명백한 말실수만 대본으로 정정한다.\n"
    "차이를 다음 등급으로 분류한다:\n"
    "- 없음: 사실상 동일\n"
    "- A: 의미 없는 필러/군더더기 차이뿐\n"
    "- B: 어순·어투만 다르고 의미 동일\n"
    "- C: 정보가 추가/삭제/수정됨 (사람 검수 필요)\n"
    "확정 KR 대본은 녹음을 기준으로 대본을 반영해 자연스럽게 병합하되, 없는 내용을 지어내지 마라.\n"
    "C등급이면 kr_final 앞에 '[검수요망] '을 붙여라.\n"
    'JSON만 출력: {"grade":"없음|A|B|C","summary":"한줄 차이요약","needs_review":true|false,"kr_final":"확정 KR 대본"}'
)


# ─────────────────────────────────────────────────────────────
# 1. 에셋 추출 (슬라이드 노트 + 녹음 오디오)
# ─────────────────────────────────────────────────────────────
def extract_assets(pptx_bytes: bytes, workdir: str):
    """python-pptx로 슬라이드별 노트와 임베드 오디오를 추출한다.
    오디오는 슬라이드 객체의 관계(rels)에서 직접 찾으므로 노트와 슬라이드 번호가 정확히 매칭된다."""
    audio_dir = os.path.join(workdir, "audio")
    os.makedirs(audio_dir, exist_ok=True)

    prs = Presentation(io.BytesIO(pptx_bytes))
    rows = []
    for i, slide in enumerate(prs.slides, start=1):
        # 노트(대본)
        notes = ""
        if slide.has_notes_slide:
            notes = (slide.notes_slide.notes_text_frame.text or "").strip()

        # 오디오
        audio_path, audio_name = None, ""
        for rel in slide.part.rels.values():
            if rel.is_external:
                continue
            if ("audio" in rel.reltype) or ("media" in rel.reltype):
                part = rel.target_part
                ext = str(part.partname).split(".")[-1].lower()
                if ext in AUDIO_EXTS:
                    audio_name = f"slide_{i:02d}.{ext}"
                    audio_path = os.path.join(audio_dir, audio_name)
                    with open(audio_path, "wb") as f:
                        f.write(part.blob)
                    break

        rows.append({
            "슬라이드 번호": i,
            "슬라이드": f"슬라이드 {i:02d}",
            "원본 대본(노트)": notes,
            "녹음 파일": audio_name,
            "_audio_path": audio_path,
            "STT 전사(원본)": "",
            "클린 전사": "",
            "길이(초)": None,
            "차이 등급": "",
            "Diff 요약": "",
            "검수 필요": False,
            "확정 KR 대본": "",
        })
    return rows


# ─────────────────────────────────────────────────────────────
# 2. STT 전사 (+ 세그먼트 타임스탬프 저장) & 후처리
# ─────────────────────────────────────────────────────────────
def transcribe(client: OpenAI, audio_path: str, notes: str, seg_dir: str, slide_no: int):
    with open(audio_path, "rb") as f:
        resp = client.audio.transcriptions.create(
            model="whisper-1",
            file=f,
            language="ko",
            prompt=(notes or "")[:900],          # 슬라이드 대본으로 용어 편향
            response_format="verbose_json",
            temperature=0,
        )
    text = (resp.text or "").strip()
    # 세그먼트 타임스탬프 별도 저장 (슬라이드 내부 상대 시간)
    segments = getattr(resp, "segments", None) or []
    seg_list = []
    for s in segments:
        seg_list.append({
            "id": getattr(s, "id", None),
            "start": getattr(s, "start", None),
            "end": getattr(s, "end", None),
            "text": getattr(s, "text", ""),
        })
    os.makedirs(seg_dir, exist_ok=True)
    with open(os.path.join(seg_dir, f"slide_{slide_no:02d}.json"), "w", encoding="utf-8") as f:
        json.dump(seg_list, f, ensure_ascii=False, indent=2)

    duration = getattr(resp, "duration", None)
    return text, duration


def clean_transcript(client: OpenAI, raw: str) -> str:
    if not raw.strip():
        return ""
    resp = client.chat.completions.create(
        model="gpt-4o-mini",
        temperature=0,
        messages=[
            {"role": "system", "content": CLEAN_SYSTEM},
            {"role": "user", "content": raw},
        ],
    )
    return resp.choices[0].message.content.strip()


# ─────────────────────────────────────────────────────────────
# 3. Diff 비교/분류 (레이어 1 — AI 1차 자동 처리)
# ─────────────────────────────────────────────────────────────
def diff_classify(client: OpenAI, row: dict, model: str = "gpt-4o") -> dict:
    user = (
        f"[원본 대본(노트)]\n{row.get('원본 대본(노트)','')}\n\n"
        f"[실제 녹음 전사(클린)]\n{row.get('클린 전사','')}"
    )
    resp = client.chat.completions.create(
        model=model,
        temperature=0,
        response_format={"type": "json_object"},
        messages=[
            {"role": "system", "content": DIFF_SYSTEM},
            {"role": "user", "content": user},
        ],
    )
    data = json.loads(resp.choices[0].message.content)
    grade = str(data.get("grade", "")).strip()
    return {
        "차이 등급": GRADE_MAP.get(grade, ""),
        "Diff 요약": str(data.get("summary", "")).strip(),
        "검수 필요": bool(data.get("needs_review", grade == "C")),
        "확정 KR 대본": str(data.get("kr_final", "")).strip(),
    }


# ─────────────────────────────────────────────────────────────
# 4. Notion 기록 (upsert: 슬라이드 번호 기준)
# ─────────────────────────────────────────────────────────────
def _rt(text: str):
    return [{"type": "text", "text": {"content": (text or "")[:MAX_TEXT]}}]


def _build_properties(row: dict, did_diff: bool) -> dict:
    props = {
        "슬라이드": {"title": _rt(row.get("슬라이드", ""))},
        "슬라이드 번호": {"number": row.get("슬라이드 번호")},
        "원본 대본(노트)": {"rich_text": _rt(row.get("원본 대본(노트)", ""))},
        "STT 전사(원본)": {"rich_text": _rt(row.get("STT 전사(원본)", ""))},
        "클린 전사": {"rich_text": _rt(row.get("클린 전사", ""))},
        "녹음 파일": {"rich_text": _rt(row.get("녹음 파일", ""))},
        "검수 필요": {"checkbox": bool(row.get("검수 필요", False))},
        "Diff 요약": {"rich_text": _rt(row.get("Diff 요약", ""))},
        "확정 KR 대본": {"rich_text": _rt(row.get("확정 KR 대본", ""))},
        "상태": {"status": {"name": STATUS_DIFF if did_diff else STATUS_STT}},
    }
    if row.get("길이(초)") is not None:
        props["길이(초)"] = {"number": round(float(row["길이(초)"]), 1)}
    if row.get("차이 등급"):
        props["차이 등급"] = {"select": {"name": row["차이 등급"]}}
    return props


def resolve_data_source_id(notion: NotionClient, db_id: str) -> str:
    """최신 Notion API(2025-09-03~)는 DB가 여러 data source를 가질 수 있어,
    쿼리/생성 시 database_id 대신 data_source_id를 사용한다."""
    db = notion.databases.retrieve(db_id)
    sources = db.get("data_sources") or []
    if not sources:
        raise RuntimeError("이 데이터베이스에서 data source를 찾지 못했습니다.")
    return sources[0]["id"]


def _query_ds(notion: NotionClient, dsid: str, filt: dict) -> dict:
    """설치된 notion-client 버전에 상관없이 data source를 쿼리한다."""
    if hasattr(notion, "data_sources"):
        return notion.data_sources.query(data_source_id=dsid, filter=filt)
    # 폴백: 저수준 요청
    return notion.request(path=f"data_sources/{dsid}/query", method="POST", body={"filter": filt})


def push_to_notion(notion: NotionClient, dsid: str, row: dict, did_diff: bool):
    """슬라이드 번호로 기존 행을 찾아 있으면 update, 없으면 create."""
    q = _query_ds(notion, dsid,
                  {"property": "슬라이드 번호", "number": {"equals": row["슬라이드 번호"]}})
    props = _build_properties(row, did_diff)
    if q.get("results"):
        page_id = q["results"][0]["id"]
        notion.pages.update(page_id=page_id, properties=props)
        return "updated"
    else:
        notion.pages.create(
            parent={"type": "data_source_id", "data_source_id": dsid},
            properties=props,
        )
        return "created"


# ─────────────────────────────────────────────────────────────
# 5. 산출물 (master.csv / assets.zip)
# ─────────────────────────────────────────────────────────────
CSV_COLS = ["슬라이드 번호", "슬라이드", "원본 대본(노트)", "STT 전사(원본)",
            "클린 전사", "차이 등급", "Diff 요약", "검수 필요", "확정 KR 대본",
            "길이(초)", "녹음 파일"]


def make_csv(rows) -> bytes:
    buf = io.StringIO()
    w = csv.DictWriter(buf, fieldnames=CSV_COLS, extrasaction="ignore")
    w.writeheader()
    for r in rows:
        w.writerow({k: r.get(k, "") for k in CSV_COLS})
    return buf.getvalue().encode("utf-8-sig")


def make_zip(workdir: str, csv_bytes: bytes) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("master.csv", csv_bytes)
        for root, _, files in os.walk(workdir):
            for fn in files:
                fp = os.path.join(root, fn)
                arc = os.path.relpath(fp, workdir)
                z.write(fp, arcname=arc)
    return buf.getvalue()


# ─────────────────────────────────────────────────────────────
# UI
# ─────────────────────────────────────────────────────────────
st.title("🎙️ 온라인 세미나 영문화 파이프라인 (1~3단계)")

with st.sidebar:
    st.header("옵션")
    run_diff = st.checkbox("3단계 AI Diff 분류 실행", value=True)
    diff_model = st.selectbox("Diff 판정 모델", ["gpt-4o", "gpt-4o-mini"], index=0,
                              help="판단 품질은 gpt-4o 권장, 비용 절감은 mini")
    write_to_notion = st.checkbox("Notion DB에 기록", value=True)
    st.caption("Secrets: OPENAI_API_KEY / NOTION_TOKEN / NOTION_DB_ID")

uploaded = st.file_uploader("온라인 세미나 PPTX 업로드", type=["pptx"])
run = st.button("🚀 파이프라인 실행", type="primary", disabled=uploaded is None)

if run and uploaded is not None:
    # 키 확인
    try:
        openai_key = st.secrets["OPENAI_API_KEY"]
    except Exception:
        st.error("OPENAI_API_KEY가 Secrets에 없습니다.")
        st.stop()

    client = OpenAI(api_key=openai_key)
    workdir = tempfile.mkdtemp(prefix="seminar_")
    seg_dir = os.path.join(workdir, "segments")

    # ── 1단계: 추출
    st.subheader("① 에셋 추출")
    rows = extract_assets(uploaded.read(), workdir)
    st.write(f"슬라이드 {len(rows)}개 추출 완료 "
             f"(오디오 {sum(1 for r in rows if r['_audio_path'])}개)")

    # ── 2단계: STT + 후처리
    st.subheader("② STT 전사 + 후처리")
    prog = st.progress(0.0)
    for idx, r in enumerate(rows):
        if r["_audio_path"]:
            try:
                text, dur = transcribe(client, r["_audio_path"], r["원본 대본(노트)"],
                                       seg_dir, r["슬라이드 번호"])
                r["STT 전사(원본)"] = text
                r["길이(초)"] = dur
                r["클린 전사"] = clean_transcript(client, text)
            except Exception as e:
                st.error(f"슬라이드 {r['슬라이드 번호']} 전사 실패: {e}")
        prog.progress((idx + 1) / len(rows))

    # ── 3단계: Diff 분류
    if run_diff:
        st.subheader("③ Diff 비교/분류")
        prog2 = st.progress(0.0)
        for idx, r in enumerate(rows):
            if r["클린 전사"] or r["원본 대본(노트)"]:
                try:
                    r.update(diff_classify(client, r, model=diff_model))
                except Exception as e:
                    st.error(f"슬라이드 {r['슬라이드 번호']} Diff 실패: {e}")
            prog2.progress((idx + 1) / len(rows))

    # ── 산출물 계산 후 session_state에 저장
    #    (다운로드 버튼 클릭 시 Streamlit이 스크립트를 재실행하는데,
    #     결과를 session_state에 넣어두면 재실행에도 두 버튼이 모두 유지된다.)
    csv_bytes = make_csv(rows)
    zip_bytes = make_zip(workdir, csv_bytes)
    preview_cols = ["슬라이드 번호", "차이 등급", "검수 필요", "Diff 요약",
                    "클린 전사", "확정 KR 대본"]
    st.session_state["results"] = {
        "csv": csv_bytes,
        "zip": zip_bytes,
        "preview": [{k: r.get(k, "") for k in preview_cols} for r in rows],
    }

    # ── 4: Notion 기록 (에러 메시지 표시 포함)
    if write_to_notion:
        st.subheader("④ Notion DB 기록")

        # 4-0. 사전 연결 점검
        token = st.secrets.get("NOTION_TOKEN")
        db_id = st.secrets.get("NOTION_DB_ID")
        if not token or not db_id:
            st.error("NOTION_TOKEN 또는 NOTION_DB_ID가 Secrets에 없습니다.")
        else:
            notion = NotionClient(auth=token)
            # 연결/토큰/DB ID 즉시 검증
            try:
                dsid = resolve_data_source_id(notion, db_id)
                st.success("Notion DB 연결 확인 완료 ✅")
            except Exception as e:
                st.error(
                    "Notion DB에 접근하지 못했습니다. 아래를 확인하세요:\n"
                    "1) DB ··· → 연결(Connections)에 통합이 추가되었는지\n"
                    "2) NOTION_DB_ID가 뷰가 아닌 DB URL의 32자리인지\n"
                    "3) NOTION_TOKEN(ntn_...)이 올바른지"
                )
                st.exception(e)               # 전체 traceback 표시
                st.stop()

            # 4-1. 슬라이드별 기록 (개별 성공/실패 표시)
            ok, fail = 0, 0
            for r in rows:
                try:
                    result = push_to_notion(notion, dsid, r, did_diff=run_diff)
                    ok += 1
                except Exception as e:
                    fail += 1
                    st.error(f"슬라이드 {r.get('슬라이드 번호')} 기록 실패: {e}")
                    with st.expander(f"슬라이드 {r.get('슬라이드 번호')} 상세 오류"):
                        st.code("".join(traceback.format_exception(type(e), e, e.__traceback__)))
            if fail == 0:
                st.success(f"Notion 기록 완료 ✅ (총 {ok}건)")
            else:
                st.warning(f"Notion 기록: 성공 {ok} / 실패 {fail} — 위 오류 메시지를 확인하세요.")

    st.balloons()


# ─────────────────────────────────────────────────────────────
# 결과 미리보기 & 다운로드
#   if run 블록 '밖'에서 렌더링한다. 다운로드 버튼을 누르면 스크립트가
#   재실행되고 run=False가 되어 위 처리 블록은 건너뛰지만, 아래 블록은
#   session_state에 저장된 결과로 매번 다시 그려지므로 두 파일 모두
#   연속해서 내려받을 수 있다.
# ─────────────────────────────────────────────────────────────
if "results" in st.session_state:
    res = st.session_state["results"]
    st.subheader("결과 미리보기 & 다운로드")
    st.dataframe(res["preview"], use_container_width=True)
    c1, c2 = st.columns(2)
    with c1:
        st.download_button("⬇️ master.csv 다운로드", data=res["csv"],
                           file_name="master.csv", mime="text/csv", key="dl_csv")
    with c2:
        st.download_button("⬇️ assets.zip 다운로드", data=res["zip"],
                           file_name="assets.zip", mime="application/zip", key="dl_zip")
