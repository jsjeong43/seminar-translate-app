"""
온라인 세미나 영문화 파이프라인 — Streamlit 앱
PPTX 업로드 → 노트/오디오 추출 → Whisper STT → 후처리
→ [3단계 레이어1] AI Diff 분류(등급/요약/검수/확정초안) → Notion DB 기록
"""
import os, io, csv, re, json, zipfile, tempfile, shutil
import xml.etree.ElementTree as ET

import streamlit as st
from pptx import Presentation
from openai import OpenAI
from notion_client import Client as NotionClient

# ===================== 설정/시크릿 로드 =====================
st.set_page_config(page_title="세미나 영문화 파이프라인", page_icon="🎙️", layout="wide")
openai_client = OpenAI(api_key=st.secrets["OPENAI_API_KEY"])
AUDIO_EXT = r"\.(m4a|mp3|wav|mpa|aac|wma)$"

# 차이 등급 코드 → Notion select 옵션명 매핑
GRADE_MAP = {"없음": "없음", "A": "A (필러)", "B": "B (표현차이)", "C": "C (내용차이)"}

# ===================== [1단계] 에셋 추출 =====================
def extract_assets(pptx_bytes, workdir):
    audio_dir = os.path.join(workdir, "audio")
    os.makedirs(audio_dir, exist_ok=True)

    prs = Presentation(io.BytesIO(pptx_bytes))
    notes = {}
    for i, slide in enumerate(prs.slides, start=1):
        txt = ""
        if slide.has_notes_slide:
            txt = slide.notes_slide.notes_text_frame.text.strip()
        notes[i] = txt

    audio_map = {}
    with zipfile.ZipFile(io.BytesIO(pptx_bytes)) as z:
        rels_files = [n for n in z.namelist()
                      if re.match(r"ppt/slides/_rels/slide\d+\.xml\.rels", n)]
        for rels in rels_files:
            slide_no = int(re.search(r"slide(\d+)\.xml\.rels", rels).group(1))
            tree = ET.fromstring(z.read(rels))
            for rel in tree:
                target = rel.attrib.get("Target", "")
                if re.search(AUDIO_EXT, target, re.I):
                    media = os.path.basename(target)
                    ext = media.split(".")[-1]
                    out_name = f"slide_{slide_no:02d}.{ext}"
                    try:
                        with z.open(f"ppt/media/{media}") as src, \
                             open(os.path.join(audio_dir, out_name), "wb") as dst:
                            shutil.copyfileobj(src, dst)
                        audio_map[slide_no] = out_name
                    except KeyError:
                        pass

    rows = []
    for i in range(1, len(prs.slides) + 1):
        rows.append({
            "Slide#": i, "원본대본(노트)": notes.get(i, ""),
            "녹음파일": audio_map.get(i, "(없음)"),
            "STT전사": "", "클린전사": "", "차이등급": "", "Diff요약": "",
            "검수필요": False, "확정KR대본": "", "EN대본": "",
            "길이초": 0, "상태": "TODO"
        })
    return rows, audio_dir

# ===================== [2단계] STT + 세그먼트 + 후처리 =====================
def clean_transcript(raw_text):
    if not raw_text.strip():
        return ""
    resp = openai_client.chat.completions.create(
        model="gpt-4o-mini", temperature=0,
        messages=[
            {"role": "system", "content":
             "너는 한국어 음성 전사 정리 도우미다. 규칙: "
             "(1) '어','음','그','이제' 같은 의미 없는 필러와 반복어만 제거. "
             "(2) 문장부호와 띄어쓰기만 자연스럽게 정리. "
             "(3) 단어·수치·표현·정보는 절대 바꾸거나 추가·삭제하지 말 것. "
             "(4) 실제 발화 내용을 그대로 보존. 요약·의역 금지."},
            {"role": "user", "content": raw_text}])
    return resp.choices[0].message.content.strip()

def transcribe(row, audio_dir, seg_dir):
    audio_file = row["녹음파일"]
    if not audio_file or audio_file == "(없음)":
        return row
    path = os.path.join(audio_dir, audio_file)
    if not os.path.exists(path):
        return row

    with open(path, "rb") as audio:
        result = openai_client.audio.transcriptions.create(
            model="whisper-1", file=audio, language="ko",
            prompt=str(row["원본대본(노트)"])[:900],
            response_format="verbose_json", temperature=0)

    row["STT전사"] = result.text.strip()
    row["길이초"] = round(getattr(result, "duration", 0) or 0, 2)

    segs = [{"id": s.id, "start": round(s.start, 2),
             "end": round(s.end, 2), "text": s.text.strip()}
            for s in (result.segments or [])]
    os.makedirs(seg_dir, exist_ok=True)
    with open(os.path.join(seg_dir, f"slide_{int(row['Slide#']):02d}.json"),
              "w", encoding="utf-8") as sf:
        json.dump({"slide": row["Slide#"], "duration": row["길이초"],
                   "segments": segs}, sf, ensure_ascii=False, indent=2)

    row["클린전사"] = clean_transcript(row["STT전사"])
    row["상태"] = "STT+클린완료"
    return row

# ===================== [3단계 레이어1] AI Diff 분류 =====================
DIFF_SYSTEM = """너는 발표 대본 정합 검수자다.
[원본 대본]은 발표자가 미리 써둔 슬라이드 노트이고, [실제 녹음 전사]는 발표자가 실제로 말한 내용이다.
둘을 비교해 아래 JSON만 출력하라.

판정 규칙:
- grade "없음": 사실상 동일 (무시 가능한 차이도 없음)
- grade "A": 의미 없는 필러/군더더기 차이뿐 (내용 동일)
- grade "B": 어순·어투 등 표현만 다름, 의미·정보는 동일
- grade "C": 정보가 추가/삭제/수정됨 (수치·사례·설명 등 실질 내용 차이)

원칙:
- 실제 녹음을 '사실 기준(ground truth)'으로 삼는다. 발표자가 즉흥적으로 더한 유익한 내용은 확정본에 반영.
- 단, 명백한 말실수(사실·수치 오류)는 원본 대본으로 보정.
- 내용을 창작하지 말 것. 요약·의역 금지.

출력 JSON 키:
- "grade": "없음"|"A"|"B"|"C"
- "diff_summary": 차이를 1~2문장으로 (한국어). 차이 없으면 "차이 없음"
- "needs_review": grade가 "C"면 true, 아니면 false
- "final_kr_draft": 확정 한국어 대본. A·B·없음은 자연스러운 확정본. C는 최선의 초안(문장 앞에 "[검수요망] " 표기)
"""

def diff_classify(row, model="gpt-4o"):
    original = (row["원본대본(노트)"] or "").strip()
    spoken = (row["클린전사"] or "").strip()

    # 녹음이 없으면 비교 불가 → 원본 대본을 그대로 확정 초안으로
    if not spoken:
        row["차이등급"] = "없음"
        row["Diff요약"] = "녹음 없음 (원본 대본 사용)"
        row["검수필요"] = False
        row["확정KR대본"] = original
        row["상태"] = "Diff완료"
        return row

    resp = openai_client.chat.completions.create(
        model=model, temperature=0,
        response_format={"type": "json_object"},
        messages=[
            {"role": "system", "content": DIFF_SYSTEM},
            {"role": "user", "content":
             f"[원본 대본]\n{original}\n\n[실제 녹음 전사]\n{spoken}"}])

    try:
        data = json.loads(resp.choices[0].message.content)
    except Exception:
        data = {"grade": "C", "diff_summary": "파싱 실패-수동 확인 필요",
                "needs_review": True, "final_kr_draft": spoken}

    grade = data.get("grade", "C")
    row["차이등급"] = grade
    row["Diff요약"] = data.get("diff_summary", "")
    row["검수필요"] = bool(data.get("needs_review", grade == "C"))
    row["확정KR대본"] = data.get("final_kr_draft", "")
    row["상태"] = "Diff완료"
    return row

# ===================== Notion DB 기록 (upsert) =====================
def push_to_notion(rows):
    notion = NotionClient(auth=st.secrets["NOTION_TOKEN"])
    db_id = st.secrets["NOTION_DB_ID"]

    def rt(v): return [{"text": {"content": str(v)[:2000]}}]

    for row in rows:
        props = {
            "슬라이드":        {"title": rt(f"Slide {int(row['Slide#']):02d}")},
            "슬라이드 번호":    {"number": int(row["Slide#"])},
            "원본 대본(노트)":  {"rich_text": rt(row["원본대본(노트)"])},
            "STT 전사(원본)":  {"rich_text": rt(row["STT전사"])},
            "클린 전사":       {"rich_text": rt(row["클린전사"])},
            "녹음 파일":       {"rich_text": rt(row["녹음파일"])},
            "길이(초)":        {"number": row["길이초"]},
            "상태":           {"status": {"name": row["상태"]}},
        }
        # 3단계 결과가 있으면 함께 기록
        if row.get("차이등급"):
            props["차이 등급"] = {"select": {"name": GRADE_MAP.get(row["차이등급"], "C (내용차이)")}}
            props["Diff 요약"] = {"rich_text": rt(row.get("Diff요약", ""))}
            props["검수 필요"] = {"checkbox": bool(row.get("검수필요", False))}
            props["확정 KR 대본"] = {"rich_text": rt(row.get("확정KR대본", ""))}

        q = notion.databases.query(
            database_id=db_id,
            filter={"property": "슬라이드 번호", "number":
                    {"equals": int(row["Slide#"])}})
        if q["results"]:
            notion.pages.update(page_id=q["results"][0]["id"], properties=props)
        else:
            notion.pages.create(parent={"database_id": db_id}, properties=props)

# ===================== 유틸: CSV/ZIP =====================
def make_csv(rows):
    header = ["Slide#", "원본대본(노트)", "녹음파일", "STT전사", "클린전사",
              "차이등급", "Diff요약", "검수필요", "확정KR대본", "EN대본",
              "길이초", "상태"]
    buf = io.StringIO()
    w = csv.DictWriter(buf, fieldnames=header, extrasaction="ignore")
    w.writeheader(); w.writerows(rows)
    return buf.getvalue().encode("utf-8-sig")

def make_zip(workdir):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for root, _, files in os.walk(workdir):
            for f in files:
                full = os.path.join(root, f)
                zf.write(full, os.path.relpath(full, workdir))
    buf.seek(0)
    return buf.getvalue()

# ===================== UI =====================
st.title("🎙️ 온라인 세미나 영문화 파이프라인")
st.caption("PPTX → 대본/오디오 추출 → Whisper 전사 → 후처리 → AI Diff 분류 → Notion 기록")

with st.sidebar:
    st.header("옵션")
    do_diff = st.checkbox("3단계 AI Diff 분류 실행", value=True)
    diff_model = st.selectbox("Diff 판정 모델", ["gpt-4o", "gpt-4o-mini"], index=0,
                              help="판단 품질은 gpt-4o 권장, 비용 절감은 mini")
    do_notion = st.checkbox("Notion DB에 기록", value=True)
    st.info("secrets: OPENAI_API_KEY / NOTION_TOKEN / NOTION_DB_ID")

uploaded = st.file_uploader("온라인 세미나 PPTX 업로드", type=["pptx"])

if uploaded and st.button("🚀 파이프라인 실행", type="primary"):
    pptx_bytes = uploaded.read()
    workdir = tempfile.mkdtemp()
    seg_dir = os.path.join(workdir, "segments")

    with st.status("실행 중...", expanded=True) as status:
        st.write("① 대본·오디오 추출 중...")
        rows, audio_dir = extract_assets(pptx_bytes, workdir)
        st.write(f"→ 슬라이드 {len(rows)}개 / 오디오 "
                 f"{sum(1 for r in rows if r['녹음파일'] != '(없음)')}개")

        st.write("② Whisper 전사 + 세그먼트 + 후처리 중...")
        prog = st.progress(0)
        for idx, row in enumerate(rows):
            transcribe(row, audio_dir, seg_dir)
            prog.progress((idx + 1) / len(rows))

        if do_diff:
            st.write(f"③ AI Diff 분류 중... (모델: {diff_model})")
            prog2 = st.progress(0)
            for idx, row in enumerate(rows):
                diff_classify(row, model=diff_model)
                prog2.progress((idx + 1) / len(rows))
            c_cnt = sum(1 for r in rows if r["차이등급"] == "C")
            st.write(f"→ 분류 완료 / 검수 필요(C등급): {c_cnt}개")

        if do_notion:
            st.write("④ Notion DB 기록 중...")
            try:
                push_to_notion(rows)
                st.write("→ Notion 기록 완료")
            except Exception as e:
                st.error(f"Notion 기록 실패: {e}")

        status.update(label="✅ 완료!", state="complete")

    # 결과 미리보기 + 다운로드
    st.subheader("결과 미리보기")
    st.dataframe(
        [{"Slide": r["Slide#"], "등급": r["차이등급"], "검수": "⚠️" if r["검수필요"] else "",
          "Diff요약": r["Diff요약"][:60], "확정KR": r["확정KR대본"][:60]} for r in rows],
        use_container_width=True)

    if do_diff:
        review_rows = [r for r in rows if r["검수필요"]]
        if review_rows:
            st.warning(f"사람 검수가 필요한 C등급 슬라이드: "
                       f"{', '.join('Slide '+str(r['Slide#']) for r in review_rows)}")

    c1, c2 = st.columns(2)
    c1.download_button("📄 master.csv 다운로드", make_csv(rows), "master.csv", "text/csv")
    c2.download_button("📦 오디오+세그먼트 ZIP", make_zip(workdir),
                       "assets.zip", "application/zip")
