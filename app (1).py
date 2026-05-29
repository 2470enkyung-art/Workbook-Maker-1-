import os
import re
from io import BytesIO
from pathlib import Path
from tempfile import NamedTemporaryFile

import streamlit as st
from PyPDF2 import PdfReader
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


# =========================
# 1. 텍스트 정리 함수
# =========================
def clean_xml_text(text: str) -> str:
    """Word 문서에 넣을 수 없는 제어문자를 제거합니다."""
    if text is None:
        return ""
    return re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", text)


def normalize_pdf_text(text: str) -> str:
    """PDF에서 추출된 줄바꿈, 하이픈 줄나눔, 공백을 정리합니다."""
    text = clean_xml_text(text)
    text = text.replace("\r", "\n")
    text = re.sub(r"-\s*\n\s*", "", text)            # exam-\nple → example
    text = re.sub(r"(?<![.!?])\n(?=\S)", " ", text)  # 문장 중간 줄바꿈 제거
    text = re.sub(r"\n{2,}", "\n\n", text)
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def extract_text_from_pdf_file(pdf_file) -> str:
    """Streamlit에서 업로드한 PDF 파일에서 텍스트를 추출합니다."""
    reader = PdfReader(pdf_file, strict=False)
    pages = []
    for page in reader.pages:
        text = page.extract_text() or ""
        text = normalize_pdf_text(text)
        if text:
            pages.append(text)
    return "\n\n".join(pages)


# =========================
# 2. 문장 분리 / 끊어읽기 함수
# =========================
def split_into_sentences(text: str) -> list[str]:
    """영어 문장을 대략적으로 분리합니다. 약어 때문에 100% 완벽하지는 않을 수 있습니다."""
    text = re.sub(r"\s+", " ", text).strip()
    if not text:
        return []

    protected = {
        "Mr.": "Mr<DOT>", "Mrs.": "Mrs<DOT>", "Ms.": "Ms<DOT>", "Dr.": "Dr<DOT>",
        "Prof.": "Prof<DOT>", "e.g.": "e<DOT>g<DOT>", "i.e.": "i<DOT>e<DOT>",
        "U.S.": "U<DOT>S<DOT>", "U.K.": "U<DOT>K<DOT>", "etc.": "etc<DOT>",
    }
    for k, v in protected.items():
        text = text.replace(k, v)

    parts = re.split(r"(?<=[.!?])\s+(?=[A-Z0-9\"'])", text)

    sentences = []
    for part in parts:
        for k, v in protected.items():
            part = part.replace(v, k)
        part = part.strip()
        if part:
            sentences.append(part)
    return sentences


def chunk_sentence(sentence: str) -> str:
    """학습용 끊어읽기 표시를 만듭니다. 의미 단위가 될 만한 지점에 / 를 넣습니다."""
    s = re.sub(r"\s+", " ", sentence.strip())

    # 쉼표, 세미콜론, 콜론 뒤에서 끊기
    s = re.sub(r"([,;:])\s+", r"\1 / ", s)

    # 접속사 / 종속접속사 / 관계사 앞에서 끊기
    boundaries = [
        "because", "although", "though", "while", "when", "before", "after", "if", "unless",
        "as", "since", "so that", "in order to", "but", "and", "or", "yet", "so",
        "which", "who", "whom", "whose", "that", "where", "whereas",
    ]
    pattern = r"\s+(?=(" + "|".join(map(re.escape, boundaries)) + r")\b)"
    s = re.sub(pattern, " / ", s, flags=re.IGNORECASE)

    # 긴 전치사구 앞에서 일부 끊기
    prep_phrases = ["in", "on", "at", "for", "from", "with", "without", "through", "between", "among", "during"]
    pattern = r"(?<!/)\s+(?=(" + "|".join(prep_phrases) + r")\s+(the|a|an|this|that|these|those|their|his|her|our|my)\b)"
    s = re.sub(pattern, " / ", s, flags=re.IGNORECASE)

    # 중복 슬래시 정리
    s = re.sub(r"\s*/\s*/\s*", " / ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


# =========================
# 3. 한국어 번역 함수
# =========================
def get_openai_api_key(user_key: str | None) -> str | None:
    """사용자가 입력한 키, Streamlit secrets, 환경변수 순서로 API 키를 찾습니다."""
    if user_key:
        return user_key.strip()

    try:
        if "OPENAI_API_KEY" in st.secrets:
            return st.secrets["OPENAI_API_KEY"]
    except Exception:
        pass

    return os.environ.get("OPENAI_API_KEY")


def translate_sentences_openai(sentences: list[str], api_key: str | None, model_name: str, max_sentences_per_call: int = 15) -> list[str]:
    """OpenAI API를 이용해 문장별 한국어 해석을 생성합니다. API 키가 없으면 빈칸을 반환합니다."""
    if not api_key:
        return ["" for _ in sentences]

    try:
        from openai import OpenAI
        client = OpenAI(api_key=api_key)
    except Exception as e:
        st.warning(f"openai 패키지를 불러오지 못해 번역 없이 진행합니다: {e}")
        return ["" for _ in sentences]

    translations = []
    progress = st.progress(0, text="한국어 해석 생성 중...")

    for start in range(0, len(sentences), max_sentences_per_call):
        batch = sentences[start:start + max_sentences_per_call]
        numbered = "\n".join([f"{i + 1}. {s}" for i, s in enumerate(batch)])
        prompt = f"""다음 영어 문장들을 한국어 학습용 해석으로 자연스럽게 번역하세요.
규칙:
- 번호를 유지하세요.
- 원문에 없는 내용을 추가하지 마세요.
- 너무 의역하지 말고 영어 학습자가 구조를 확인할 수 있게 번역하세요.

{numbered}"""

        try:
            response = client.chat.completions.create(
                model=model_name,
                messages=[{"role": "user", "content": prompt}],
                temperature=0.2,
            )
            content = response.choices[0].message.content.strip()
            batch_trans = []
            for line in content.splitlines():
                line = line.strip()
                m = re.match(r"^\d+[.)]\s*(.*)$", line)
                if m:
                    batch_trans.append(m.group(1).strip())

            if len(batch_trans) != len(batch):
                batch_trans = batch_trans[:len(batch)] + [""] * (len(batch) - len(batch_trans))
            translations.extend(batch_trans)

        except Exception as e:
            st.warning(f"번역 중 오류가 발생했습니다. 일부 문장은 빈칸으로 처리합니다: {e}")
            translations.extend(["" for _ in batch])

        progress.progress(min((start + len(batch)) / len(sentences), 1.0), text="한국어 해석 생성 중...")

    progress.empty()
    return translations


# =========================
# 4. DOCX 서식 함수
# =========================
def set_cell_shading(cell, fill: str):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_width(cell, width_cm: float):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_w = OxmlElement("w:tcW")
    tc_w.set(qn("w:w"), str(int(width_cm * 567)))
    tc_w.set(qn("w:type"), "dxa")
    tc_pr.append(tc_w)


def set_font(run, size=10, bold=False, color=None):
    run.font.name = "Calibri"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "맑은 고딕")
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)


def add_label_paragraph(cell, label: str, value: str = ""):
    p = cell.paragraphs[0] if cell.paragraphs else cell.add_paragraph()
    p.paragraph_format.space_after = Pt(3)
    if label:
        r = p.add_run(label)
        set_font(r, size=9, bold=True, color=(80, 80, 80))
    if value:
        r2 = p.add_run(value)
        set_font(r2, size=10)


def add_answer_lines(cell, count=2):
    for _ in range(count):
        p = cell.add_paragraph("____________________________________________________________")
        p.paragraph_format.space_after = Pt(2)
        for run in p.runs:
            set_font(run, size=9, color=(150, 150, 150))


# =========================
# 5. 워크북 생성 함수
# =========================
def make_workbook_docx(sentences: list[str], translations: list[str], title: str) -> BytesIO:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(1.5)
    section.right_margin = Cm(1.5)

    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = h.add_run(title)
    set_font(r, size=16, bold=True)

    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = info.add_run(f"총 {len(sentences)}문장 | 원문 · 끊어읽기 · 한국어 해석 · 필기 공간")
    set_font(r, size=9, color=(100, 100, 100))

    doc.add_paragraph()

    for idx, sentence in enumerate(sentences, start=1):
        table = doc.add_table(rows=4, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = "Table Grid"

        for row in table.rows:
            row.cells[0].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            row.cells[1].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_width(row.cells[0], 3.0)
            set_cell_width(row.cells[1], 15.0)

        labels = ["No.", "Original Sentence", "Chunk Reading", "Korean Translation"]
        values = [str(idx), sentence, chunk_sentence(sentence), translations[idx - 1]]

        for row_idx, (label, value) in enumerate(zip(labels, values)):
            left = table.cell(row_idx, 0)
            right = table.cell(row_idx, 1)
            set_cell_shading(left, "EDEDED")
            left.text = ""
            right.text = ""
            add_label_paragraph(left, label)
            add_label_paragraph(right, "", value)

        if not translations[idx - 1]:
            add_answer_lines(table.cell(3, 1), count=2)

        note = doc.add_paragraph()
        note.paragraph_format.space_after = Pt(8)
        r = note.add_run("Grammar / Vocabulary Notes: ")
        set_font(r, size=9, bold=True, color=(80, 80, 80))
        r = note.add_run("____________________________________________________________")
        set_font(r, size=9, color=(150, 150, 150))

    output = BytesIO()
    doc.save(output)
    output.seek(0)
    return output


# =========================
# 6. Streamlit 화면
# =========================
st.set_page_config(page_title="PDF 워크북 DOCX 생성기", page_icon="📘", layout="centered")

st.title("📘 PDF → 끊어읽기·해석 워크북 DOCX 생성기")
st.write("PDF를 업로드하면 문장별 원문, 끊어읽기, 한국어 해석, 필기 공간이 포함된 DOCX 워크북을 만듭니다.")

with st.sidebar:
    st.header("설정")
    auto_translate = st.checkbox("자동 한국어 해석 포함", value=False)
    model_name = st.text_input("OpenAI 모델명", value="gpt-4o-mini")
    user_api_key = st.text_input("OpenAI API Key", type="password", help="입력하지 않으면 Streamlit secrets 또는 환경변수 OPENAI_API_KEY를 사용합니다.")
    max_sentences = st.number_input("최대 처리 문장 수", min_value=1, max_value=500, value=120, step=10)

uploaded_pdf = st.file_uploader("PDF 파일을 업로드하세요", type=["pdf"])

if uploaded_pdf is not None:
    base_name = Path(uploaded_pdf.name).stem
    default_title = f"Reading Workbook: {base_name}"
    title = st.text_input("워크북 제목", value=default_title)

    if st.button("워크북 DOCX 만들기", type="primary"):
        try:
            with st.spinner("PDF에서 텍스트를 추출하는 중..."):
                raw_text = extract_text_from_pdf_file(uploaded_pdf)
                sentences = split_into_sentences(raw_text)

            if not sentences:
                st.error("PDF에서 문장을 추출하지 못했습니다. 스캔본 PDF라면 OCR 처리가 먼저 필요할 수 있습니다.")
                st.stop()

            if len(sentences) > max_sentences:
                st.info(f"총 {len(sentences)}개 문장 중 앞에서부터 {max_sentences}개 문장만 처리합니다.")
                sentences = sentences[:max_sentences]

            if auto_translate:
                api_key = get_openai_api_key(user_api_key)
                if not api_key:
                    st.warning("OpenAI API Key가 없어 한국어 해석은 빈칸으로 생성합니다.")
                    translations = ["" for _ in sentences]
                else:
                    translations = translate_sentences_openai(sentences, api_key, model_name)
            else:
                translations = ["" for _ in sentences]

            with st.spinner("DOCX 워크북을 생성하는 중..."):
                docx_file = make_workbook_docx(sentences, translations, title)

            output_name = f"{base_name}_workbook.docx"
            st.success(f"완료! {len(sentences)}개 문장을 처리했습니다.")
            st.download_button(
                label="DOCX 다운로드",
                data=docx_file,
                file_name=output_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )

            with st.expander("추출된 문장 미리보기"):
                for i, s in enumerate(sentences[:10], start=1):
                    st.write(f"{i}. {s}")
                if len(sentences) > 10:
                    st.write(f"... 외 {len(sentences) - 10}개")

        except Exception as e:
            st.error(f"오류가 발생했습니다: {e}")
else:
    st.info("PDF 파일을 업로드한 뒤 버튼을 눌러주세요.")
