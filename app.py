import html
import re
from dataclasses import dataclass
from typing import List, Optional
from urllib.parse import quote_plus

import streamlit as st

try:
    import docx  # python-docx
except Exception:
    docx = None

try:
    from pypdf import PdfReader
except Exception:
    PdfReader = None


LAW_SEARCH_URL = "https://www.law.go.kr/lsSc.do?menuId=1&subMenuId=15&query="


@dataclass
class Citation:
    raw: str
    law_name: str
    article: str
    paragraph: Optional[str]
    item: Optional[str]
    link: str


PATTERN = re.compile(
    r"(?P<law>(?:[가-힣A-Za-z0-9\s\(\)·ㆍ\-]+?(?:법|법률|규정|규칙|지침|훈령|예규|고시|조례)(?:\s*시행(?:령|규칙))?)|(?:동법(?:\s*시행(?:령|규칙))?)|(?:같은\s*법(?:\s*시행(?:령|규칙))?))\s*"
    r"제\s*(?P<article>\d+)\s*조(?:의\s*(?P<sub>\d+))?\s*"
    r"(?:제\s*(?P<paragraph>\d+)\s*항)?\s*"
    r"(?:제\s*(?P<item>\d+)\s*호)?"
)


def normalize_law_name(name: str, last_explicit_law: Optional[str]) -> str:
    compact = re.sub(r"\s+", " ", name.strip())

    if compact.startswith("동법") or compact.startswith("같은 법"):
        suffix = ""
        if "시행령" in compact:
            suffix = " 시행령"
        elif "시행규칙" in compact:
            suffix = " 시행규칙"

        if last_explicit_law:
            base = re.sub(r"\s*시행(령|규칙)$", "", last_explicit_law).strip()
            return (base + suffix).strip()

    return compact


def build_label(law_name: str, article: str, sub: Optional[str], paragraph: Optional[str], item: Optional[str]) -> str:
    label = f"{law_name} 제{article}조"
    if sub:
        label += f"의{sub}"
    if paragraph:
        label += f" 제{paragraph}항"
    if item:
        label += f" 제{item}호"
    return label


def build_link(label: str) -> str:
    return LAW_SEARCH_URL + quote_plus(label)


def linkify_text(text: str) -> tuple[str, List[Citation]]:
    citations: List[Citation] = []
    last_explicit_law: Optional[str] = None

    def replacer(match: re.Match) -> str:
        nonlocal last_explicit_law
        raw = match.group(0)
        law = match.group("law")
        article = match.group("article")
        sub = match.group("sub")
        paragraph = match.group("paragraph")
        item = match.group("item")

        normalized = normalize_law_name(law, last_explicit_law)

        if not (law.startswith("동법") or law.startswith("같은 법")):
            last_explicit_law = normalized

        label = build_label(normalized, article, sub, paragraph, item)
        link = build_link(label)

        citations.append(
            Citation(
                raw=raw,
                law_name=normalized,
                article=article + (f"의{sub}" if sub else ""),
                paragraph=paragraph,
                item=item,
                link=link,
            )
        )

        return f'<a href="{html.escape(link)}" target="_blank">{html.escape(raw)}</a>'

    escaped = html.escape(text)
    # 매칭을 위해 원문 기준으로 치환한 다음, 미매칭 부분은 escape 처리
    result_parts: List[str] = []
    last_idx = 0
    for m in PATTERN.finditer(text):
        result_parts.append(html.escape(text[last_idx:m.start()]))
        result_parts.append(replacer(m))
        last_idx = m.end()
    result_parts.append(html.escape(text[last_idx:]))

    return "".join(result_parts).replace("\n", "<br>\n"), citations


def read_txt(file_bytes: bytes) -> str:
    for enc in ("utf-8", "cp949", "euc-kr"):
        try:
            return file_bytes.decode(enc)
        except Exception:
            continue
    return file_bytes.decode("utf-8", errors="replace")


def read_docx(uploaded_file) -> str:
    if docx is None:
        raise RuntimeError("python-docx 라이브러리가 필요합니다.")
    document = docx.Document(uploaded_file)
    return "\n".join(p.text for p in document.paragraphs)


def read_pdf(uploaded_file) -> str:
    if PdfReader is None:
        raise RuntimeError("pypdf 라이브러리가 필요합니다.")
    reader = PdfReader(uploaded_file)
    texts = []
    for page in reader.pages:
        texts.append(page.extract_text() or "")
    return "\n".join(texts)


def extract_text(uploaded_file) -> str:
    name = uploaded_file.name.lower()
    if name.endswith(".txt"):
        return read_txt(uploaded_file.read())
    if name.endswith(".docx"):
        return read_docx(uploaded_file)
    if name.endswith(".pdf"):
        return read_pdf(uploaded_file)
    raise ValueError("지원 형식: .txt, .docx, .pdf")


st.set_page_config(page_title="업무매뉴얼 법령 링크 변환기", layout="wide")
st.title("업무매뉴얼 법령 링크 변환기")
st.caption("매뉴얼에서 법률/시행령/시행규칙/행정규칙 조문을 찾아 law.go.kr 링크로 변환합니다.")

files = st.file_uploader(
    "업무매뉴얼 파일 업로드",
    type=["txt", "docx", "pdf"],
    accept_multiple_files=True,
)

if files:
    full_html_blocks: List[str] = []

    for f in files:
        st.subheader(f"파일: {f.name}")
        try:
            content = extract_text(f)
        except Exception as e:
            st.error(f"파일 읽기 실패: {e}")
            continue

        linked_html, found = linkify_text(content)

        st.markdown("### 추출된 조문")
        if found:
            rows = []
            for c in found:
                detail = []
                if c.paragraph:
                    detail.append(f"제{c.paragraph}항")
                if c.item:
                    detail.append(f"제{c.item}호")
                rows.append(
                    {
                        "원문": c.raw,
                        "법령명": c.law_name,
                        "조문": f"제{c.article}조" if "의" not in c.article else f"제{c.article}조",
                        "세부": " ".join(detail),
                        "링크": c.link,
                    }
                )
            st.dataframe(rows, use_container_width=True)
        else:
            st.info("인식된 조문이 없습니다.")

        st.markdown("### 링크 변환 결과")
        st.markdown(linked_html, unsafe_allow_html=True)

        full_html_blocks.append(f"<h2>{html.escape(f.name)}</h2>\n{linked_html}")

    if full_html_blocks:
        merged_html = (
            "<html><head><meta charset='utf-8'><title>법령 링크 변환 결과</title></head><body>"
            + "\n<hr>\n".join(full_html_blocks)
            + "</body></html>"
        )
        st.download_button(
            "전체 결과 HTML 다운로드",
            data=merged_html,
            file_name="law_linked_manual.html",
            mime="text/html",
        )
else:
    st.info("파일을 업로드하면 분석을 시작합니다.")
