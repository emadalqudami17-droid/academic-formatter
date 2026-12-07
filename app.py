# ============================================================
# Cell 1: Imports & API Setup
# ============================================================
import io
import os
import re
import time
import zipfile
import xml.etree.ElementTree as ET
from typing import Any, List, Literal, Optional, Union
from functools import lru_cache

import gradio as gr
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from google import genai
from google.genai import types
from pydantic import BaseModel, Field, field_validator

# ------- مفتاح API -------
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY")
assert GEMINI_API_KEY, "يرجى إضافة GEMINI_API_KEY في متغيرات البيئة (Environment Variables)"


# ============================================================
# Cell 2: Data Schemas & Presets
# ============================================================
class CoverPageInfo(BaseModel):
    enabled: bool = Field(default=False)
    paper_title: str = Field(default="")
    author_name: str = Field(default="")
    affiliation: str = Field(default="")
    course_or_journal: str = Field(default="")
    date_text: str = Field(default="")


class FormattingRules(BaseModel):
    language: Literal["ar", "en"] = "en"
    citation_style: str = "APA 7th"
    font_name: str = "Times New Roman"
    code_font_name: str = "Consolas"
    body_size: int = Field(default=12, ge=8, le=24)
    heading_1_size: int = Field(default=14, ge=10, le=30)
    heading_2_size: int = Field(default=13, ge=9, le=26)
    heading_3_size: int = Field(default=12, ge=9, le=24)
    line_spacing: float = Field(default=1.5, ge=1.0, le=3.0)
    margin_cm: float = Field(default=2.54, ge=0.5, le=5.0)
    first_line_indent_cm: float = Field(default=0.75, ge=0.0, le=3.0)
    hanging_indent_cm: float = Field(default=1.0, ge=0.0, le=3.0)
    alignment: Literal["auto", "right", "center", "left", "justified"] = "auto"
    page_border_style: Literal["none", "single", "double", "dashed", "dotted"] = "none"
    page_border_color: str = "1E3A5F"
    h1_box_border: bool = False
    running_head: Optional[str] = None
    abstract_text: str = ""
    cover_page: CoverPageInfo = Field(default_factory=CoverPageInfo)

    def merge_partial(self, other: "FormattingRules") -> "FormattingRules":
        base = self.model_dump()
        for k, v in other.model_dump(exclude_unset=True).items():
            if v not in (None, "", [], {}):
                base[k] = v
        return FormattingRules(**base)


class TableStyleOptions(BaseModel):
    enabled: bool = Field(default=True)
    style_name: str = Field(default="Table Grid")
    header_bold: bool = Field(default=True)
    header_bg_color: str = Field(default="1E3A5F")
    header_text_color: str = Field(default="FFFFFF")
    header_font_size: Optional[int] = Field(default=None)
    body_font_size: Optional[int] = Field(default=None)
    font_name: Optional[str] = Field(default=None)
    align_text: Literal["auto", "right", "center", "left", "justified"] = "center"
    row_height_cm: Optional[float] = Field(default=None, ge=0.5, le=3.0)
    cell_padding_twips: int = Field(default=80, ge=0, le=300)
    border_style: Literal["single", "double", "dashed", "dotted", "none"] = "single"
    border_color: str = Field(default="1E3A5F")
    border_size: str = Field(default="4")
    zebra_striping: bool = Field(default=False)
    zebra_color: str = Field(default="F4F7FA")
    repeat_header_row: bool = Field(default=True)
    auto_fit_columns: bool = Field(default=True)
    caption_above: bool = Field(default=True)

    @field_validator("header_bg_color", "header_text_color", "border_color", "zebra_color")
    @classmethod
    def _clean_hex(cls, v: str) -> str:
        return (v or "").lstrip("#")


class TableContent(BaseModel):
    headers: List[str]
    rows: List[List[str]]


class BulletListContent(BaseModel):
    items: List[str]


class DocumentBlock(BaseModel):
    block_type: Literal[
        "title", "heading_1", "heading_2", "heading_3",
        "paragraph", "bullet_list", "quote", "caption", "table", "reference", "code",
    ]
    content: Union[str, TableContent, BulletListContent]


class FormattedDocumentSchema(BaseModel):
    citation_style: str
    blocks: List[DocumentBlock]


PRESETS = {
    ("en", "APA 7th"): FormattingRules(
        language="en", citation_style="APA 7th", font_name="Times New Roman",
        code_font_name="Consolas", body_size=12, heading_1_size=14,
        heading_2_size=13, heading_3_size=12, line_spacing=2.0,
        margin_cm=2.54, first_line_indent_cm=1.27, hanging_indent_cm=1.27,
    ),
    ("en", "IEEE"): FormattingRules(
        language="en", citation_style="IEEE", font_name="Times New Roman",
        code_font_name="Consolas", body_size=10, heading_1_size=12,
        heading_2_size=11, heading_3_size=10, line_spacing=1.15,
        margin_cm=1.9, first_line_indent_cm=0.5, hanging_indent_cm=0.7,
    ),
    ("en", "MLA 9th"): FormattingRules(
        language="en", citation_style="MLA 9th", font_name="Times New Roman",
        code_font_name="Consolas", body_size=12, heading_1_size=14,
        heading_2_size=13, heading_3_size=12, line_spacing=2.0,
        margin_cm=2.54, first_line_indent_cm=1.27, hanging_indent_cm=1.27,
    ),
    ("ar", "APA 7th"): FormattingRules(
        language="ar", citation_style="APA 7th", font_name="Simplified Arabic",
        code_font_name="Consolas", body_size=14, heading_1_size=16,
        heading_2_size=15, heading_3_size=14, line_spacing=1.5,
        margin_cm=2.54, first_line_indent_cm=0.75, hanging_indent_cm=1.0,
    ),
    ("ar", "IEEE"): FormattingRules(
        language="ar", citation_style="IEEE", font_name="Simplified Arabic",
        code_font_name="Consolas", body_size=12, heading_1_size=14,
        heading_2_size=13, heading_3_size=12, line_spacing=1.15,
        margin_cm=2.0, first_line_indent_cm=0.5, hanging_indent_cm=0.8,
    ),
    ("ar", "MLA 9th"): FormattingRules(
        language="ar", citation_style="MLA 9th", font_name="Traditional Arabic",
        code_font_name="Consolas", body_size=14, heading_1_size=16,
        heading_2_size=15, heading_3_size=14, line_spacing=1.5,
        margin_cm=2.54, first_line_indent_cm=0.75, hanging_indent_cm=1.0,
    ),
}


def get_preset(lang: Literal["ar", "en"], preset_name: str) -> FormattingRules:
    return PRESETS.get(
        (lang, preset_name),
        FormattingRules(language=lang, citation_style=preset_name),
    ).model_copy(deep=True)


# ============================================================
# Cell 3: File reading & Language detection
# ============================================================
def resolve_uploaded_file_path(uploaded_file: Any) -> Optional[str]:
    if uploaded_file is None:
        return None
    if isinstance(uploaded_file, str):
        return uploaded_file
    if isinstance(uploaded_file, dict):
        return uploaded_file.get("path") or uploaded_file.get("name")
    if hasattr(uploaded_file, "name") and uploaded_file.name:
        return str(uploaded_file.name)
    if hasattr(uploaded_file, "path") and uploaded_file.path:
        return str(uploaded_file.path)
    return None


_W_NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}


def _extract_docx_via_xml_fallback(file_path: str) -> str:
    parts: List[str] = []
    with zipfile.ZipFile(file_path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            raise ValueError("ملف .docx لا يحتوي على word/document.xml صالح.")
        root = ET.fromstring(zf.read("word/document.xml"))
    body = root.find("w:body", _W_NS)
    if body is None:
        return ""
    for child in body:
        tag = child.tag.split("}")[-1]
        if tag == "p":
            texts = [t.text for t in child.findall(".//w:t", _W_NS) if t.text]
            line = "".join(texts).strip()
            if line:
                parts.append(line)
        elif tag == "tbl":
            for tr in child.findall(".//w:tr", _W_NS):
                cells = []
                for tc in tr.findall("./w:tc", _W_NS):
                    ctext = "".join(t.text for t in tc.findall(".//w:t", _W_NS) if t.text).strip()
                    cells.append(ctext)
                row_line = " | ".join(c for c in cells if c)
                if row_line:
                    parts.append(f"Row: {row_line}")
    return "\n".join(parts)


def _read_txt_with_fallback(file_path: str) -> str:
    for enc in ("utf-8", "utf-8-sig", "cp1256", "latin-1"):
        try:
            with open(file_path, "r", encoding=enc, errors="strict") as f:
                return f.read()
        except UnicodeDecodeError:
            continue
    with open(file_path, "r", encoding="utf-8", errors="replace") as f:
        return f.read()


def extract_text_from_file(file_path: str) -> str:
    if not file_path or not os.path.exists(file_path):
        raise ValueError(f"تعذر الوصول إلى الملف المرفوع: {file_path}")
    ext = os.path.splitext(file_path)[1].lower()

    if ext == ".txt":
        return _read_txt_with_fallback(file_path)

    if ext == ".docx":
        try:
            src_doc = Document(file_path)
            parts: List[str] = []
            for p in src_doc.paragraphs:
                if p.text.strip():
                    parts.append(p.text.strip())
            for tbl in src_doc.tables:
                for row in tbl.rows:
                    row_text = " | ".join(cell.text.strip() for cell in row.cells)
                    if row_text.strip():
                        parts.append(f"Row: {row_text}")
            extracted = "\n".join(parts)
            if extracted.strip():
                return extracted
            return _extract_docx_via_xml_fallback(file_path)
        except Exception as e:
            err_msg = str(e)
            if "Bad CRC-32" in err_msg or isinstance(e, (zipfile.BadZipFile, OSError)):
                print("تنبيه: تم اكتشاف تلف في الوسائط، جارٍ الاستخراج من document.xml...")
                return _extract_docx_via_xml_fallback(file_path)
            raise

    raise ValueError(f"Unsupported file format: {ext}. Use .txt or .docx")


def detect_language(text: str) -> Literal["ar", "en"]:
    arabic_chars = len(re.findall(r"[\u0600-\u06FF]", text))
    latin_chars = len(re.findall(r"[A-Za-z]", text))
    return "ar" if arabic_chars >= latin_chars else "en"


# ============================================================
# Cell 4: Abstract extraction & word preservation check
# ============================================================
_ABSTRACT_KEYWORDS = {"الملخص", "ملخص البحث", "ملخص", "abstract", "summary"}
_HEADING_KEYWORDS = {
    "المقدمة", "مقدمة", "introduction",
    "المنهجية", "منهجية البحث", "methodology", "methods",
    "النتائج", "results", "المراجع", "references",
}


def _norm_heading(txt: str) -> str:
    return re.sub(r"^\s*\d+(?:\.\d+)*[.\-)\s]*", "", txt).strip().lower()


def extract_and_separate_abstract(
    structured_data: FormattedDocumentSchema, explicit_abstract: str = ""
) -> str:
    if explicit_abstract and explicit_abstract.strip():
        return explicit_abstract.strip()

    extracted_parts: List[str] = []
    remaining: List[DocumentBlock] = []
    in_abstract = False

    for block in structured_data.blocks:
        txt = block.content.strip() if isinstance(block.content, str) else ""
        norm_txt = _norm_heading(txt) if txt else ""

        if block.block_type in ("heading_1", "heading_2", "heading_3"):
            if norm_txt in _ABSTRACT_KEYWORDS:
                in_abstract = True
                continue
            if in_abstract:
                in_abstract = False

        if in_abstract and block.block_type in ("paragraph", "bullet_list", "quote", "code"):
            if isinstance(block.content, BulletListContent):
                extracted_parts.extend(block.content.items)
            elif isinstance(block.content, str):
                extracted_parts.append(block.content)
            continue

        remaining.append(block)

    structured_data.blocks = remaining
    return "\n\n".join(extracted_parts).strip()


def check_word_preservation(
    original_text: str, structured_data: FormattedDocumentSchema, extracted_abstract: str = ""
) -> Optional[str]:
    orig_words = re.findall(r"\S+", original_text)
    if not orig_words:
        return None

    out_parts: List[str] = [extracted_abstract] if extracted_abstract else []
    for b in structured_data.blocks:
        if isinstance(b.content, str):
            out_parts.append(b.content)
        elif isinstance(b.content, BulletListContent):
            out_parts.extend(b.content.items)
        elif isinstance(b.content, TableContent):
            out_parts.extend(b.content.headers)
            for r in b.content.rows:
                out_parts.extend(r)

    out_words = re.findall(r"\S+", " ".join(out_parts))
    if len(out_words) < int(len(orig_words) * 0.95):
        return (
            f"تنبيه: عدد الكلمات المستخرجة ({len(out_words)}) أقل من النص الأصلي ({len(orig_words)}). "
            "يُنصح بمراجعة الملف الناتج أو تقسيم النص الطويل على دفعات."
        )
    return None


# ============================================================
# Cell 5: Gemini client with caching & retry
# ============================================================
@lru_cache(maxsize=1)
def _get_gemini_client() -> "genai.Client":
    return genai.Client(api_key=GEMINI_API_KEY)


DEFAULT_MODELS = ["gemini-2.5-flash", "gemini-2.0-flash"]


def call_gemini_with_retry(
    prompt: str,
    response_schema,
    temperature: float = 0.0,
    models: Optional[List[str]] = None,
    max_retries: int = 2,
):
    client = _get_gemini_client()
    models = models or DEFAULT_MODELS
    last_error: Optional[Exception] = None

    for model_name in models:
        for attempt in range(1, max_retries + 1):
            try:
                return client.models.generate_content(
                    model=model_name,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=response_schema,
                        temperature=temperature,
                    ),
                )
            except Exception as e:
                last_error = e
                err = str(e)
                if "404" in err or "NOT_FOUND" in err:
                    print(f"Model {model_name} unavailable, switching...")
                    break
                if "429" in err or "RESOURCE_EXHAUSTED" in err:
                    print(f"Quota exceeded for {model_name}, switching...")
                    break
                if "503" in err or "UNAVAILABLE" in err:
                    wait = 2 * attempt
                    print(f"Load on {model_name} (attempt {attempt}), retry in {wait}s...")
                    time.sleep(wait)
                    continue
                raise
    if last_error:
        raise last_error
    raise RuntimeError("No Gemini models succeeded.")


# ============================================================
# Cell 6: Rule builders
# ============================================================
def build_rules_without_ai(
    lang: Literal["ar", "en"],
    preset_name: str = "APA 7th",
    cover_enabled: bool = False,
    paper_title: str = "",
    author_name: str = "",
    affiliation: str = "",
    course_or_journal: str = "",
    date_text: str = "",
    running_head: Optional[str] = None,
    abstract_text: str = "",
    font_name: Optional[str] = None,
    code_font_name: Optional[str] = None,
    body_size: Optional[int] = None,
    heading_1_size: Optional[int] = None,
    heading_2_size: Optional[int] = None,
    line_spacing: Optional[float] = None,
    margin_cm: Optional[float] = None,
    first_line_indent_cm: Optional[float] = None,
    alignment: Literal["auto", "right", "center", "left", "justified"] = "auto",
    page_border_style: Literal["none", "single", "double", "dashed", "dotted"] = "none",
    page_border_color: str = "1E3A5F",
    h1_box_border: bool = False,
) -> FormattingRules:
    rules = get_preset(lang, preset_name)
    rules.alignment = alignment
    rules.page_border_style = page_border_style
    rules.page_border_color = (page_border_color or "1E3A5F").lstrip("#")
    rules.h1_box_border = bool(h1_box_border)

    if font_name and font_name != "auto":
        rules.font_name = font_name
    if code_font_name and code_font_name.strip():
        rules.code_font_name = code_font_name.strip()
    if body_size and body_size > 0:
        rules.body_size = int(body_size)
    if heading_1_size and heading_1_size > 0:
        rules.heading_1_size = int(heading_1_size)
    if heading_2_size and heading_2_size > 0:
        rules.heading_2_size = int(heading_2_size)
    rules.heading_3_size = max(9, int(rules.heading_2_size) - 1)
    if line_spacing and line_spacing > 0:
        rules.line_spacing = float(line_spacing)
    if margin_cm and margin_cm > 0:
        rules.margin_cm = float(margin_cm)
    if first_line_indent_cm is not None and first_line_indent_cm >= 0:
        rules.first_line_indent_cm = float(first_line_indent_cm)
    if running_head:
        rules.running_head = running_head
    rules.abstract_text = abstract_text or ""
    rules.cover_page = CoverPageInfo(
        enabled=cover_enabled, paper_title=paper_title,
        author_name=author_name, affiliation=affiliation,
        course_or_journal=course_or_journal, date_text=date_text,
    )
    return rules


def _apply_ui_overrides(rules: FormattingRules, **kwargs) -> FormattingRules:
    if kwargs.get("font_name") and kwargs["font_name"] != "auto":
        rules.font_name = kwargs["font_name"]
    if kwargs.get("code_font_name", "").strip():
        rules.code_font_name = kwargs["code_font_name"].strip()
    if kwargs.get("body_size"):
        rules.body_size = int(kwargs["body_size"])
    if kwargs.get("heading_1_size"):
        rules.heading_1_size = int(kwargs["heading_1_size"])
    if kwargs.get("heading_2_size"):
        rules.heading_2_size = int(kwargs["heading_2_size"])
        rules.heading_3_size = max(9, int(kwargs["heading_2_size"]) - 1)
    if kwargs.get("line_spacing"):
        rules.line_spacing = float(kwargs["line_spacing"])
    if kwargs.get("margin_cm"):
        rules.margin_cm = float(kwargs["margin_cm"])
    if kwargs.get("first_line_indent_cm") is not None:
        rules.first_line_indent_cm = float(kwargs["first_line_indent_cm"])
    return rules


def parse_formatting_rules(
    rules_text: str,
    lang: Literal["ar", "en"],
    preset_name: str = "APA 7th",
    use_ai_for_rules: bool = False,
) -> FormattingRules:
    base = get_preset(lang, preset_name)
    if not use_ai_for_rules or not (rules_text or "").strip():
        return base

    prompt = f"""Convert user's academic formatting instructions into structured settings.
Keep base preset values for any setting not explicitly mentioned.
Target document language: "{lang}".
Base settings JSON:
{base.model_dump_json()}
User instructions:
\"\"\"
{rules_text}
\"\"\"
"""
    response = call_gemini_with_retry(prompt=prompt, response_schema=FormattingRules, temperature=0.0)
    parsed = FormattingRules.model_validate_json(response.text)
    parsed.language = lang
    return parsed.merge_partial(base)


# ============================================================
# Cell 7: Academic text analysis
# ============================================================
_SYSTEM_RULES_AR = """أنت مساعد تنسيق أكاديمي دقيق للأبحاث العربية.
قسّم النص التالي إلى عناصر أكاديمية منظمة وفق أسلوب: {citation_style}.
قواعد صارمة:
1) ممنوع حذف/تلخيص/إعادة صياغة أي كلمة أو رقم أو رمز. انقل النص حرفياً.
2) صنّف كل عنصر: title، heading_1، heading_2، heading_3، paragraph، bullet_list، quote، caption، table، reference، code.
3) bullet_list: كائن BulletListContent مع items للإبقاء الحرفي على كل نقطة.
4) table: كائن TableContent مع headers وrows، وأضف caption مناسباً قبله إن لم يوجد.
5) أبقِ كل مرجع كاملاً دون حذف أي كلمة.
"""

_SYSTEM_RULES_EN = """You are a precise academic formatting assistant.
Structure the input text into academic blocks using {citation_style}.
Strict rules:
1) Never delete/summarize/paraphrase any word, number, or symbol. Preserve verbatim.
2) Classify each block: title, heading_1, heading_2, heading_3, paragraph, bullet_list, quote, caption, table, reference, code.
3) bullet_list: BulletListContent with items preserved verbatim.
4) table: TableContent with headers and rows; add a caption block before it if missing.
5) Keep every reference complete.
"""


def analyze_academic_text(
    raw_text: str, lang: Literal["ar", "en"], citation_style: str = "APA 7th"
) -> FormattedDocumentSchema:
    rules = _SYSTEM_RULES_AR if lang == "ar" else _SYSTEM_RULES_EN
    prompt = (
        rules.format(citation_style=citation_style)
        + f"\n\nالنص الخام:\n\"\"\"\n{raw_text}\n\"\"\""
    )
    response = call_gemini_with_retry(
        prompt=prompt, response_schema=FormattedDocumentSchema, temperature=0.0,
    )
    return FormattedDocumentSchema.model_validate_json(response.text)


# ============================================================
# Cell 8: Word helpers
# ============================================================
UNNUMBERED_HEADING_KEYWORDS = {
    "المراجع", "قائمة المراجع", "المصادر", "قائمة المصادر", "المراجع والمصادر",
    "الملاحق", "الملحق", "ملاحق", "ملحق",
    "الخاتمة", "خاتمة", "الخلاصة", "خلاصة", "خاتمة البحث",
    "references", "reference list", "bibliography", "works cited",
    "appendices", "appendix", "conclusion", "conclusions",
}


def is_unnumbered_heading(text: str) -> bool:
    cleaned = re.sub(r"^\s*\d+(?:\.\d+)*[.\-)\s]*", "", text.strip()).lower()
    cleaned = re.sub(r"[:.\-،؛]+$", "", cleaned).strip()
    return cleaned in UNNUMBERED_HEADING_KEYWORDS


def strip_existing_heading_numbering(text: str) -> str:
    cleaned = re.sub(r"^\s*\d+(?:\.\d+)*[.\-)\s]+", "", text.strip())
    return cleaned.strip() if cleaned.strip() else text.strip()


def _looks_hierarchically_numbered(text: str) -> bool:
    return bool(re.match(r"^\s*\d+(?:[.\-]\d+)*[.\-)\s]+", text.strip()))


def _detect_existing_numbering(structured_data: FormattedDocumentSchema) -> dict:
    heading_blocks = [
        b for b in structured_data.blocks
        if b.block_type in ("heading_1", "heading_2", "heading_3")
        and isinstance(b.content, str)
    ]
    numbered = sum(1 for b in heading_blocks if _looks_hierarchically_numbered(b.content))
    has_numbering = len(heading_blocks) > 0 and (numbered / len(heading_blocks)) >= 0.5
    return {"has_numbering": has_numbering, "numbered_count": numbered,
            "total_headings": len(heading_blocks)}


def _find_introduction_index(
    structured_data: FormattedDocumentSchema,
) -> tuple[bool, int]:
    intro_tokens_ar = {"المقدمة", "مقدمة", "مقدمة البحث"}
    intro_tokens_en = {"introduction", "background", "introduction and background"}
    for i, b in enumerate(structured_data.blocks):
        if b.block_type != "heading_1" or not isinstance(b.content, str):
            continue
        cleaned = _norm_heading(b.content)
        if cleaned in intro_tokens_ar or cleaned in intro_tokens_en:
            return True, i
    return True, 0


def resolve_alignment(rules: FormattingRules, default_side: WD_ALIGN_PARAGRAPH) -> WD_ALIGN_PARAGRAPH:
    return {
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "justified": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }.get(rules.alignment, default_side)


def set_paragraph_direction_and_align(
    paragraph, lang: Literal["ar", "en"], align: WD_ALIGN_PARAGRAPH
):
    pPr = paragraph._p.get_or_add_pPr()
    old = pPr.find(qn("w:bidi"))
    if old is not None:
        pPr.remove(old)
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1" if lang == "ar" else "0")
    pPr.append(bidi)

    jc_map = {
        WD_ALIGN_PARAGRAPH.RIGHT: "right", WD_ALIGN_PARAGRAPH.CENTER: "center",
        WD_ALIGN_PARAGRAPH.LEFT: "left", WD_ALIGN_PARAGRAPH.JUSTIFY: "both",
    }
    old_jc = pPr.find(qn("w:jc"))
    if old_jc is not None:
        pPr.remove(old_jc)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), jc_map.get(align, "right" if lang == "ar" else "left"))
    pPr.append(jc)
    paragraph.paragraph_format.alignment = align


def add_paragraph_box_border(
    paragraph, color_hex: str = "1E3A5F", sz: str = "6", fill_hex: Optional[str] = None
):
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("w:pBdr", "w:shd"):
        old = pPr.find(qn(tag))
        if old is not None:
            pPr.remove(old)

    pBdr = OxmlElement("w:pBdr")
    for side in ("top", "bottom", "left", "right"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), sz)
        b.set(qn("w:space"), "4")
        b.set(qn("w:color"), color_hex)
        pBdr.append(b)
    pPr.append(pBdr)

    if fill_hex:
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), fill_hex)
        pPr.append(shd)


def apply_section_page_border(
    section, border_style: str = "none", color_hex: str = "1E3A5F"
):
    sectPr = section._sectPr
    old = sectPr.find(qn("w:pgBorders"))
    if old is not None:
        sectPr.remove(old)
    if not border_style or border_style == "none":
        return
    pgBorders = OxmlElement("w:pgBorders")
    pgBorders.set(qn("w:offsetFrom"), "page")
    for side in ("top", "bottom", "left", "right"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), border_style)
        b.set(qn("w:sz"), "12" if border_style == "double" else "8")
        b.set(qn("w:space"), "24")
        b.set(qn("w:color"), color_hex or "1E3A5F")
        pgBorders.append(b)
    sectPr.append(pgBorders)


def set_run_style(
    run, lang: Literal["ar", "en"], font_name: str, size_pt: int,
    bold: bool = False, italic: bool = False,
    color: Optional[RGBColor] = None, force_ltr: bool = False,
):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rFonts.set(qn(attr), font_name)
    if lang == "ar" and not force_ltr:
        old = rPr.find(qn("w:rtl"))
        if old is not None:
            rPr.remove(old)
        rtl = OxmlElement("w:rtl")
        rtl.set(qn("w:val"), "1")
        rPr.append(rtl)


def append_word_field(
    paragraph, field_instruction: str, lang: Literal["ar", "en"],
    font_name: str, size_pt: int, italic: bool = False,
    color: Optional[RGBColor] = None, fallback_text: str = "",
):
    begin = OxmlElement("w:fldChar"); begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve")
    instr.text = field_instruction
    sep = OxmlElement("w:fldChar"); sep.set(qn("w:fldCharType"), "separate")
    end = OxmlElement("w:fldChar"); end.set(qn("w:fldCharType"), "end")

    r1 = paragraph.add_run()
    set_run_style(r1, lang, font_name, size_pt, italic=italic, color=color)
    r1._r.append(begin); r1._r.append(instr); r1._r.append(sep)

    if fallback_text:
        r2 = paragraph.add_run(fallback_text)
        set_run_style(r2, lang, font_name, size_pt, italic=italic, color=color)

    r3 = paragraph.add_run()
    set_run_style(r3, lang, font_name, size_pt, italic=italic, color=color)
    r3._r.append(end)


def _rgb_from_hex(hex_str: str, fallback: str = "000000") -> RGBColor:
    cleaned = re.sub(r"[^0-9A-Fa-f]", "", (hex_str or "").strip())
    if len(cleaned) != 6:
        cleaned = fallback
    return RGBColor.from_string(cleaned.upper())


# ============================================================
# Cell 9: Table styling helpers
# ============================================================
def _set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:shd"))
    if old is not None:
        tcPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)


def _set_table_borders(table, style: str, color_hex: str, size: str):
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    if style == "none":
        return
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{edge}")
        b.set(qn("w:val"), style)
        b.set(qn("w:sz"), size)
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), color_hex)
        borders.append(b)
    tblPr.append(borders)


def _set_cell_margins(table, twips: int):
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblCellMar"))
    if old is not None:
        tblPr.remove(old)
    mar = OxmlElement("w:tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(twips))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)


def _mark_header_row_repeat(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        hdr = OxmlElement("w:tblHeader")
        hdr.set(qn("w:val"), "true")
        trPr.append(hdr)


def _set_table_autofit(table, enabled: bool):
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblLayout"))
    if old is not None:
        tblPr.remove(old)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "autofit" if enabled else "fixed")
    tblPr.append(layout)


def add_formatted_table(
    doc,
    table_data: TableContent,
    rules: FormattingRules,
    table_style: Optional[TableStyleOptions] = None,
):
    table_style = table_style or TableStyleOptions()
    num_cols = len(table_data.headers)
    if num_cols == 0:
        return

    lang = rules.language
    default_side = WD_ALIGN_PARAGRAPH.RIGHT if lang == "ar" else WD_ALIGN_PARAGRAPH.LEFT

    header_fs = table_style.header_font_size or max(9, rules.body_size - 1)
    body_fs = table_style.body_font_size or max(9, rules.body_size - 1)
    font_name = table_style.font_name or rules.font_name

    align_map = {
        "right": WD_ALIGN_PARAGRAPH.RIGHT, "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT, "justified": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }
    if table_style.align_text == "auto":
        content_align = resolve_alignment(rules, default_side)
    else:
        content_align = align_map.get(table_style.align_text, default_side)

    table = doc.add_table(rows=1, cols=num_cols)
    try:
        table.style = table_style.style_name
    except KeyError:
        table.style = "Table Grid"

    if lang == "ar":
        tblPr = table._tbl.tblPr
        if tblPr.find(qn("w:bidiVisual")) is None:
            tblPr.append(OxmlElement("w:bidiVisual"))

    _set_table_borders(table, table_style.border_style, table_style.border_color, table_style.border_size)
    _set_cell_margins(table, table_style.cell_padding_twips)
    _set_table_autofit(table, table_style.auto_fit_columns)

    header_row = table.rows[0]
    if table_style.repeat_header_row:
        _mark_header_row_repeat(header_row)

    header_color = _rgb_from_hex(table_style.header_text_color, fallback="000000")
    for idx, header_text in enumerate(table_data.headers):
        cell = header_row.cells[idx]
        p = cell.paragraphs[0]
        set_paragraph_direction_and_align(p, lang, WD_ALIGN_PARAGRAPH.CENTER)
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(str(header_text))
        set_run_style(
            run, lang, font_name, header_fs,
            bold=table_style.header_bold, color=header_color,
        )
        if table_style.enabled:
            _set_cell_shading(cell, table_style.header_bg_color)

    for r_idx, row_items in enumerate(table_data.rows):
        row = table.add_row()
        if table_style.row_height_cm:
            row.height = Cm(table_style.row_height_cm)
        for idx in range(num_cols):
            val = str(row_items[idx]) if idx < len(row_items) else ""
            cell = row.cells[idx]
            p = cell.paragraphs[0]
            set_paragraph_direction_and_align(p, lang, content_align)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(val)
            set_run_style(run, lang, font_name, body_fs)
            if table_style.enabled and table_style.zebra_striping and r_idx % 2 == 1:
                _set_cell_shading(cell, table_style.zebra_color)

    sp = doc.add_paragraph(style="Normal")
    set_paragraph_direction_and_align(sp, lang, content_align)
    sp.paragraph_format.space_after = Pt(4)


# ============================================================
# Cell 10: Code & Bullet blocks
# ============================================================
def add_code_block(doc, code_text: str, rules: FormattingRules):
    cleaned_code = code_text.strip()
    code_font = rules.code_font_name or "Consolas"
    code_size = max(9, min(rules.body_size - 1, 11))
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.right_indent = Cm(0.5)
    set_paragraph_direction_and_align(p, "en", WD_ALIGN_PARAGRAPH.LEFT)
    add_paragraph_box_border(p, color_hex="CBD5E1", sz="4", fill_hex="F4F6F9")
    run = p.add_run(cleaned_code)
    set_run_style(
        run, lang="en", font_name=code_font, size_pt=code_size,
        bold=False, italic=False,
        color=RGBColor(15, 23, 42), force_ltr=True,
    )


def add_bullet_list_block(doc, bullet_data: BulletListContent, rules: FormattingRules):
    if not bullet_data or not bullet_data.items:
        return
    lang = rules.language
    default_side = WD_ALIGN_PARAGRAPH.RIGHT if lang == "ar" else WD_ALIGN_PARAGRAPH.LEFT
    content_align = resolve_alignment(rules, default_side)
    for raw_item in bullet_data.items:
        item_str = str(raw_item).strip()
        if not item_str:
            continue
        cleaned_item = re.sub(r"^\s*[•●▪▸\-–—*]\s+", "", item_str)
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.line_spacing = rules.line_spacing
        p.paragraph_format.space_after = Pt(4)
        set_paragraph_direction_and_align(p, lang, content_align)
        run = p.add_run(cleaned_item)
        set_run_style(run, lang, rules.font_name, rules.body_size)


# ============================================================
# Cell 11: Section/header/caption helpers
# ============================================================
def configure_section_page_numbering(section, fmt: str = "decimal", start_at: Optional[int] = None):
    sectPr = section._sectPr
    old = sectPr.find(qn("w:pgNumType"))
    if old is not None:
        sectPr.remove(old)
    pgNumType = OxmlElement("w:pgNumType")
    pgNumType.set(qn("w:fmt"), fmt)
    if start_at is not None:
        pgNumType.set(qn("w:start"), str(start_at))
    sectPr.append(pgNumType)


def configure_section_layout_and_headers(
    section, rules: FormattingRules,
    page_num_style: Literal["lowerRoman", "upperRoman", "decimal"] = "decimal",
    start_at: Optional[int] = None,
    unlink_from_previous: bool = False,
):
    lang = rules.language
    section.top_margin = Cm(rules.margin_cm)
    section.bottom_margin = Cm(rules.margin_cm)
    section.left_margin = Cm(rules.margin_cm)
    section.right_margin = Cm(rules.margin_cm)

    if lang == "ar":
        sectPr = section._sectPr
        if sectPr.find(qn("w:bidi")) is None:
            sectPr.append(OxmlElement("w:bidi"))

    apply_section_page_border(section, rules.page_border_style, rules.page_border_color)
    configure_section_page_numbering(section, fmt=page_num_style, start_at=start_at)

    if page_num_style == "lowerRoman":
        field_instr, fallback = "PAGE \\* roman", "i"
    elif page_num_style == "upperRoman":
        field_instr, fallback = "PAGE \\* ROMAN", "I"
    else:
        field_instr, fallback = "PAGE \\* ARABIC", str(start_at or 1)

    header = section.header
    footer = section.footer
    if unlink_from_previous:
        header.is_linked_to_previous = False
        footer.is_linked_to_previous = False

    p_hdr = header.paragraphs[0]
    p_hdr.text = ""
    if rules.running_head:
        hdr_align = WD_ALIGN_PARAGRAPH.RIGHT if lang == "ar" else WD_ALIGN_PARAGRAPH.LEFT
        hdr_text = rules.running_head if lang == "ar" else rules.running_head.upper()
        set_paragraph_direction_and_align(p_hdr, lang, hdr_align)
        run_hdr = p_hdr.add_run(hdr_text)
        set_run_style(run_hdr, lang, rules.font_name, 10 if lang == "en" else 11,
                      color=RGBColor(90, 90, 90))

    p_ftr = footer.paragraphs[0]
    p_ftr.text = ""
    set_paragraph_direction_and_align(p_ftr, lang, WD_ALIGN_PARAGRAPH.CENTER)
    if lang == "ar":
        run_lbl = p_ftr.add_run("صفحة ")
        set_run_style(run_lbl, lang, rules.font_name, 11)
    append_word_field(p_ftr, field_instr, lang, rules.font_name, 11, fallback_text=fallback)


def add_cover_page(doc, rules: FormattingRules):
    cover = rules.cover_page
    lang = rules.language
    for _ in range(3):
        sp = doc.add_paragraph(style="Normal")
        set_paragraph_direction_and_align(sp, lang, WD_ALIGN_PARAGRAPH.CENTER)
        sp.paragraph_format.space_after = Pt(12)

    if cover.paper_title:
        p_t = doc.add_paragraph(style="Title")
        set_paragraph_direction_and_align(p_t, lang, WD_ALIGN_PARAGRAPH.CENTER)
        p_t.paragraph_format.space_after = Pt(18)
        run_t = p_t.add_run(cover.paper_title)
        set_run_style(run_t, lang, rules.font_name, rules.body_size + 6, bold=True)

    for item in [cover.author_name, cover.affiliation, cover.course_or_journal, cover.date_text]:
        if item and item.strip():
            p_i = doc.add_paragraph(style="Normal")
            set_paragraph_direction_and_align(p_i, lang, WD_ALIGN_PARAGRAPH.CENTER)
            p_i.paragraph_format.space_after = Pt(8)
            run_i = p_i.add_run(item.strip())
            set_run_style(run_i, lang, rules.font_name, rules.body_size)
    doc.add_page_break()


def add_abstract_page(doc, abstract_text: str, rules: FormattingRules):
    if not abstract_text or not abstract_text.strip():
        return
    lang = rules.language
    default_side = WD_ALIGN_PARAGRAPH.RIGHT if lang == "ar" else WD_ALIGN_PARAGRAPH.LEFT
    body_align = resolve_alignment(rules, default_side)
    heading_label = "الملخص" if lang == "ar" else "Abstract"

    p_hdr = doc.add_paragraph(style="Normal")
    p_hdr.paragraph_format.space_before = Pt(8)
    p_hdr.paragraph_format.space_after = Pt(12)
    set_paragraph_direction_and_align(p_hdr, lang, WD_ALIGN_PARAGRAPH.CENTER)
    run_hdr = p_hdr.add_run(heading_label)
    set_run_style(run_hdr, lang, rules.font_name, rules.heading_1_size,
                  bold=True, color=RGBColor(0, 0, 0))

    for para_str in [s.strip() for s in abstract_text.strip().split("\n\n") if s.strip()]:
        p = doc.add_paragraph(style="Normal")
        p.paragraph_format.line_spacing = rules.line_spacing
        p.paragraph_format.space_after = Pt(8)
        set_paragraph_direction_and_align(p, lang, body_align)
        if body_align != WD_ALIGN_PARAGRAPH.CENTER and rules.first_line_indent_cm > 0:
            if default_side == WD_ALIGN_PARAGRAPH.RIGHT:
                p.paragraph_format.right_indent = Cm(rules.first_line_indent_cm)
                p.paragraph_format.first_line_indent = Cm(-rules.first_line_indent_cm)
            else:
                p.paragraph_format.left_indent = Cm(rules.first_line_indent_cm)
                p.paragraph_format.first_line_indent = Cm(-rules.first_line_indent_cm)
        run = p.add_run(para_str)
        set_run_style(run, lang, rules.font_name, rules.body_size)
    doc.add_page_break()


def add_table_of_contents(doc, rules: FormattingRules):
    lang = rules.language
    default_side = WD_ALIGN_PARAGRAPH.RIGHT if lang == "ar" else WD_ALIGN_PARAGRAPH.LEFT
    side_align = resolve_alignment(rules, default_side)

    p_title = doc.add_paragraph(style="Heading 1")
    p_title.paragraph_format.space_before = Pt(6)
    p_title.paragraph_format.space_after = Pt(10)
    set_paragraph_direction_and_align(p_title, lang, side_align)
    run_title = p_title.add_run("جدول المحتويات" if lang == "ar" else "Table of Contents")
    set_run_style(run_title, lang, rules.font_name, rules.heading_1_size,
                  bold=True, color=RGBColor(0, 0, 0))

    p_toc = doc.add_paragraph(style="Normal")
    p_toc.paragraph_format.line_spacing = rules.line_spacing
    set_paragraph_direction_and_align(p_toc, lang, side_align)
    hint = ("حدّث الحقل في Word لعرض أرقام الصفحات تلقائياً"
            if lang == "ar" else
            "Update field in Word to populate page numbers automatically")
    append_word_field(
        p_toc, 'TOC \\o "1-3" \\h \\z \\u', lang, rules.font_name,
        max(10, rules.body_size - 1), italic=True,
        color=RGBColor(100, 100, 100), fallback_text=hint,
    )
    doc.add_page_break()


def add_lists_of_tables_and_figures(
    doc, rules: FormattingRules,
    include_tables: bool = True, include_figures: bool = True,
):
    if not include_tables and not include_figures:
        return
    lang = rules.language
    default_side = WD_ALIGN_PARAGRAPH.RIGHT if lang == "ar" else WD_ALIGN_PARAGRAPH.LEFT
    side_align = resolve_alignment(rules, default_side)
    hint = ("حدّث الحقل في Word لعرض القائمة وأرقام الصفحات تلقائياً"
            if lang == "ar" else
            "Update field in Word to populate list and page numbers automatically")

    if include_tables:
        p_hdr = doc.add_paragraph(style="Heading 1")
        p_hdr.paragraph_format.space_before = Pt(6)
        p_hdr.paragraph_format.space_after = Pt(8)
        set_paragraph_direction_and_align(p_hdr, lang, side_align)
        run_h = p_hdr.add_run("قائمة الجداول" if lang == "ar" else "List of Tables")
        set_run_style(run_h, lang, rules.font_name, rules.heading_1_size,
                      bold=True, color=RGBColor(0, 0, 0))

        p_list = doc.add_paragraph(style="Normal")
        p_list.paragraph_format.line_spacing = rules.line_spacing
        p_list.paragraph_format.space_after = Pt(14)
        set_paragraph_direction_and_align(p_list, lang, side_align)
        append_word_field(
            p_list, 'TOC \\h \\z \\c "Table"', lang, rules.font_name,
            max(10, rules.body_size - 1), italic=True,
            color=RGBColor(100, 100, 100), fallback_text=hint,
        )

    if include_figures:
        p_hdr = doc.add_paragraph(style="Heading 1")
        p_hdr.paragraph_format.space_before = Pt(6)
        p_hdr.paragraph_format.space_after = Pt(8)
        set_paragraph_direction_and_align(p_hdr, lang, side_align)
        run_h = p_hdr.add_run("قائمة الأشكال" if lang == "ar" else "List of Figures")
        set_run_style(run_h, lang, rules.font_name, rules.heading_1_size,
                      bold=True, color=RGBColor(0, 0, 0))

        p_list = doc.add_paragraph(style="Normal")
        p_list.paragraph_format.line_spacing = rules.line_spacing
        p_list.paragraph_format.space_after = Pt(10)
        set_paragraph_direction_and_align(p_list, lang, side_align)
        append_word_field(
            p_list, 'TOC \\h \\z \\c "Figure"', lang, rules.font_name,
            max(10, rules.body_size - 1), italic=True,
            color=RGBColor(100, 100, 100), fallback_text=hint,
        )


def add_caption_block(doc, text_content: str, rules: FormattingRules):
    lang = rules.language
    default_side = WD_ALIGN_PARAGRAPH.RIGHT if lang == "ar" else WD_ALIGN_PARAGRAPH.LEFT
    side_align = resolve_alignment(
        rules, WD_ALIGN_PARAGRAPH.CENTER if lang == "en" else default_side
    )
    p = doc.add_paragraph(style="Caption")
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    set_paragraph_direction_and_align(p, lang, side_align)
    size_pt = max(9, rules.body_size - 2)
    color = RGBColor(50, 50, 50)
    italic = (lang == "en")

    m_table = re.match(r"^\s*(?:table|جدول)\s*\d*\s*[:.\-]?\s*(.*)$",
                       text_content, flags=re.IGNORECASE)
    m_fig = re.match(r"^\s*(?:figure|fig\.?|شكل)\s*\d*\s*[:.\-]?\s*(.*)$",
                     text_content, flags=re.IGNORECASE)

    if m_table:
        prefix = "جدول " if lang == "ar" else "Table "
        r_pre = p.add_run(prefix)
        set_run_style(r_pre, lang, rules.font_name, size_pt,
                      bold=True, italic=italic, color=color)
        append_word_field(p, "SEQ Table \\* ARABIC", lang, rules.font_name,
                          size_pt, italic=italic, color=color, fallback_text="1")
        rest = m_table.group(1).strip()
        if rest:
            r_suf = p.add_run(f": {rest}")
            set_run_style(r_suf, lang, rules.font_name, size_pt,
                          bold=True, italic=italic, color=color)
    elif m_fig:
        prefix = "شكل " if lang == "ar" else "Figure "
        r_pre = p.add_run(prefix)
        set_run_style(r_pre, lang, rules.font_name, size_pt,
                      bold=True, italic=italic, color=color)
        append_word_field(p, "SEQ Figure \\* ARABIC", lang, rules.font_name,
                          size_pt, italic=italic, color=color, fallback_text="1")
        rest = m_fig.group(1).strip()
        if rest:
            r_suf = p.add_run(f": {rest}")
            set_run_style(r_suf, lang, rules.font_name, size_pt,
                          bold=True, italic=italic, color=color)
    else:
        run = p.add_run(text_content)
        set_run_style(run, lang, rules.font_name, size_pt,
                      bold=True, italic=italic, color=color)


# ============================================================
# Cell 12: Main Word document builder
# ============================================================
def build_word_document(
    structured_data: FormattedDocumentSchema,
    rules: FormattingRules,
    output_path: str,
    include_toc: bool = True,
    include_list_of_tables: bool = True,
    include_list_of_figures: bool = True,
    front_matter_num_style: Literal["lowerRoman", "upperRoman", "decimal"] = "lowerRoman",
    main_start_page: int = 1,
    page_break_before_h1: bool = True,
    number_headings: bool = True,
    numbering_scope: Literal["full_document", "from_introduction"] = "from_introduction",
    table_style: Optional[TableStyleOptions] = None,
) -> str:
    doc = Document()
    lang = rules.language
    table_style = table_style or TableStyleOptions()

    if lang == "ar":
        normal_pPr = doc.styles["Normal"]._element.get_or_add_pPr()
        if normal_pPr.find(qn("w:bidi")) is None:
            bidi_def = OxmlElement("w:bidi")
            bidi_def.set(qn("w:val"), "1")
            normal_pPr.append(bidi_def)

    abstract_content = extract_and_separate_abstract(structured_data, rules.abstract_text)
    has_front_matter = bool(
        (rules.cover_page and rules.cover_page.enabled)
        or bool(abstract_content) or include_toc
        or include_list_of_tables or include_list_of_figures
    )

    first_section = doc.sections[0]
    configure_section_layout_and_headers(
        first_section, rules,
        page_num_style=(front_matter_num_style if has_front_matter else "decimal"),
        start_at=(1 if has_front_matter else int(main_start_page)),
        unlink_from_previous=False,
    )

    if rules.cover_page and rules.cover_page.enabled:
        add_cover_page(doc, rules)
    if abstract_content:
        add_abstract_page(doc, abstract_content, rules)
    if include_toc:
        add_table_of_contents(doc, rules)
    add_lists_of_tables_and_figures(
        doc, rules,
        include_tables=include_list_of_tables,
        include_figures=include_list_of_figures,
    )

    if has_front_matter:
        main_section = doc.add_section(WD_SECTION.NEW_PAGE)
        configure_section_layout_and_headers(
            main_section, rules, page_num_style="decimal",
            start_at=int(main_start_page), unlink_from_previous=True,
        )

    default_side = WD_ALIGN_PARAGRAPH.RIGHT if lang == "ar" else WD_ALIGN_PARAGRAPH.LEFT
    content_align = resolve_alignment(rules, default_side)

    numbering_state = _detect_existing_numbering(structured_data)
    if numbering_scope == "from_introduction":
        numbering_started, start_idx = _find_introduction_index(structured_data)
    else:
        numbering_started, start_idx = True, 0

    first_h1_seen = False
    h1_count = 0
    h2_count = 0
    h3_count = 0
    skip_numbering = numbering_state["has_numbering"]

    for idx, block in enumerate(structured_data.blocks):
        text_content = block.content if isinstance(block.content, str) else ""

        if block.block_type == "table" and isinstance(block.content, TableContent):
            prev_is_caption = (
                idx > 0 and structured_data.blocks[idx - 1].block_type == "caption"
            )
            if not prev_is_caption:
                title = "بيانات الجدول" if lang == "ar" else "Table Data"
                prefix = "جدول " if lang == "ar" else "Table "
                add_caption_block(doc, f"{prefix}: {title}", rules)
            add_formatted_table(doc, block.content, rules, table_style)
            continue

        if block.block_type == "bullet_list" and isinstance(block.content, BulletListContent):
            add_bullet_list_block(doc, block.content, rules)
            continue

        if block.block_type == "code":
            add_code_block(doc, text_content, rules)
            continue

        if block.block_type == "title":
            p = doc.add_paragraph(style="Title")
            p.paragraph_format.line_spacing = rules.line_spacing
            p.paragraph_format.space_after = Pt(14)
            set_paragraph_direction_and_align(p, lang, WD_ALIGN_PARAGRAPH.CENTER)
            run = p.add_run(text_content)
            set_run_style(run, lang, rules.font_name, rules.heading_1_size + 2, bold=True)
            continue

        if block.block_type == "heading_1":
            skip_num = is_unnumbered_heading(text_content)
            original = strip_existing_heading_numbering(text_content)
            should_number = (
                number_headings
                and not skip_num
                and numbering_started
                and idx >= start_idx
                and not skip_numbering
            )
            if should_number:
                h1_count += 1
                h2_count = 0
                h3_count = 0
                display_title = f"{h1_count}. {original}"
            else:
                display_title = original

            p = doc.add_heading(level=1)
            if page_break_before_h1 and first_h1_seen:
                p.paragraph_format.page_break_before = True
            first_h1_seen = True
            p.paragraph_format.line_spacing = rules.line_spacing
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(6)
            set_paragraph_direction_and_align(p, lang, content_align)
            if rules.h1_box_border:
                add_paragraph_box_border(
                    p, color_hex=rules.page_border_color or "1E3A5F", sz="6"
                )
            run = p.add_run(display_title)
            set_run_style(run, lang, rules.font_name, rules.heading_1_size,
                          bold=True, color=RGBColor(0, 0, 0))
            continue

        if block.block_type == "heading_2":
            original = strip_existing_heading_numbering(text_content)
            should_number = (
                number_headings and numbering_started
                and idx >= start_idx and not skip_numbering
            )
            if should_number:
                if h1_count == 0:
                    h1_count = 1
                h2_count += 1
                h3_count = 0
                display_title = f"{h1_count}.{h2_count} {original}"
            else:
                display_title = original

            p = doc.add_heading(level=2)
            p.paragraph_format.line_spacing = rules.line_spacing
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            set_paragraph_direction_and_align(p, lang, content_align)
            run = p.add_run(display_title)
            set_run_style(run, lang, rules.font_name, rules.heading_2_size,
                          bold=True, color=RGBColor(0, 0, 0))
            continue

        if block.block_type == "heading_3":
            original = strip_existing_heading_numbering(text_content)
            should_number = (
                number_headings and numbering_started
                and idx >= start_idx and not skip_numbering
            )
            if should_number:
                if h1_count == 0:
                    h1_count = 1
                if h2_count == 0:
                    h2_count = 1
                h3_count += 1
                display_title = f"{h1_count}.{h2_count}.{h3_count} {original}"
            else:
                display_title = original

            p = doc.add_heading(level=3)
            p.paragraph_format.line_spacing = rules.line_spacing
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(3)
            set_paragraph_direction_and_align(p, lang, content_align)
            run = p.add_run(display_title)
            set_run_style(run, lang, rules.font_name, rules.heading_3_size,
                          bold=True, color=RGBColor(0, 0, 0))
            continue

        if block.block_type == "caption":
            add_caption_block(doc, text_content, rules)
            continue

        if block.block_type == "quote":
            p = doc.add_paragraph(style="Quote")
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.left_indent = Cm(1.0)
            p.paragraph_format.right_indent = Cm(1.0)
            set_paragraph_direction_and_align(p, lang, content_align)
            run = p.add_run(text_content)
            set_run_style(run, lang, rules.font_name, rules.body_size - 1, italic=True)
            continue

        if block.block_type == "reference":
            p = doc.add_paragraph(style="Normal")
            p.paragraph_format.line_spacing = rules.line_spacing
            p.paragraph_format.space_after = Pt(6)
            set_paragraph_direction_and_align(p, lang, content_align)
            if content_align != WD_ALIGN_PARAGRAPH.CENTER and rules.hanging_indent_cm > 0:
                if default_side == WD_ALIGN_PARAGRAPH.RIGHT:
                    p.paragraph_format.right_indent = Cm(rules.hanging_indent_cm)
                    p.paragraph_format.first_line_indent = Cm(-rules.hanging_indent_cm)
                else:
                    p.paragraph_format.left_indent = Cm(rules.hanging_indent_cm)
                    p.paragraph_format.first_line_indent = Cm(-rules.hanging_indent_cm)
            run = p.add_run(text_content)
            set_run_style(run, lang, rules.font_name,
                          rules.body_size - 1 if lang == "ar" else rules.body_size)
            continue

        p = doc.add_paragraph(style="Normal")
        p.paragraph_format.line_spacing = rules.line_spacing
        p.paragraph_format.space_after = Pt(6)
        set_paragraph_direction_and_align(p, lang, content_align)
        if content_align != WD_ALIGN_PARAGRAPH.CENTER and rules.first_line_indent_cm > 0:
            if default_side == WD_ALIGN_PARAGRAPH.RIGHT:
                p.paragraph_format.right_indent = Cm(rules.first_line_indent_cm)
                p.paragraph_format.first_line_indent = Cm(-rules.first_line_indent_cm)
            else:
                p.paragraph_format.left_indent = Cm(rules.first_line_indent_cm)
                p.paragraph_format.first_line_indent = Cm(-rules.first_line_indent_cm)
        run = p.add_run(text_content)
        set_run_style(run, lang, rules.font_name, rules.body_size)

    doc.save(output_path)
    return output_path


# ============================================================
# Cell 13: Orchestrator
# ============================================================
def format_academic_document(
    raw_text: str = "",
    input_file_path: Optional[str] = None,
    language_mode: Literal["auto", "ar", "en"] = "auto",
    preset_name: str = "APA 7th",
    rules_text: str = "",
    use_ai_for_rules: bool = False,
    custom_rules: Optional[FormattingRules] = None,
    include_toc: bool = True,
    include_list_of_tables: bool = True,
    include_list_of_figures: bool = True,
    front_matter_num_style: Literal["lowerRoman", "upperRoman", "decimal"] = "lowerRoman",
    main_start_page: int = 1,
    page_break_before_h1: bool = True,
    number_headings: bool = True,
    numbering_scope: Literal["full_document", "from_introduction"] = "from_introduction",
    table_style: Optional[TableStyleOptions] = None,
    output_path: Optional[str] = None,
) -> tuple[str, Optional[str]]:
    combined_text = (raw_text or "").strip()
    if input_file_path:
        file_text = extract_text_from_file(input_file_path).strip()
        combined_text = (f"{combined_text}\n\n{file_text}".strip()
                         if combined_text else file_text)

    if not combined_text:
        raise ValueError("Please provide text or upload a file (.txt or .docx) to format.")

    resolved_lang: Literal["ar", "en"] = (
        detect_language(combined_text) if language_mode == "auto" else language_mode
    )

    rules = custom_rules or parse_formatting_rules(
        rules_text=rules_text, lang=resolved_lang,
        preset_name=preset_name, use_ai_for_rules=use_ai_for_rules,
    )
    rules.language = resolved_lang

    structured_doc = analyze_academic_text(
        raw_text=combined_text, lang=resolved_lang, citation_style=rules.citation_style,
    )
    extracted_abs = extract_and_separate_abstract(structured_doc, rules.abstract_text)
    if extracted_abs:
        rules.abstract_text = extracted_abs

    warning_msg = check_word_preservation(combined_text, structured_doc, rules.abstract_text)

    if not output_path:
        output_path = ("formatted_academic_paper.docx" if resolved_lang == "en"
                       else "بحث_أكاديمي_موحد.docx")

    build_word_document(
        structured_data=structured_doc, rules=rules, output_path=output_path,
        include_toc=include_toc,
        include_list_of_tables=include_list_of_tables,
        include_list_of_figures=include_list_of_figures,
        front_matter_num_style=front_matter_num_style,
        main_start_page=main_start_page,
        page_break_before_h1=page_break_before_h1,
        number_headings=number_headings,
        numbering_scope=numbering_scope,
        table_style=table_style,
    )

    notes = [warning_msg] if warning_msg else []
    return output_path, ("\n".join(notes) if notes else None)


# ============================================================
# Cell 14: Gradio UI
# ============================================================
CUSTOM_CSS = """
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;500;600;700&family=IBM+Plex+Sans+Arabic:wght@400;500;600;700&family=Inter:wght@400;500;600;700&display=swap');
:root {
--primary-navy: #1E3A5F;
--accent-blue: #2B6CB0;
--bg-canvas: #F4F7FA;
--bg-card: #FFFFFF;
--text-dark: #1A202C;
--text-muted: #5A6A7E;
--border-soft: #DCE4EE;
}
.gradio-container {
background-color: var(--bg-canvas) !important;
color: var(--text-dark) !important;
font-family: 'Cairo', 'IBM Plex Sans Arabic', 'Inter', sans-serif !important;
font-size: 14px !important;
line-height: 1.6 !important;
max-width: 1140px !important;
width: 100% !important;
margin: 0 auto !important;
padding: 16px !important;
}
.academic-header {
background: linear-gradient(135deg, #1E3A5F 0%, #2B6CB0 100%);
color: #FFFFFF !important;
padding: 20px 24px;
border-radius: 14px;
margin-bottom: 16px;
box-shadow: 0 6px 18px rgba(30, 58, 95, 0.14);
text-align: right;
}
.academic-header h1 {
margin: 0 0 6px 0 !important;
font-size: 24px !important;
font-weight: 700 !important;
color: #FFFFFF !important;
}
.academic-header p {
margin: 0 !important;
font-size: 14px !important;
color: #E6EEF8 !important;
font-weight: 400 !important;
}
.section-card {
background-color: var(--bg-card) !important;
border: 1px solid var(--border-soft) !important;
border-radius: 12px !important;
padding: 15px !important;
box-shadow: 0 2px 8px rgba(26, 32, 44, 0.04) !important;
margin-bottom: 10px !important;
}
.section-title {
font-size: 16px !important;
font-weight: 700 !important;
color: var(--primary-navy) !important;
margin-bottom: 10px !important;
text-align: right;
}
label, .gr-form label span {
font-size: 13.5px !important;
font-weight: 600 !important;
color: var(--text-dark) !important;
}
textarea, input[type="text"], input[type="number"] {
font-family: 'IBM Plex Sans Arabic', 'Cairo', 'Inter', sans-serif !important;
font-size: 14px !important;
line-height: 1.55 !important;
border-radius: 8px !important;
min-height: 42px !important;
}
button, .gr-button {
min-height: 44px !important;
border-radius: 10px !important;
}
button.primary, .gr-button-primary {
background: linear-gradient(135deg, #1E3A5F 0%, #2B6CB0 100%) !important;
color: #FFFFFF !important;
font-size: 15px !important;
font-weight: 700 !important;
min-height: 48px !important;
width: 100% !important;
border: none !important;
box-shadow: 0 4px 12px rgba(43, 108, 176, 0.25) !important;
transition: transform 0.15s ease, opacity 0.15s ease !important;
}
button.primary:hover, .gr-button-primary:hover {
opacity: 0.96 !important;
transform: translateY(-1px) !important;
}
@media (max-width: 768px) {
.gradio-container {
padding: 10px !important;
font-size: 13.5px !important;
}
.academic-header { padding: 16px !important; border-radius: 12px !important; margin-bottom: 12px !important; }
.academic-header h1 { font-size: 20px !important; }
.academic-header p { font-size: 13px !important; }
.section-card { padding: 12px !important; border-radius: 10px !important; }
.section-title { font-size: 15px !important; }
textarea, input[type="text"], input[type="number"] { font-size: 15px !important; }
}
"""


def run_gradio_formatter(
    uploaded_file,
    raw_text: str,
    language_mode: str,
    preset_name: str,
    alignment_val: str,
    page_border_val: str,
    border_color_val: str,
    h1_box_val: bool,
    font_choice: str,
    code_font_choice: str,
    body_size_val: int,
    h1_size_val: int,
    h2_size_val: int,
    line_spacing_val: float,
    margin_cm_val: float,
    first_line_indent_val: float,
    front_matter_num_style_val: str,
    main_start_page_val: int,
    page_break_before_h1_val: bool,
    number_headings_val: bool,
    numbering_scope_val: str,
    cover_enabled: bool,
    paper_title: str,
    author_name: str,
    affiliation: str,
    course_or_journal: str,
    date_text: str,
    running_head: str,
    abstract_text: str,
    include_toc: bool,
    include_list_of_tables: bool,
    include_list_of_figures: bool,
    table_enabled: bool,
    table_style_name: str,
    table_header_bold: bool,
    table_header_bg: str,
    table_header_text_color: str,
    table_header_fs: float,
    table_body_fs: float,
    table_font: str,
    table_align: str,
    table_row_height: float,
    table_padding: float,
    table_border_style: str,
    table_border_color: str,
    table_border_size: str,
    table_zebra: bool,
    table_zebra_color: str,
    table_repeat_header: bool,
    table_autofit: bool,
    use_ai_for_rules: bool,
    rules_text: str,
):
    try:
        file_path = resolve_uploaded_file_path(uploaded_file)

        sample = (raw_text or "").strip()
        if not sample and file_path:
            try:
                sample = extract_text_from_file(file_path)[:2000]
            except Exception:
                sample = ""
        lang_for_rules: Literal["ar", "en"] = (
            detect_language(sample) if language_mode == "auto" and sample
            else ("ar" if language_mode == "ar" else "en")
        )

        if use_ai_for_rules and (rules_text or "").strip():
            rules_obj = parse_formatting_rules(
                rules_text=rules_text, lang=lang_for_rules,
                preset_name=preset_name, use_ai_for_rules=True,
            )
            rules_obj = _apply_ui_overrides(
                rules_obj,
                font_name=font_choice, code_font_name=code_font_choice,
                body_size=body_size_val, heading_1_size=h1_size_val,
                heading_2_size=h2_size_val, line_spacing=line_spacing_val,
                margin_cm=margin_cm_val, first_line_indent_cm=first_line_indent_val,
            )
            rules_obj.alignment = alignment_val
            rules_obj.page_border_style = page_border_val
            rules_obj.page_border_color = (border_color_val or "1E3A5F").lstrip("#")
            rules_obj.h1_box_border = bool(h1_box_val)
            if cover_enabled:
                rules_obj.cover_page = CoverPageInfo(
                    enabled=True,
                    paper_title=paper_title.strip(), author_name=author_name.strip(),
                    affiliation=affiliation.strip(),
                    course_or_journal=course_or_journal.strip(),
                    date_text=date_text.strip(),
                )
            if running_head.strip():
                rules_obj.running_head = running_head.strip()
            if (abstract_text or "").strip():
                rules_obj.abstract_text = abstract_text.strip()
        else:
            rules_obj = build_rules_without_ai(
                lang=lang_for_rules, preset_name=preset_name,
                cover_enabled=cover_enabled,
                paper_title=paper_title.strip(), author_name=author_name.strip(),
                affiliation=affiliation.strip(),
                course_or_journal=course_or_journal.strip(),
                date_text=date_text.strip(),
                running_head=running_head.strip() or None,
                abstract_text=(abstract_text or "").strip(),
                font_name=font_choice, code_font_name=code_font_choice,
                body_size=body_size_val, heading_1_size=h1_size_val,
                heading_2_size=h2_size_val,
                line_spacing=line_spacing_val, margin_cm=margin_cm_val,
                first_line_indent_cm=first_line_indent_val,
                alignment=alignment_val,
                page_border_style=page_border_val,
                page_border_color=border_color_val,
                h1_box_border=h1_box_val,
            )

        table_obj = TableStyleOptions(
            enabled=bool(table_enabled),
            style_name=table_style_name or "Table Grid",
            header_bold=bool(table_header_bold),
            header_bg_color=(table_header_bg or "1E3A5F").lstrip("#"),
            header_text_color=(table_header_text_color or "FFFFFF").lstrip("#"),
            header_font_size=int(table_header_fs) if table_header_fs else None,
            body_font_size=int(table_body_fs) if table_body_fs else None,
            font_name=table_font if table_font and table_font != "auto" else None,
            align_text=table_align,
            row_height_cm=float(table_row_height) if table_row_height else None,
            cell_padding_twips=int(table_padding),
            border_style=table_border_style,
            border_color=(table_border_color or "1E3A5F").lstrip("#"),
            border_size=str(table_border_size or "4"),
            zebra_striping=bool(table_zebra),
            zebra_color=(table_zebra_color or "F4F7FA").lstrip("#"),
            repeat_header_row=bool(table_repeat_header),
            auto_fit_columns=bool(table_autofit),
        )

        out_file, warn_msg = format_academic_document(
            raw_text=raw_text or "",
            input_file_path=file_path,
            language_mode=language_mode,
            preset_name=preset_name,
            custom_rules=rules_obj,
            include_toc=include_toc,
            include_list_of_tables=include_list_of_tables,
            include_list_of_figures=include_list_of_figures,
            front_matter_num_style=front_matter_num_style_val,
            main_start_page=int(main_start_page_val or 1),
            page_break_before_h1=bool(page_break_before_h1_val),
            number_headings=bool(number_headings_val),
            numbering_scope=numbering_scope_val,
            table_style=table_obj,
            output_path="gradio_formatted_paper.docx",
        )

        msg = (
            "✅ تم التنسيق بنجاح مع الحفاظ الحرفي على النص، وتمييز الأكواد، "
            "والتعداد النقطي، وتنسيق الجداول وفق خياراتك!\n"
            f"📄 الملف: {out_file}\n"
            "💡 افتح الملف في Word ووافق على تحديث الحقول (Update Field) "
            "لعرض TOC وقوائم الجداول والأشكال."
        )
        if warn_msg:
            msg += f"\n⚠ {warn_msg}"
        return msg, out_file
    except Exception as e:
        return f"حدث خطأ أثناء التنسيق: {e}", None


with gr.Blocks(title="Unified Academic Research Formatter") as demo:
    gr.HTML("""
    <div class="academic-header">
        <h1>منسّق الأبحاث الأكاديمية الموحد</h1>
        <p>واجهة متجاوبة للكمبيوتر والهاتف تحفظ كلمات النص حرفياً دون حذف أو تغيير،
        وتميّز الأكواد والتعداد النقطي، وتنسّق الجداول بخيارات مستقلة،
        وتدعم الترقيم الهرمي الذكي.</p>
    </div>
    """)

    with gr.Row():
        with gr.Column(scale=1, elem_classes=["section-card"]):
            gr.HTML('<div class="section-title">المحتوى واللغة</div>')
            file_in = gr.File(label="رفع ملف (.docx أو .txt)",
                              file_types=[".docx", ".txt"])
            text_in = gr.Textbox(
                label="أو أدخل النص الأكاديمي مباشرة", lines=7,
                placeholder="اكتب أو الصق نص البحث أو الجداول أو التعداد النقطي...",
            )
            abstract_tb = gr.Textbox(
                label="الملخص / Abstract (يُوضع بعد صفحة الغلاف)",
                lines=4,
                placeholder="اكتب ملخص البحث هنا (أو اتركه فارغاً لاستخراجه تلقائياً)...",
            )
            with gr.Row():
                lang_dd = gr.Dropdown(["auto", "ar", "en"], value="auto", label="اللغة")
                preset_dd = gr.Dropdown(["APA 7th", "IEEE", "MLA 9th"],
                                        value="APA 7th", label="أسلوب التوثيق")

        with gr.Column(scale=1, elem_classes=["section-card"]):
            gr.HTML('<div class="section-title">الهيكلة، الفواصل، والترقيم</div>')
            toc_cb = gr.Checkbox(value=True, label="إضافة جدول المحتويات التفاعلي (TOC)")
            lot_cb = gr.Checkbox(value=True, label="إضافة قائمة الجداول التلقائية")
            lof_cb = gr.Checkbox(value=True, label="إضافة قائمة الأشكال التلقائية")
            page_break_h1_cb = gr.Checkbox(value=True,
                                           label="فصل صفحة قبل كل عنوان رئيسي جديد")
            number_headings_cb = gr.Checkbox(value=True,
                                             label="تفعيل الترقيم الهرمي للعناوين")
            numbering_scope_dd = gr.Dropdown(
                choices=[
                    ("يبدأ من عنوان المقدمة فقط", "from_introduction"),
                    ("من بداية المستند بالكامل", "full_document"),
                ],
                value="from_introduction",
                label="نطاق الترقيم الهرمي",
                info="إذا كان الملف مُرقّماً مسبقاً هرمياً، فلن يُعاد الترقيم تلقائياً.",
            )
            cover_cb = gr.Checkbox(value=True, label="إضافة صفحة غلاف")
            with gr.Row():
                front_num_dd = gr.Dropdown(
                    choices=[
                        ("روماني صغير (i, ii, iii...)", "lowerRoman"),
                        ("روماني كبير (I, II, III...)", "upperRoman"),
                        ("أرقام عادية (1, 2, 3...)", "decimal"),
                    ],
                    value="lowerRoman", label="ترقيم المقطع التمهيدي",
                )
                main_start_num = gr.Number(value=1, precision=0, minimum=1,
                                           label="بداية ترقيم المقطع الثاني")

            with gr.Accordion("المحاذاة، الإطارات، الخطوط، والأحجام", open=True):
                with gr.Row():
                    align_dd = gr.Dropdown(
                        choices=[
                            ("تلقائي حسب اللغة", "auto"),
                            ("محاذاة لليمين", "right"),
                            ("توسيط", "center"),
                            ("محاذاة لليسار", "left"),
                            ("ضبط كامل (Justified)", "justified"),
                        ],
                        value="auto", label="محاذاة النص والعناوين",
                    )
                    page_border_dd = gr.Dropdown(
                        choices=[
                            ("بدون إطار صفحة", "none"),
                            ("إطار مفرد (Single)", "single"),
                            ("إطار مزدوج (Double)", "double"),
                            ("إطار متقطع (Dashed)", "dashed"),
                            ("إطار منقط (Dotted)", "dotted"),
                        ],
                        value="none", label="إطار الصفحة",
                    )
                    border_color_dd = gr.Dropdown(
                        choices=[
                            ("كحلي أكاديمي", "1E3A5F"),
                            ("أسود كلاسيكي", "000000"),
                            ("أزرق فولاذي", "2B6CB0"),
                            ("رمادي داكن", "4A5568"),
                        ],
                        value="1E3A5F", label="لون الإطار",
                    )
                    h1_box_cb = gr.Checkbox(value=False,
                                            label="إطار حول العناوين الرئيسية")
                with gr.Row():
                    font_dd = gr.Dropdown(
                        choices=["auto", "Simplified Arabic", "Traditional Arabic",
                                 "Times New Roman", "Arial", "Calibri"],
                        value="auto", label="خط النص الأكاديمي",
                    )
                    code_font_dd = gr.Dropdown(
                        choices=["Consolas", "Courier New", "Lucida Console"],
                        value="Consolas", label="خط الأكواد",
                    )
                    line_spacing_num = gr.Number(value=1.5, step=0.05,
                                                 minimum=1.0, maximum=3.0,
                                                 label="تباعد الأسطر")
                    margin_cm_num = gr.Number(value=2.54, step=0.1,
                                              minimum=1.0, maximum=5.0,
                                              label="الهوامش (سم)")
                with gr.Row():
                    indent_cm_num = gr.Number(value=0.75, step=0.05,
                                              minimum=0.0, maximum=3.0,
                                              label="المسافة البادئة (سم)")
                    body_size_num = gr.Number(value=14, precision=0,
                                              minimum=8, maximum=24,
                                              label="حجم خط المتن (pt)")
                    h1_size_num = gr.Number(value=16, precision=0,
                                            minimum=10, maximum=30,
                                            label="حجم H1 (pt)")
                    h2_size_num = gr.Number(value=15, precision=0,
                                            minimum=9, maximum=26,
                                            label="حجم H2 (pt)")

    with gr.Accordion("تنسيق الجداول (خيارات مستقلة)", open=False):
        table_enabled_cb = gr.Checkbox(
            value=True, label="تفعيل تنسيق الجداول المخصص"
        )
        with gr.Row():
            table_style_dd = gr.Dropdown(
                choices=["Table Grid", "Light Grid Accent 1",
                         "Light List Accent 1", "Medium Shading 1 Accent 1",
                         "Medium List 1 Accent 1", "Light Shading Accent 1"],
                value="Table Grid", label="النمط الأساسي للجدول",
            )
            table_align_dd = gr.Dropdown(
                choices=[
                    ("تلقائي حسب اللغة", "auto"),
                    ("توسيط", "center"),
                    ("يمين", "right"),
                    ("يسار", "left"),
                    ("ضبط كامل", "justified"),
                ],
                value="center", label="محاذاة نص الخلايا",
            )
            table_font_dd = gr.Dropdown(
                choices=["auto", "Simplified Arabic", "Traditional Arabic",
                         "Times New Roman", "Arial", "Calibri"],
                value="auto", label="خط الجدول",
            )
        with gr.Row():
            table_header_bold_cb = gr.Checkbox(value=True,
                                               label="خط عريض لصف الرأس")
            table_header_bg_tb = gr.Textbox(
                value="1E3A5F",
                label="لون خلفية صف الرأس (hex)",
            )
            table_header_color_tb = gr.Textbox(
                value="FFFFFF",
                label="لون نص صف الرأس (hex)",
            )
        with gr.Row():
            table_header_fs_num = gr.Number(
                value=0, precision=0, minimum=0, maximum=30,
                label="حجم خط الرأس (0 = تلقائي)",
            )
            table_body_fs_num = gr.Number(
                value=0, precision=0, minimum=0, maximum=30,
                label="حجم خط المتن (0 = تلقائي)",
            )
            table_row_height_num = gr.Number(
                value=0.0, step=0.05, minimum=0.0, maximum=3.0,
                label="ارتفاع الصف (سم، 0 = تلقائي)",
            )
            table_padding_num = gr.Number(
                value=80, precision=0, minimum=0, maximum=300,
                label="هامش الخلايا (twips)",
            )
        with gr.Row():
            table_border_style_dd = gr.Dropdown(
                choices=[("مفرد", "single"), ("مزدوج", "double"),
                         ("متقطع", "dashed"), ("منقط", "dotted"),
                         ("بدون", "none")],
                value="single", label="نمط حدود الجدول",
            )
            table_border_color_tb = gr.Textbox(value="1E3A5F",
                                               label="لون الحدود (hex)")
            table_border_size_tb = gr.Textbox(value="4",
                                              label="سماكة الحدود (1-24)")
        with gr.Row():
            table_zebra_cb = gr.Checkbox(value=False,
                                          label="تظليل الصفوف بالتناوب")
            table_zebra_color_tb = gr.Textbox(value="F4F7FA",
                                               label="لون التظليل (hex)")
            table_repeat_header_cb = gr.Checkbox(
                value=True, label="تكرار صف الرأس في كل صفحة"
            )
            table_autofit_cb = gr.Checkbox(value=True,
                                            label="ملاءمة الأعمدة تلقائياً")

    with gr.Accordion("بيانات صفحة الغلاف والعنوان العلوي", open=False):
        title_tb = gr.Textbox(label="عنوان البحث",
                              placeholder="مثال: تطبيقات الذكاء الاصطناعي في التعليم")
        author_tb = gr.Textbox(label="اسم الباحث", placeholder="مثال: عماد الرحيمي")
        affil_tb = gr.Textbox(label="الجهة / الجامعة / القسم")
        course_tb = gr.Textbox(label="المقرر / المجلة")
        date_tb = gr.Textbox(label="التاريخ", value="ديسمبر 2026")
        head_tb = gr.Textbox(label="العنوان العلوي (Running Head)")

    with gr.Accordion("خيارات متقدمة (تحليل شروط إضافية بالذكاء الاصطناعي)",
                      open=False):
        ai_rules_cb = gr.Checkbox(
            value=False,
            label="تفعيل Gemini لتحليل شروط إضافية (يستهلك طلباً إضافياً)",
        )
        rules_tb = gr.Textbox(label="شروط تنسيق إضافية", lines=3)

    btn = gr.Button("تنسيق المستند", variant="primary")

    with gr.Column(elem_classes=["section-card"]):
        gr.HTML('<div class="section-title">النتيجة والتحميل</div>')
        status_out = gr.Textbox(label="حالة التنفيذ", interactive=False, lines=4)
        file_out = gr.File(label="تحميل ملف Word المنسّق (.docx)")

    btn.click(
        fn=run_gradio_formatter,
        inputs=[
            file_in, text_in, lang_dd, preset_dd,
            align_dd, page_border_dd, border_color_dd, h1_box_cb,
            font_dd, code_font_dd,
            body_size_num, h1_size_num, h2_size_num,
            line_spacing_num, margin_cm_num, indent_cm_num,
            front_num_dd, main_start_num,
            page_break_h1_cb, number_headings_cb, numbering_scope_dd,
            cover_cb, title_tb, author_tb, affil_tb,
            course_tb, date_tb, head_tb, abstract_tb,
            toc_cb, lot_cb, lof_cb,
            table_enabled_cb, table_style_dd,
            table_header_bold_cb, table_header_bg_tb, table_header_color_tb,
            table_header_fs_num, table_body_fs_num,
            table_font_dd, table_align_dd,
            table_row_height_num, table_padding_num,
            table_border_style_dd, table_border_color_tb, table_border_size_tb,
            table_zebra_cb, table_zebra_color_tb,
            table_repeat_header_cb, table_autofit_cb,
            ai_rules_cb, rules_tb,
        ],
        outputs=[status_out, file_out],
    )

# ============================================================
# تشغيل التطبيق على Render
# ============================================================
if __name__ == "__main__":
    demo.queue().launch(server_name="0.0.0.0", server_port=int(os.environ.get("PORT", 7860)))