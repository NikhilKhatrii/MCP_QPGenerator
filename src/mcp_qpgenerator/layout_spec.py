"""
Extensible Reference Layout Specification, DOCX layout extractor, and high-fidelity DOCX renderer.
Preserves page geometry, typography, header/logo placement, metadata tables, instructions,
section styling, page breaks, right-aligned marks, MCQ option layouts, and footer page numbers.
"""

from __future__ import annotations

import pathlib
import re
from typing import Literal

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.shared import Inches, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from pydantic import BaseModel, Field


class PageSpec(BaseModel):
    width_inches: float = Field(default=8.27, gt=1.0)
    height_inches: float = Field(default=11.69, gt=1.0)
    left_margin_inches: float = Field(default=0.9, ge=0.2)
    right_margin_inches: float = Field(default=0.9, ge=0.2)
    top_margin_inches: float = Field(default=0.8, ge=0.2)
    bottom_margin_inches: float = Field(default=0.8, ge=0.2)
    header_distance_inches: float = Field(default=0.4, ge=0.0)
    footer_distance_inches: float = Field(default=0.5, ge=0.0)


class TypographySpec(BaseModel):
    font_family: str = Field(default="Times New Roman")
    body_size_pt: float = Field(default=11.0, gt=5.0)
    heading1_size_pt: float = Field(default=12.0, gt=5.0)
    heading2_size_pt: float = Field(default=12.0, gt=5.0)
    heading1_align: Literal["left", "center", "right"] = "center"
    heading2_align: Literal["left", "center", "right"] = "left"
    line_spacing: float = Field(default=1.15, gt=0.5)
    space_after_pt: float = Field(default=4.0, ge=0.0)


class HeaderSpec(BaseModel):
    logo_path: str = Field(default="")
    logo_width_inches: float = Field(default=0.7, gt=0.1)
    logo_height_inches: float = Field(default=0.9, gt=0.1)
    logo_position: Literal["none", "left", "center", "right"] = "none"
    text_align: Literal["left", "center", "right"] = "center"
    bold_lines: bool = True


class MetadataTableSpec(BaseModel):
    enabled: bool = True
    num_columns: int = Field(default=2, ge=1, le=6)
    column_widths_inches: list[float] = Field(default_factory=list)
    borders: Literal["none", "single"] = "none"
    bold_labels: bool = True


class InstructionsSpec(BaseModel):
    heading_bold: bool = True
    numbering_style: Literal["1)", "1."] = "1."
    bold: bool = False
    italic: bool = False
    left_indent_inches: float = Field(default=0.3, ge=0.0)


class QuestionLayoutSpec(BaseModel):
    marks_alignment: Literal["right", "inline"] = "right"
    mcq_option_layout: Literal["horizontal", "two_column", "vertical"] = "vertical"
    subquestion_indent_inches: float = Field(default=0.35, ge=0.0)


class SectionSpec(BaseModel):
    uppercase: bool = False
    align: Literal["left", "center", "right"] = "center"
    page_break_before: bool = False


class FooterSpec(BaseModel):
    show_page_number: bool = True
    align: Literal["left", "center", "right"] = "center"


class ReferenceLayoutSpec(BaseModel):
    """Extensible layout specification extracted from or supplied for a reference paper."""

    page: PageSpec = Field(default_factory=PageSpec)
    typography: TypographySpec = Field(default_factory=TypographySpec)
    header: HeaderSpec = Field(default_factory=HeaderSpec)
    metadata_table: MetadataTableSpec = Field(default_factory=MetadataTableSpec)
    instructions: InstructionsSpec = Field(default_factory=InstructionsSpec)
    question_layout: QuestionLayoutSpec = Field(default_factory=QuestionLayoutSpec)
    sections: SectionSpec = Field(default_factory=SectionSpec)
    footer: FooterSpec = Field(default_factory=FooterSpec)
    unsupported_features: list[str] = Field(default_factory=list)


_ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
}


def _align_from_docx(val) -> Literal["left", "center", "right"]:
    if val == WD_ALIGN_PARAGRAPH.CENTER:
        return "center"
    if val == WD_ALIGN_PARAGRAPH.RIGHT:
        return "right"
    return "left"


def _detect_visible_borders(table: Table) -> Literal["none", "single"]:
    tbl_pr = table._tbl.tblPr
    if tbl_pr is not None:
        borders = tbl_pr.find(qn("w:tblBorders"))
        if borders is not None:
            for edge in borders:
                val = edge.get(qn("w:val"), "single")
                if val not in ("none", "nil"):
                    return "single"
            return "none"
    return "none"


def extract_layout_spec_from_docx(
    docx_path: pathlib.Path,
    asset_dir: pathlib.Path,
    asset_prefix: str,
) -> tuple[ReferenceLayoutSpec, str]:
    """
    Inspect a reference .docx file and extract:
      1. A ReferenceLayoutSpec capturing geometry, typography, logo, tables, instructions,
         MCQ layout, marks alignment, section breaks, and footer page numbering.
      2. A structural Markdown template (without copying original questions/answers).
    """
    doc = Document(str(docx_path))
    sec0 = doc.sections[0]
    unsupported: list[str] = []

    page = PageSpec(
        width_inches=round(sec0.page_width.inches, 2),
        height_inches=round(sec0.page_height.inches, 2),
        left_margin_inches=round(sec0.left_margin.inches, 2),
        right_margin_inches=round(sec0.right_margin.inches, 2),
        top_margin_inches=round(sec0.top_margin.inches, 2),
        bottom_margin_inches=round(sec0.bottom_margin.inches, 2),
        header_distance_inches=round(sec0.header_distance.inches, 2) if sec0.header_distance else 0.4,
        footer_distance_inches=round(sec0.footer_distance.inches, 2) if sec0.footer_distance else 0.5,
    )

    # Typography
    style_map = {s.name: s for s in doc.styles}
    font_family = "Times New Roman"
    body_size = 11.0
    if "Normal" in style_map and style_map["Normal"].font.name:
        font_family = style_map["Normal"].font.name
    if "Body Text" in style_map and style_map["Body Text"].font.size:
        body_size = style_map["Body Text"].font.size.pt
    elif "Normal" in style_map and style_map["Normal"].font.size:
        body_size = style_map["Normal"].font.size.pt

    h1_size = (
        style_map["Heading 1"].font.size.pt
        if "Heading 1" in style_map and style_map["Heading 1"].font.size
        else body_size
    )
    h1_align = (
        _align_from_docx(style_map["Heading 1"].paragraph_format.alignment)
        if "Heading 1" in style_map
        else "center"
    )
    h2_size = (
        style_map["Heading 2"].font.size.pt
        if "Heading 2" in style_map and style_map["Heading 2"].font.size
        else body_size
    )
    h2_align = (
        _align_from_docx(style_map["Heading 2"].paragraph_format.alignment)
        if "Heading 2" in style_map
        else "left"
    )

    typography = TypographySpec(
        font_family=font_family,
        body_size_pt=body_size,
        heading1_size_pt=h1_size,
        heading2_size_pt=h2_size,
        heading1_align=h1_align,
        heading2_align=h2_align,
    )

    # Logo extraction (first embedded image in document)
    header_spec = HeaderSpec()
    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            ext = pathlib.Path(rel.target_ref).suffix.lower() or ".png"
            logo_file = asset_dir / f"{asset_prefix}_logo{ext}"
            logo_file.write_bytes(rel.target_part.blob)
            header_spec.logo_path = str(logo_file)
            header_spec.logo_position = "left"
            break

    # Extract extent from first paragraph containing drawing if available
    if header_spec.logo_path and doc.paragraphs:
        for p in doc.paragraphs[:5]:
            extents = p._p.xpath(".//*[local-name()='extent']")
            if extents:
                cx = int(extents[0].get("cx", 0)) / 914400
                cy = int(extents[0].get("cy", 0)) / 914400
                if cx > 0.1 and cy > 0.1:
                    header_spec.logo_width_inches = round(cx, 2)
                    header_spec.logo_height_inches = round(cy, 2)
                break

    # Metadata table detection (first table with >= 2 columns)
    meta_spec = MetadataTableSpec(enabled=False)
    if doc.tables:
        t0 = doc.tables[0]
        ncols = len(t0.columns)
        if ncols >= 2:
            widths = [
                round(cell.width.inches, 2) if cell.width else 2.0
                for cell in t0.rows[0].cells
            ]
            meta_spec = MetadataTableSpec(
                enabled=True,
                num_columns=ncols,
                column_widths_inches=widths,
                borders=_detect_visible_borders(t0),
                bold_labels=True,
            )

    # Detect instructions styling, MCQ layout, marks alignment, section headings, page breaks
    instr_bold = False
    instr_italic = False
    mcq_layout: Literal["horizontal", "two_column", "vertical"] = "vertical"
    marks_align: Literal["right", "inline"] = "inline"
    sec_uppercase = False
    has_page_breaks = False
    header_lines_count = 0
    section_titles: list[str] = []

    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            p = Paragraph(child, doc)
            txt = p.text.strip()
            if child.xpath(".//w:br[@w:type='page']"):
                has_page_breaks = True
            if re.search(r"\t\[\d+\]\s*$", p.text) or re.search(r"\[\d+\]\s*$", txt):
                if "\t" in p.text:
                    marks_align = "right"
            if re.search(r"\ba\s*\..*\tb\s*\.", p.text, re.IGNORECASE):
                mcq_layout = "horizontal"
            if p.style and p.style.name == "List Paragraph":
                for r in p.runs:
                    if r.bold and r.italic:
                        instr_bold = True
                        instr_italic = True
                        break
            if txt and p.style and p.style.name == "Heading 1":
                section_titles.append(txt)
                if txt == txt.upper():
                    sec_uppercase = True
            if txt and len(section_titles) == 0 and header_lines_count < 6:
                if not txt.lower().startswith("instructions"):
                    header_lines_count += 1
        elif isinstance(child, CT_Tbl):
            t = Table(child, doc)
            if len(t.columns) == 4:
                row0_text = " ".join(c.text.strip().lower() for c in t.rows[0].cells)
                if "a" in row0_text and "b" in row0_text and "c" in row0_text:
                    mcq_layout = "horizontal"
            elif len(t.columns) == 2 and len(t.rows) == 2:
                all_txt = " ".join(c.text.strip().lower() for r in t.rows for c in r.cells)
                if "a." in all_txt and "b." in all_txt and "c." in all_txt:
                    mcq_layout = "two_column"

    # Footer page number detection
    show_page_num = False
    footer_align: Literal["left", "center", "right"] = "center"
    for p in sec0.footer.paragraphs:
        instrs = "".join(e.text or "" for e in p._p.xpath(".//w:instrText"))
        if "PAGE" in instrs.upper():
            show_page_num = True
            if p.alignment is not None:
                footer_align = _align_from_docx(p.alignment)
            break

    # Detect unsupported complex shapes/SmartArt if present
    if doc.element.body.xpath(".//*[local-name()='txbxContent']"):
        unsupported.append("Floating text boxes detected in reference; approximated using structured paragraphs/tables.")

    spec = ReferenceLayoutSpec(
        page=page,
        typography=typography,
        header=header_spec,
        metadata_table=meta_spec,
        instructions=InstructionsSpec(
            heading_bold=True,
            numbering_style="1)",
            bold=instr_bold,
            italic=instr_italic,
        ),
        question_layout=QuestionLayoutSpec(
            marks_alignment=marks_align,
            mcq_option_layout=mcq_layout,
        ),
        sections=SectionSpec(
            uppercase=sec_uppercase,
            align=h1_align,
            page_break_before=has_page_breaks,
        ),
        footer=FooterSpec(
            show_page_number=show_page_num,
            align=footer_align,
        ),
        unsupported_features=unsupported,
    )

    # Build a clean structural Markdown template preserving layout blocks (NO reference questions copied)
    md_lines: list[str] = [
        "<!-- HEADER_BLOCK -->",
        "**{{university_name}}**",
        "**{{college_name}}**",
        "**{{exam_title}}**",
        "**{{faculty}}**",
        "<!-- END_HEADER_BLOCK -->",
        "",
    ]
    if meta_spec.enabled:
        if meta_spec.num_columns >= 3:
            md_lines += [
                "| | | |",
                "| --- | --- | --- |",
                "| **Program:** {{course}} | **Semester:** {{semester}} | |",
                "| **Code:** {{program_code}} | | **SET:** {{set_code}} |",
                "| **Class:** {{class_name}} | | **Marks:** {{total_marks}} |",
                "| **Name of the Course:** {{subject_name}} | | **Time:** {{duration}} |",
                "| **Course Code:** {{subject_code}} | | **Paper:** {{paper_no}} |",
                "",
            ]
        else:
            md_lines += [
                "| | |",
                "| --- | --- |",
                "| **Subject:** {{subject_name}} ({{subject_code}}) | **Max Marks:** {{total_marks}} |",
                "| **Course:** {{course}}, {{semester}} | **Time:** {{duration}} |",
                "",
            ]

    md_lines += [
        "## Instructions to the candidate:",
        "",
        "{{instructions}}",
        "",
    ]

    sec_headings = section_titles or ["SECTION: A", "SECTION: B"]
    for idx, sec_name in enumerate(sec_headings, 1):
        md_lines += [
            f"# {sec_name}",
            "",
            f"## Q{idx}) {{question_group_title_{idx}}} [{{section_{idx}_marks}}]",
            "",
            f"1. {{q{idx}_1}}",
            "   - a. {{opt_a}} | b. {{opt_b}} | c. {{opt_c}} | d. {{opt_d}}"
            if idx == 1 and mcq_layout == "horizontal"
            else f"   a. {{subq_{idx}_a}}",
            "",
        ]

    return spec, "\n".join(md_lines)


def _set_run_font(run, font_family: str, size_pt: float, bold: bool | None = None, italic: bool | None = None) -> None:
    run.font.name = font_family
    run.font.size = Pt(size_pt)
    run.font.color.rgb = RGBColor(0, 0, 0)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    rfonts = run._element.get_or_add_rPr().get_or_add_rFonts()
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), font_family)


def _add_inline_runs(para: Paragraph, text: str, font_family: str, size_pt: float, base_bold: bool = False, base_italic: bool = False) -> None:
    """Parse simple **bold** and *italic* spans into styled runs."""
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            run = para.add_run(tok[2:-2])
            _set_run_font(run, font_family, size_pt, bold=True, italic=base_italic)
        elif tok.startswith("*") and tok.endswith("*"):
            run = para.add_run(tok[1:-1])
            _set_run_font(run, font_family, size_pt, bold=base_bold, italic=True)
        else:
            run = para.add_run(tok)
            _set_run_font(run, font_family, size_pt, bold=base_bold, italic=base_italic)


def _set_table_borders(table: Table, border_style: Literal["none", "single"]) -> None:
    tbl_pr = table._tbl.tblPr
    existing = tbl_pr.find(qn("w:tblBorders"))
    if existing is not None:
        tbl_pr.remove(existing)
    if border_style == "none":
        xml = (
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            "</w:tblBorders>"
        )
    else:
        xml = (
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '<w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '<w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '<w:insideH w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '<w:insideV w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            "</w:tblBorders>"
        )
    tbl_pr.append(parse_xml(xml))


def _add_page_number_footer(doc: Document, spec: ReferenceLayoutSpec) -> None:
    if not spec.footer.show_page_number:
        return
    footer = doc.sections[0].footer
    para = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    para.alignment = _ALIGN_MAP[spec.footer.align]
    run = para.add_run()
    _set_run_font(run, spec.typography.font_family, spec.typography.body_size_pt)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_end)


def _render_header_block(doc: Document, header_lines: list[str], spec: ReferenceLayoutSpec) -> None:
    logo_exists = bool(spec.header.logo_path and pathlib.Path(spec.header.logo_path).is_file())
    usable_width = spec.page.width_inches - spec.page.left_margin_inches - spec.page.right_margin_inches

    if logo_exists and spec.header.logo_position == "left":
        table = doc.add_table(rows=1, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        _set_table_borders(table, "none")
        logo_col_w = min(spec.header.logo_width_inches + 0.25, usable_width * 0.28)
        text_col_w = usable_width - logo_col_w
        c0, c1 = table.rows[0].cells
        c0.width = Inches(logo_col_w)
        c1.width = Inches(text_col_w)

        p_logo = c0.paragraphs[0]
        p_logo.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_logo.paragraph_format.space_after = Pt(0)
        p_logo.add_run().add_picture(
            spec.header.logo_path,
            width=Inches(spec.header.logo_width_inches),
            height=Inches(spec.header.logo_height_inches),
        )

        for idx, line in enumerate(header_lines):
            p = c1.paragraphs[0] if idx == 0 else c1.add_paragraph()
            p.alignment = _ALIGN_MAP[spec.header.text_align]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1.5)
            _add_inline_runs(
                p,
                line,
                spec.typography.font_family,
                spec.typography.heading1_size_pt,
                base_bold=spec.header.bold_lines,
            )
    else:
        if logo_exists:
            p_logo = doc.add_paragraph()
            p_logo.alignment = _ALIGN_MAP.get(spec.header.logo_position, WD_ALIGN_PARAGRAPH.CENTER)
            p_logo.add_run().add_picture(
                spec.header.logo_path,
                width=Inches(spec.header.logo_width_inches),
                height=Inches(spec.header.logo_height_inches),
            )
        for line in header_lines:
            p = doc.add_paragraph()
            p.alignment = _ALIGN_MAP[spec.header.text_align]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1.5)
            _add_inline_runs(
                p,
                line,
                spec.typography.font_family,
                spec.typography.heading1_size_pt,
                base_bold=spec.header.bold_lines,
            )


def _render_mcq_options(doc: Document, options: list[str], spec: ReferenceLayoutSpec) -> None:
    """Render MCQ options horizontally (4-col), 2-column, or vertically per spec."""
    usable_width = spec.page.width_inches - spec.page.left_margin_inches - spec.page.right_margin_inches
    layout = spec.question_layout.mcq_option_layout

    if layout == "horizontal" and len(options) >= 2:
        table = doc.add_table(rows=1, cols=len(options))
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        table.autofit = False
        _set_table_borders(table, "none")
        col_w = (usable_width - 0.25) / len(options)
        for idx, opt in enumerate(options):
            cell = table.rows[0].cells[idx]
            cell.width = Inches(col_w)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3)
            _add_inline_runs(p, opt, spec.typography.font_family, spec.typography.body_size_pt)
    elif layout == "two_column" and len(options) >= 2:
        rows_needed = (len(options) + 1) // 2
        table = doc.add_table(rows=rows_needed, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        table.autofit = False
        _set_table_borders(table, "none")
        col_w = (usable_width - 0.25) / 2
        for idx, opt in enumerate(options):
            r_i, c_i = divmod(idx, 2)
            cell = table.rows[r_i].cells[c_i]
            cell.width = Inches(col_w)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(2)
            _add_inline_runs(p, opt, spec.typography.font_family, spec.typography.body_size_pt)
    else:
        for opt in options:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(spec.question_layout.subquestion_indent_inches)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(2)
            _add_inline_runs(p, opt, spec.typography.font_family, spec.typography.body_size_pt)


def _split_mcq_options(line: str) -> list[str] | None:
    """Detect pipe-separated or inline 'a. ... b. ... c. ... d. ...' options."""
    stripped = line.strip()
    if stripped.startswith("- "):
        stripped = stripped[2:].strip()
    if "|" in stripped and re.search(r"\ba[.)]\s+", stripped, re.IGNORECASE):
        parts = [p.strip() for p in stripped.split("|") if p.strip()]
        if len(parts) >= 2:
            return parts
    parts = re.split(r"\s+(?=[a-d][.)]\s+)", stripped, flags=re.IGNORECASE)
    if len(parts) >= 2 and re.match(r"^a[.)]\s+", parts[0], re.IGNORECASE):
        return [p.strip() for p in parts if p.strip()]
    return None


def render_markdown_with_layout_spec(
    md_content: str,
    spec: ReferenceLayoutSpec,
    output_docx_path: pathlib.Path,
) -> pathlib.Path:
    """Render Markdown question-paper content into a styled DOCX using ReferenceLayoutSpec."""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Inches(spec.page.width_inches)
    sec.page_height = Inches(spec.page.height_inches)
    sec.left_margin = Inches(spec.page.left_margin_inches)
    sec.right_margin = Inches(spec.page.right_margin_inches)
    sec.top_margin = Inches(spec.page.top_margin_inches)
    sec.bottom_margin = Inches(spec.page.bottom_margin_inches)
    sec.header_distance = Inches(spec.page.header_distance_inches)
    sec.footer_distance = Inches(spec.page.footer_distance_inches)

    usable_width = Inches(
        spec.page.width_inches - spec.page.left_margin_inches - spec.page.right_margin_inches
    )
    normal = doc.styles["Normal"]
    normal.font.name = spec.typography.font_family
    normal.font.size = Pt(spec.typography.body_size_pt)
    normal.font.color.rgb = RGBColor(0, 0, 0)

    _add_page_number_footer(doc, spec)

    lines = md_content.splitlines()
    i = 0
    in_instructions = False
    instr_counter = 0
    section_count = 0

    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()

        # Header block
        if stripped == "<!-- HEADER_BLOCK -->":
            i += 1
            header_lines: list[str] = []
            while i < len(lines) and lines[i].strip() != "<!-- END_HEADER_BLOCK -->":
                if lines[i].strip():
                    header_lines.append(lines[i].strip())
                i += 1
            _render_header_block(doc, header_lines, spec)
            spacer = doc.add_paragraph()
            spacer.paragraph_format.space_after = Pt(4)
            i += 1
            continue

        if not stripped or stripped == "---":
            i += 1
            continue

        # Markdown table
        if stripped.startswith("|") and stripped.endswith("|"):
            table_rows: list[list[str]] = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                row_str = lines[i].strip()
                cells = [c.strip() for c in row_str.strip("|").split("|")]
                if not all(re.fullmatch(r"[:\- ]+", c or "-") for c in cells):
                    table_rows.append(cells)
                i += 1
            if table_rows:
                ncols = max(len(r) for r in table_rows)
                tbl = doc.add_table(rows=len(table_rows), cols=ncols)
                tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                tbl.autofit = False
                _set_table_borders(tbl, spec.metadata_table.borders)
                for r_i, row_vals in enumerate(table_rows):
                    for c_i in range(ncols):
                        cell = tbl.rows[r_i].cells[c_i]
                        if c_i < len(spec.metadata_table.column_widths_inches):
                            cell.width = Inches(spec.metadata_table.column_widths_inches[c_i])
                        p = cell.paragraphs[0]
                        p.paragraph_format.space_before = Pt(1)
                        p.paragraph_format.space_after = Pt(1)
                        val = row_vals[c_i] if c_i < len(row_vals) else ""
                        if val:
                            _add_inline_runs(
                                p, val, spec.typography.font_family, spec.typography.body_size_pt
                            )
                sp = doc.add_paragraph()
                sp.paragraph_format.space_after = Pt(4)
            continue

        # Section heading (# ...)
        if stripped.startswith("# "):
            heading_text = stripped[2:].strip()
            if spec.sections.uppercase:
                heading_text = heading_text.upper()
            in_instructions = False
            section_count += 1
            p = doc.add_paragraph()
            if spec.sections.page_break_before and section_count > 1:
                p.paragraph_format.page_break_before = True
            p.alignment = _ALIGN_MAP[spec.sections.align]
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            _add_inline_runs(
                p,
                heading_text,
                spec.typography.font_family,
                spec.typography.heading1_size_pt,
                base_bold=True,
            )
            i += 1
            continue

        # Sub-heading (## ...): instructions heading or Q-group heading with optional right-aligned [marks]
        if stripped.startswith("## "):
            heading_text = stripped[3:].strip()
            in_instructions = "instruction" in heading_text.lower()
            if in_instructions:
                instr_counter = 0
            p = doc.add_paragraph()
            p.alignment = _ALIGN_MAP[spec.typography.heading2_align]
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(3)
            marks_m = re.search(r"(\[\d+\])\s*$", heading_text)
            if marks_m and spec.question_layout.marks_alignment == "right":
                left_part = heading_text[: marks_m.start()].rstrip()
                marks_part = marks_m.group(1)
                p.paragraph_format.tab_stops.add_tab_stop(usable_width, WD_TAB_ALIGNMENT.RIGHT)
                _add_inline_runs(
                    p,
                    left_part,
                    spec.typography.font_family,
                    spec.typography.heading2_size_pt,
                    base_bold=True,
                )
                r_tab = p.add_run("\t" + marks_part)
                _set_run_font(r_tab, spec.typography.font_family, spec.typography.heading2_size_pt, bold=True)
            else:
                _add_inline_runs(
                    p,
                    heading_text,
                    spec.typography.font_family,
                    spec.typography.heading2_size_pt,
                    base_bold=True,
                )
            i += 1
            continue

        # ### heading
        if stripped.startswith("### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(5)
            p.paragraph_format.space_after = Pt(3)
            _add_inline_runs(
                p,
                stripped[4:].strip(),
                spec.typography.font_family,
                spec.typography.heading2_size_pt,
                base_bold=True,
            )
            i += 1
            continue

        # MCQ inline / pipe options
        mcq_opts = _split_mcq_options(stripped)
        if mcq_opts:
            _render_mcq_options(doc, mcq_opts, spec)
            i += 1
            continue

        # Instructions items
        if in_instructions and re.match(r"^(?:\d+[.)]|[-*])\s+", stripped):
            item_text = re.sub(r"^(?:\d+[.)]|[-*])\s+", "", stripped)
            instr_counter += 1
            sep = ")" if spec.instructions.numbering_style.endswith(")") else "."
            prefix = f"{instr_counter}{sep} "
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(spec.instructions.left_indent_inches)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(2)
            _add_inline_runs(
                p,
                prefix + item_text,
                spec.typography.font_family,
                spec.typography.body_size_pt,
                base_bold=spec.instructions.bold,
                base_italic=spec.instructions.italic,
            )
            i += 1
            continue

        # Subquestions (a. ..., b. ...)
        if re.match(r"^[a-z][.)]\s+", stripped, re.IGNORECASE):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(spec.question_layout.subquestion_indent_inches)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(2)
            _add_inline_runs(p, stripped, spec.typography.font_family, spec.typography.body_size_pt)
            i += 1
            continue

        # Standard paragraph / numbered question with optional right-aligned [marks]
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(spec.typography.space_after_pt)
        marks_m = re.search(r"(\*\*\[(\d+)\]\*\*|\[\d+\])\s*$", stripped)
        if marks_m and spec.question_layout.marks_alignment == "right":
            left_part = stripped[: marks_m.start()].rstrip()
            marks_part = marks_m.group(1).replace("**", "")
            p.paragraph_format.tab_stops.add_tab_stop(usable_width, WD_TAB_ALIGNMENT.RIGHT)
            _add_inline_runs(p, left_part, spec.typography.font_family, spec.typography.body_size_pt)
            r_tab = p.add_run("\t" + marks_part)
            _set_run_font(r_tab, spec.typography.font_family, spec.typography.body_size_pt, bold=True)
        else:
            _add_inline_runs(p, stripped, spec.typography.font_family, spec.typography.body_size_pt)
        i += 1

    doc.save(str(output_docx_path))
    return output_docx_path
