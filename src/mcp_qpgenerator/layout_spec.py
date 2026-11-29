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
    row_count: int = Field(default=0, ge=0)
    column_widths_inches: list[float] = Field(default_factory=list)
    cell_alignments: list[Literal["left", "center", "right"]] = Field(default_factory=list)
    row_template: list[list[str]] = Field(default_factory=list)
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
    source_identity: dict[str, str] = Field(
        default_factory=dict,
        description="Reference-only identifying values (institution/course/code) used solely for leak detection.",
    )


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

    # Logo extraction (check document body rels first, then section header rels)
    header_spec = HeaderSpec()
    rel_sources = [doc.part.rels.values(), sec0.header.part.rels.values()]
    for rels in rel_sources:
        if header_spec.logo_path:
            break
        for rel in rels:
            if "image" in rel.reltype:
                blob = rel.target_part.blob
                if not blob:
                    continue
                ext = pathlib.Path(rel.target_ref).suffix.lower() or ".png"
                if ext not in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"):
                    ext = ".png"
                logo_file = asset_dir / f"{asset_prefix}_logo{ext}"
                logo_file.write_bytes(blob)
                header_spec.logo_path = str(logo_file)
                header_spec.logo_position = "left"
                break

    # Extract extent from first paragraph or header paragraph containing drawing if available
    if header_spec.logo_path:
        candidate_paras = list(doc.paragraphs[:5]) + list(sec0.header.paragraphs[:3])
        for p in candidate_paras:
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
            alignments = [
                _align_from_docx(cell.paragraphs[0].alignment) if cell.paragraphs else "left"
                for cell in t0.rows[0].cells
            ]
            row_tpl: list[list[str]] = []
            for row in t0.rows:
                tpl_row: list[str] = []
                for cell in row.cells:
                    cell_txt = cell.text.strip().replace("\n", " ")
                    if ":" in cell_txt:
                        tpl_row.append(cell_txt.split(":", 1)[0].strip())
                    else:
                        tpl_row.append("")
                row_tpl.append(tpl_row)

            meta_spec = MetadataTableSpec(
                enabled=True,
                num_columns=ncols,
                row_count=len(t0.rows),
                column_widths_inches=widths,
                cell_alignments=alignments,
                row_template=row_tpl,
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

    # Capture source_identity solely for server-side leak detection (never emitted into .md template)
    source_identity: dict[str, str] = {}
    for p in doc.paragraphs[:5]:
        t = p.text.strip()
        if t and len(t) >= 6 and "instruction" not in t.lower() and not t.lower().startswith("section"):
            source_identity.setdefault("institution", t)
            break
    if doc.tables:
        for row in doc.tables[0].rows:
            for cell in row.cells:
                ct = cell.text.strip().replace("\n", " ")
                if ":" in ct:
                    k, v = ct.split(":", 1)
                    k_clean = k.strip().lower().replace(" ", "_")
                    v_clean = v.strip()
                    if len(v_clean) >= 5 and k_clean not in source_identity:
                        source_identity[k_clean] = v_clean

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
        source_identity=source_identity,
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


def _try_add_picture(para: Paragraph, spec: ReferenceLayoutSpec) -> bool:
    """Safely embed logo image; return False and record warning if missing/invalid."""
    if not spec.header.logo_path:
        return False
    logo_p = pathlib.Path(spec.header.logo_path)
    if not logo_p.is_file():
        spec.unsupported_features.append(f"Header logo file not found: {spec.header.logo_path}")
        return False
    try:
        para.add_run().add_picture(
            str(logo_p),
            width=Inches(spec.header.logo_width_inches),
            height=Inches(spec.header.logo_height_inches),
        )
        return True
    except Exception as exc:
        spec.unsupported_features.append(f"Header logo could not be embedded ({type(exc).__name__}): {exc}")
        return False


def _render_header_block(doc: Document, header_lines: list[str], spec: ReferenceLayoutSpec) -> None:
    logo_exists = bool(spec.header.logo_path and pathlib.Path(spec.header.logo_path).is_file())
    usable_width = spec.page.width_inches - spec.page.left_margin_inches - spec.page.right_margin_inches

    if logo_exists and spec.header.logo_position in ("left", "right"):
        # Use a symmetric 3-column borderless table [side, center, side] so that
        # the center column remains mathematically centered on the page.
        table = doc.add_table(rows=1, cols=3)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        _set_table_borders(table, "none")
        side_w = min(spec.header.logo_width_inches + 0.15, usable_width * 0.22)
        center_w = max(usable_width - 2 * side_w, usable_width * 0.5)
        c_left, c_center, c_right = table.rows[0].cells
        c_left.width = Inches(side_w)
        c_center.width = Inches(center_w)
        c_right.width = Inches(side_w)

        logo_cell = c_left if spec.header.logo_position == "left" else c_right
        p_logo = logo_cell.paragraphs[0]
        p_logo.alignment = (
            WD_ALIGN_PARAGRAPH.LEFT if spec.header.logo_position == "left" else WD_ALIGN_PARAGRAPH.RIGHT
        )
        p_logo.paragraph_format.space_before = Pt(0)
        p_logo.paragraph_format.space_after = Pt(0)
        _try_add_picture(p_logo, spec)

        for idx, line in enumerate(header_lines):
            clean_line = re.sub(r"^#{1,3}\s+", "", line.strip())
            p = c_center.paragraphs[0] if idx == 0 else c_center.add_paragraph()
            p.alignment = _ALIGN_MAP[spec.header.text_align]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.line_spacing = spec.typography.line_spacing
            _add_inline_runs(
                p,
                clean_line,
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
            clean_line = re.sub(r"^#{1,3}\s+", "", line.strip())
            p = doc.add_paragraph()
            p.alignment = _ALIGN_MAP[spec.header.text_align]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.line_spacing = spec.typography.line_spacing
            _add_inline_runs(
                p,
                clean_line,
                spec.typography.font_family,
                spec.typography.heading1_size_pt,
                base_bold=spec.header.bold_lines,
            )


def _set_cell_margins(cell, left_in: float = 0.02, right_in: float = 0.04) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:left w:w="{int(left_in * 1440)}" w:type="dxa"/>'
        f'<w:right w:w="{int(right_in * 1440)}" w:type="dxa"/>'
        "</w:tcMar>"
    )
    tc_pr.append(tc_mar)


def _render_mcq_options(doc: Document, options: list[str], spec: ReferenceLayoutSpec) -> None:
    """Render MCQ options horizontally (4-col), 2-column, or vertically per spec."""
    usable_width = spec.page.width_inches - spec.page.left_margin_inches - spec.page.right_margin_inches
    layout = spec.question_layout.mcq_option_layout

    if layout == "horizontal" and len(options) >= 2:
        table = doc.add_table(rows=1, cols=len(options))
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        table.autofit = False
        _set_table_borders(table, "none")
        col_w = usable_width / len(options)
        for idx, opt in enumerate(options):
            cell = table.rows[0].cells[idx]
            cell.width = Inches(col_w)
            _set_cell_margins(cell, left_in=0.02, right_in=0.04)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = spec.typography.line_spacing
            _add_inline_runs(p, opt, spec.typography.font_family, spec.typography.body_size_pt)
    elif layout == "two_column" and len(options) >= 2:
        rows_needed = (len(options) + 1) // 2
        table = doc.add_table(rows=rows_needed, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        table.autofit = False
        _set_table_borders(table, "none")
        col_w = usable_width / 2
        for idx, opt in enumerate(options):
            r_i, c_i = divmod(idx, 2)
            cell = table.rows[r_i].cells[c_i]
            cell.width = Inches(col_w)
            _set_cell_margins(cell, left_in=0.02, right_in=0.04)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = spec.typography.line_spacing
            _add_inline_runs(p, opt, spec.typography.font_family, spec.typography.body_size_pt)
    else:
        for opt in options:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(spec.question_layout.subquestion_indent_inches)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = spec.typography.line_spacing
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


def _strip_heading_or_bold(text: str) -> str:
    cleaned = re.sub(r"^#{1,4}\s+", "", text.strip())
    if cleaned.startswith("**") and cleaned.endswith("**") and cleaned.count("**") == 2:
        cleaned = cleaned[2:-2].strip()
    return cleaned


def _is_section_heading(stripped: str, *, allow_generic_h1: bool = True) -> str | None:
    """Return section title if line is a section/part heading (# ..., ## SECTION: ..., **SECTION: A**)."""
    plain = _strip_heading_or_bold(stripped)
    if re.match(r"^(?:SECTION|PART)\s*[:\-]?\s*[A-Z0-9]+\b", plain, re.IGNORECASE):
        return plain
    if allow_generic_h1 and stripped.startswith("# "):
        return stripped[2:].strip()
    return None


def _is_instructions_heading(stripped: str) -> str | None:
    """Return heading text if line is an Instructions heading."""
    plain = _strip_heading_or_bold(stripped)
    if re.match(r"^(?:general\s+)?instructions(?:\s+to\s+the\s+candidate)?\s*:?$", plain, re.IGNORECASE):
        return plain
    return None


_METADATA_KEY_RE = re.compile(
    r"^(?:[-*]\s+)?(?:\*\*)?([A-Za-z][A-Za-z0-9 ()/.-]{1,35}?)(?:\*\*)?\s*:\s*(?:\*\*)?\s*(.+)$"
)


def _parse_metadata_kv(stripped: str) -> tuple[str, str] | None:
    """Parse a 'Key: Value' or '- **Key:** Value' metadata line into (key, value)."""
    m = _METADATA_KEY_RE.match(stripped)
    if not m:
        return None
    key = m.group(1).strip()
    val = m.group(2).strip()
    if key.lower().startswith(("q1", "q2", "q3", "q4", "q5", "section", "part", "instruction")):
        return None
    return key, val


def _extract_trailing_marks(text: str) -> tuple[str, str] | None:
    """Extract trailing [5], **[5]**, or [5]** from a heading or question line."""
    m = re.search(r"(\*{0,2}\[\d+\]\*{0,2})\s*$", text)
    if not m:
        return None
    left = text[: m.start()].rstrip()
    marks = m.group(1).replace("*", "").strip()
    # Balance unclosed ** if the entire line was wrapped like **Q1) ... [5]**
    if left.startswith("**") and left.count("**") % 2 == 1:
        left = left + "**"
    return left, marks


def _render_docx_table(
    doc: Document,
    table_rows: list[list[str]],
    spec: ReferenceLayoutSpec,
) -> None:
    if not table_rows:
        return
    ncols = max(len(r) for r in table_rows)
    usable_width = spec.page.width_inches - spec.page.left_margin_inches - spec.page.right_margin_inches
    tbl = doc.add_table(rows=len(table_rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_table_borders(tbl, spec.metadata_table.borders)

    # Compute column widths (use spec.metadata_table.column_widths_inches if matching, else even)
    if len(spec.metadata_table.column_widths_inches) == ncols:
        widths = list(spec.metadata_table.column_widths_inches)
    else:
        widths = [usable_width / ncols] * ncols
    total_w = sum(widths)
    if total_w > usable_width:
        scale = usable_width / total_w
        widths = [w * scale for w in widths]

    for r_i, row_vals in enumerate(table_rows):
        for c_i in range(ncols):
            cell = tbl.rows[r_i].cells[c_i]
            cell.width = Inches(widths[c_i])
            p = cell.paragraphs[0]
            if c_i < len(spec.metadata_table.cell_alignments):
                p.alignment = _ALIGN_MAP[spec.metadata_table.cell_alignments[c_i]]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.line_spacing = spec.typography.line_spacing
            val = row_vals[c_i] if c_i < len(row_vals) else ""
            if val:
                if spec.metadata_table.bold_labels and "**" not in val and ":" in val:
                    label, rest = val.split(":", 1)
                    val = f"**{label}:**{rest}"
                _add_inline_runs(
                    p, val, spec.typography.font_family, spec.typography.body_size_pt
                )
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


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
    normal.paragraph_format.line_spacing = spec.typography.line_spacing

    _add_page_number_footer(doc, spec)

    lines = md_content.splitlines()
    i = 0
    in_instructions = False
    instr_counter = 0
    section_count = 0
    header_rendered = False
    metadata_rendered = False
    last_was_numbered_question = False

    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()

        # Explicit header block
        if stripped == "<!-- HEADER_BLOCK -->":
            i += 1
            header_lines: list[str] = []
            while i < len(lines) and lines[i].strip() != "<!-- END_HEADER_BLOCK -->":
                if lines[i].strip():
                    header_lines.append(lines[i].strip())
                i += 1
            _render_header_block(doc, header_lines, spec)
            header_rendered = True
            spacer = doc.add_paragraph()
            spacer.paragraph_format.space_after = Pt(4)
            i += 1
            continue

        if not stripped or stripped == "---":
            i += 1
            continue

        # Implicit header block at top of document (before metadata/instructions/sections)
        if (
            not header_rendered
            and not metadata_rendered
            and section_count == 0
            and not stripped.startswith("|")
            and not _is_section_heading(stripped, allow_generic_h1=False)
            and not _is_instructions_heading(stripped)
            and not _parse_metadata_kv(stripped)
            and (spec.header.logo_path or spec.header.text_align == "center")
        ):
            auto_header: list[str] = []
            while i < len(lines):
                s = lines[i].strip()
                if not s:
                    i += 1
                    if auto_header:
                        break
                    continue
                if (
                    s.startswith("|")
                    or _is_section_heading(s, allow_generic_h1=False)
                    or _is_instructions_heading(s)
                    or _parse_metadata_kv(s)
                ):
                    break
                auto_header.append(s)
                i += 1
                if len(auto_header) >= 6:
                    break
            if auto_header:
                _render_header_block(doc, auto_header, spec)
                header_rendered = True
                sp = doc.add_paragraph()
                sp.paragraph_format.space_after = Pt(4)
                continue

        # Markdown pipe table
        if stripped.startswith("|") and stripped.endswith("|"):
            table_rows: list[list[str]] = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                row_str = lines[i].strip()
                cells = [c.strip() for c in row_str.strip("|").split("|")]
                if not all(re.fullmatch(r"[:\- ]+", c or "-") for c in cells):
                    table_rows.append(cells)
                i += 1
            _render_docx_table(doc, table_rows, spec)
            metadata_rendered = True
            continue

        # Key-Value metadata block before instructions/sections -> build real DOCX table
        if (
            spec.metadata_table.enabled
            and not metadata_rendered
            and section_count == 0
            and not in_instructions
            and _parse_metadata_kv(stripped)
        ):
            kv_pairs: list[tuple[str, str]] = []
            j = i
            while j < len(lines):
                s = lines[j].strip()
                if not s:
                    j += 1
                    continue
                parsed = _parse_metadata_kv(s)
                if not parsed:
                    break
                kv_pairs.append(parsed)
                j += 1
            if len(kv_pairs) >= 2:
                ncols = max(1, spec.metadata_table.num_columns)
                if spec.metadata_table.row_template:
                    # Place each parsed Key: Value into its exact (row, col) slot from the reference
                    kv_rows = [["" for _ in range(ncols)] for _ in spec.metadata_table.row_template]
                    remaining: list[tuple[str, str]] = []
                    for key, val in kv_pairs:
                        placed = False
                        norm_k = re.sub(r"[^a-z0-9]", "", key.lower())
                        for r_idx, tpl_row in enumerate(spec.metadata_table.row_template):
                            for c_idx in range(min(ncols, len(tpl_row))):
                                tpl_k = re.sub(r"[^a-z0-9]", "", tpl_row[c_idx].lower())
                                if tpl_k and (tpl_k == norm_k or tpl_k in norm_k or norm_k in tpl_k) and not kv_rows[r_idx][c_idx]:
                                    kv_rows[r_idx][c_idx] = f"**{key}:** {val}"
                                    placed = True
                                    break
                            if placed:
                                break
                        if not placed:
                            remaining.append((key, val))
                    for key, val in remaining:
                        kv_rows.append([f"**{key}:** {val}"] + [""] * (ncols - 1))
                    # Drop completely empty trailing rows
                    kv_rows = [r for r in kv_rows if any(c for c in r)]
                else:
                    kv_items = [f"**{k}:** {v}" for k, v in kv_pairs]
                    kv_rows = []
                    for idx in range(0, len(kv_items), ncols):
                        chunk = kv_items[idx : idx + ncols]
                        while len(chunk) < ncols:
                            chunk.append("")
                        kv_rows.append(chunk)
                _render_docx_table(doc, kv_rows, spec)
                metadata_rendered = True
                i = j
                continue

        # Section heading (# ... or ## SECTION: A or **SECTION: A**)
        sec_title = _is_section_heading(stripped)
        if sec_title is not None:
            heading_text = sec_title.upper() if spec.sections.uppercase else sec_title
            in_instructions = False
            section_count += 1
            p = doc.add_paragraph()
            if spec.sections.page_break_before and section_count > 1:
                p.paragraph_format.page_break_before = True
            p.alignment = _ALIGN_MAP[spec.sections.align]
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = spec.typography.line_spacing
            _add_inline_runs(
                p,
                heading_text,
                spec.typography.font_family,
                spec.typography.heading1_size_pt,
                base_bold=True,
            )
            i += 1
            continue

        # Instructions heading (## Instructions... or **Instructions...** or plain)
        instr_heading = _is_instructions_heading(stripped)
        if instr_heading is not None:
            in_instructions = True
            instr_counter = 0
            p = doc.add_paragraph()
            p.alignment = _ALIGN_MAP[spec.typography.heading2_align]
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = spec.typography.line_spacing
            _add_inline_runs(
                p,
                instr_heading,
                spec.typography.font_family,
                spec.typography.heading2_size_pt,
                base_bold=spec.instructions.heading_bold,
            )
            i += 1
            continue

        # Sub-heading (## ... / ### ...) with optional right-aligned [marks]
        if stripped.startswith("## ") or stripped.startswith("### "):
            last_was_numbered_question = False
            heading_text = re.sub(r"^#{2,3}\s+", "", stripped)
            in_instructions = False
            p = doc.add_paragraph()
            p.alignment = _ALIGN_MAP[spec.typography.heading2_align]
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = spec.typography.line_spacing
            marks_split = _extract_trailing_marks(heading_text)
            if marks_split and spec.question_layout.marks_alignment == "right":
                left_part, marks_part = marks_split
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

        # MCQ inline / pipe options
        mcq_opts = _split_mcq_options(stripped)
        if mcq_opts:
            _render_mcq_options(doc, mcq_opts, spec)
            i += 1
            continue

        # Instructions items (numbered or bulleted, splitting flattened inline items if needed)
        if in_instructions and re.match(r"^(?:\d+[.)]|[-*])\s+", stripped):
            sub_items = re.split(r"\s+(?=\d+[.)]\s+)", stripped)
            for raw_item in sub_items:
                item_text = re.sub(r"^(?:\d+[.)]|[-*])\s+", "", raw_item.strip())
                if not item_text:
                    continue
                instr_counter += 1
                sep = ")" if spec.instructions.numbering_style.endswith(")") else "."
                prefix = f"{instr_counter}{sep} "
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Inches(spec.instructions.left_indent_inches)
                p.paragraph_format.space_before = Pt(1.5)
                p.paragraph_format.space_after = Pt(2.5)
                p.paragraph_format.line_spacing = spec.typography.line_spacing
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

        # Consecutive MCQ options across multiple lines (only right after a numbered question 1./2.)
        if last_was_numbered_question and re.match(r"^(?:[-*]\s+)?a[.)]\s+", stripped, re.IGNORECASE):
            grouped_opts: list[str] = []
            j = i
            expected_letters = ["a", "b", "c", "d"]
            while j < len(lines) and len(grouped_opts) < 4:
                cand = lines[j].strip()
                if cand.startswith("- "):
                    cand = cand[2:].strip()
                letter = expected_letters[len(grouped_opts)]
                if re.match(rf"^{letter}[.)]\s+", cand, re.IGNORECASE):
                    grouped_opts.append(cand)
                    j += 1
                else:
                    break
            next_cand = lines[j].strip() if j < len(lines) else ""
            has_e = bool(re.match(r"^(?:[-*]\s+)?e[.)]\s+", next_cand, re.IGNORECASE))
            if (
                len(grouped_opts) == 4
                and not has_e
                and max(len(o) for o in grouped_opts) <= 45
                and spec.question_layout.mcq_option_layout in ("horizontal", "two_column")
            ):
                _render_mcq_options(doc, grouped_opts, spec)
                last_was_numbered_question = False
                i = j
                continue

        # Subquestions (a. ..., b. ...)
        if re.match(r"^[a-z][.)]\s+", stripped, re.IGNORECASE):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(spec.question_layout.subquestion_indent_inches)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = spec.typography.line_spacing
            _add_inline_runs(p, stripped, spec.typography.font_family, spec.typography.body_size_pt)
            last_was_numbered_question = False
            i += 1
            continue

        # Standard paragraph / numbered question with optional right-aligned [marks]
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(spec.typography.space_after_pt)
        p.paragraph_format.line_spacing = spec.typography.line_spacing
        marks_split = _extract_trailing_marks(stripped)
        if marks_split and spec.question_layout.marks_alignment == "right":
            left_part, marks_part = marks_split
            p.paragraph_format.tab_stops.add_tab_stop(usable_width, WD_TAB_ALIGNMENT.RIGHT)
            _add_inline_runs(p, left_part, spec.typography.font_family, spec.typography.body_size_pt)
            r_tab = p.add_run("\t" + marks_part)
            _set_run_font(r_tab, spec.typography.font_family, spec.typography.body_size_pt, bold=True)
        else:
            _add_inline_runs(p, stripped, spec.typography.font_family, spec.typography.body_size_pt)
        last_was_numbered_question = bool(re.match(r"^\d+[.)]\s+", stripped))
        i += 1

    doc.save(str(output_docx_path))
    return output_docx_path
