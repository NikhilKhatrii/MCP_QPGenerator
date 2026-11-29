"""
Tests for extensible ReferenceLayoutSpec extraction, high-fidelity DOCX rendering,
diverse reference layouts (no logo, 4-col bordered table, 2-col/vertical MCQs,
section page breaks), unsupported-feature reporting, and logo path safety.
"""

import asyncio
import pathlib

import pytest
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches

from mcp_qpgenerator.emailer import validate_generated_docx
from mcp_qpgenerator.generator import (
    OUTPUT_DIR,
    convert_markdown_to_question_paper_handler,
    generate_question_paper,
    generate_userreference_markdown_handler,
)
from mcp_qpgenerator.layout_spec import (
    HeaderSpec,
    MetadataTableSpec,
    PageSpec,
    QuestionLayoutSpec,
    ReferenceLayoutSpec,
    SectionSpec,
    render_markdown_with_layout_spec,
)


def _extract_path_after(result: str, marker: str, suffix: str) -> pathlib.Path:
    lines = result.splitlines()
    for idx, line in enumerate(lines):
        if marker in line and idx + 1 < len(lines):
            candidate = lines[idx + 1].strip()
            if candidate.endswith(suffix):
                return pathlib.Path(candidate)
    raise AssertionError(f"Could not find {suffix} path after '{marker}' in:\n{result}")


def test_layout_spec_renders_diverse_layouts_without_logo(tmp_path: pathlib.Path):
    """Simple A4 paper without a logo, 2-column MCQs, and no section page breaks."""
    spec = ReferenceLayoutSpec(
        page=PageSpec(width_inches=8.27, height_inches=11.69, left_margin_inches=0.8, right_margin_inches=0.8),
        header=HeaderSpec(logo_position="none"),
        metadata_table=MetadataTableSpec(enabled=True, num_columns=2, column_widths_inches=[3.3, 3.3], borders="single"),
        question_layout=QuestionLayoutSpec(marks_alignment="right", mcq_option_layout="two_column"),
        sections=SectionSpec(uppercase=True, align="center", page_break_before=False),
    )
    md = (
        "<!-- HEADER_BLOCK -->\n"
        "**Example Institute of Technology**\n"
        "**Mid-Term Examination**\n"
        "<!-- END_HEADER_BLOCK -->\n\n"
        "| | |\n| --- | --- |\n"
        "| **Subject:** Algorithms | **Max Marks:** 10 |\n\n"
        "## Instructions:\n\n"
        "1. Attempt all questions.\n\n"
        "# Section A\n\n"
        "## Q1) Multiple Choice [5]\n\n"
        "1. Which sort is O(n log n) worst-case?\n"
        "   - a. Quick Sort | b. Merge Sort | c. Bubble Sort | d. Insertion Sort\n\n"
        "# Section B\n\n"
        "## Q2) Short Answer [5]\n\n"
        "a. Define Big-O notation.\n"
    )
    out_docx = tmp_path / "two_col_mcq.docx"
    render_markdown_with_layout_spec(md, spec, out_docx)
    validate_generated_docx(out_docx)

    doc = Document(str(out_docx))
    assert round(doc.sections[0].page_width.inches, 2) == 8.27
    # Header table (no logo) shouldn't exist; metadata table (1x2) + 2x2 MCQ table
    assert any(len(t.rows) == 2 and len(t.columns) == 2 for t in doc.tables)
    assert not any(p.paragraph_format.page_break_before for p in doc.paragraphs)


def test_layout_spec_vertical_mcqs_and_section_page_breaks(tmp_path: pathlib.Path):
    """Vertical stacked MCQs and explicit page_break_before on Section B (not Section A)."""
    spec = ReferenceLayoutSpec(
        question_layout=QuestionLayoutSpec(marks_alignment="right", mcq_option_layout="vertical"),
        sections=SectionSpec(uppercase=False, align="left", page_break_before=True),
    )
    md = (
        "# Section A\n\n"
        "1. What is HTTP? **[5]**\n"
        "   - a. Protocol | b. Language | c. OS | d. Compiler\n\n"
        "# Section B\n\n"
        "2. Explain DNS. **[5]**\n"
    )
    out_docx = tmp_path / "vertical_breaks.docx"
    render_markdown_with_layout_spec(md, spec, out_docx)
    validate_generated_docx(out_docx)

    doc = Document(str(out_docx))
    sec_paras = [p for p in doc.paragraphs if p.text in ("Section A", "Section B")]
    assert len(sec_paras) == 2
    assert not sec_paras[0].paragraph_format.page_break_before
    assert sec_paras[1].paragraph_format.page_break_before is True


def test_layout_spec_four_column_metadata_and_horizontal_mcqs(tmp_path: pathlib.Path):
    """Large 4-column bordered metadata table + horizontal 4-column MCQ option table."""
    spec = ReferenceLayoutSpec(
        metadata_table=MetadataTableSpec(
            enabled=True,
            num_columns=4,
            column_widths_inches=[1.6, 1.6, 1.6, 1.6],
            borders="single",
        ),
        question_layout=QuestionLayoutSpec(marks_alignment="right", mcq_option_layout="horizontal"),
    )
    md = (
        "| | | | |\n| --- | --- | --- | --- |\n"
        "| **Code:** CS101 | **Sem:** II | **Marks:** 20 | **Time:** 1 Hr |\n\n"
        "# Section A\n\n"
        "1. Pick one:\n"
        "   - a. One | b. Two | c. Three | d. Four\n"
    )
    out_docx = tmp_path / "four_col.docx"
    render_markdown_with_layout_spec(md, spec, out_docx)
    validate_generated_docx(out_docx)

    doc = Document(str(out_docx))
    assert len(doc.tables) == 2
    assert len(doc.tables[0].columns) == 4
    assert len(doc.tables[1].columns) == 4


def test_docx_extraction_reports_unsupported_textboxes(tmp_path: pathlib.Path):
    """DOCX containing floating text boxes reports unsupported_features clearly."""
    ref_docx = tmp_path / "textbox_ref.docx"
    doc = Document()
    p = doc.add_paragraph("Header")
    txbx = parse_xml(
        f'<w:r {nsdecls("w")}><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml">'
        "<v:textbox><w:txbxContent><w:p><w:r><w:t>Floating</w:t></w:r></w:p></w:txbxContent>"
        "</v:textbox></v:shape></w:pict></w:r>"
    )
    p._p.append(txbx)
    doc.add_paragraph("Max Marks: 10")
    doc.save(str(ref_docx))

    res = asyncio.run(
        generate_userreference_markdown_handler(
            reference_file_path=str(ref_docx),
            file_prefix="txbx_test",
        )
    )
    md_path = _extract_path_after(res, "Reference-based Markdown template created at:", ".md")
    layout_path = md_path.with_suffix(".layout.json")
    try:
        assert "Unsupported warnings:" in res
        assert "Floating text boxes" in res
        assert layout_path.exists()
    finally:
        md_path.unlink(missing_ok=True)
        layout_path.unlink(missing_ok=True)


def test_layout_spec_rejects_logo_outside_output_dir(tmp_path: pathlib.Path):
    """Security: user-supplied layout_spec cannot reference a logo outside OUTPUT_DIR."""
    outside_logo = tmp_path / "secret.png"
    outside_logo.write_bytes(b"\x89PNG\r\n\x1a\n")

    bad_spec = ReferenceLayoutSpec(
        header=HeaderSpec(logo_path=str(outside_logo), logo_position="left")
    )
    with pytest.raises(ValueError) as exc_info:
        asyncio.run(
            generate_userreference_markdown_handler(
                reference_markdown="# Section A\n1. Q1\n",
                layout_spec=bad_spec.model_dump(),
            )
        )
    assert "outside the MCP output directory" in str(exc_info.value)


def test_end_to_end_reference_docx_sidecar_fidelity(tmp_path: pathlib.Path):
    """End-to-end: reference .docx -> layout.json sidecar -> filled .md -> high-fidelity .docx."""
    ref_docx = tmp_path / "college_ref.docx"
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    h1 = doc.add_heading("SECTION: A", level=1)
    h1.alignment = 1
    tbl = doc.add_table(rows=2, cols=3)
    tbl.rows[0].cells[0].width = Inches(3.0)
    tbl.rows[0].cells[1].width = Inches(1.5)
    tbl.rows[0].cells[2].width = Inches(1.5)
    tbl.rows[0].cells[0].text = "Program: B.Sc."
    doc.save(str(ref_docx))

    res = asyncio.run(
        generate_userreference_markdown_handler(
            reference_file_path=str(ref_docx),
            file_prefix="e2e_ref",
        )
    )
    md_path = _extract_path_after(res, "Reference-based Markdown template created at:", ".md")
    layout_path = md_path.with_suffix(".layout.json")
    docx_path = md_path.with_suffix(".docx")
    try:
        assert layout_path.exists()
        filled = (
            "<!-- HEADER_BLOCK -->\n**Example College**\n<!-- END_HEADER_BLOCK -->\n\n"
            "| | | |\n| --- | --- | --- |\n"
            "| **Program:** B.Sc. | **Semester:** IV | **Max Marks:** 20 |\n\n"
            "# SECTION: A\n\n"
            "## Q1) Answer all [20]\n\n"
            "1. Explain TCP congestion control. **[10]**\n\n"
            "2. Explain DNS resolution. **[10]**\n"
        )
        md_path.write_text(filled, encoding="utf-8")
        conv_res = asyncio.run(convert_markdown_to_question_paper_handler(str(md_path)))
        assert "Question paper DOCX generated successfully at:" in conv_res
        assert docx_path.exists()
        out_doc = Document(str(docx_path))
        assert round(out_doc.sections[0].page_width.inches, 2) == 8.5
        assert len(out_doc.tables[0].columns) == 3
    finally:
        md_path.unlink(missing_ok=True)
        layout_path.unlink(missing_ok=True)
        docx_path.unlink(missing_ok=True)


def test_natural_markdown_renders_full_reference_layout_in_docx(tmp_path: pathlib.Path):
    """
    Verify natural AI-written Markdown (no HEADER_BLOCK comment, key-value metadata lines,
    bold Instructions heading, ## SECTION: A, **Q1) ... [5]**, multi-line a-d MCQs)
    still renders a real metadata table, centered 3-col header with logo, separate
    bold-italic 1) instructions, centered uppercase sections, right-aligned tab-stop marks,
    and horizontal 4-col MCQ tables.
    """
    logo_file = tmp_path / "logo.png"
    # Minimal 1x1 valid PNG
    logo_file.write_bytes(
        b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
        b"\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc\xf8\xcf\xc0"
        b"\x00\x00\x03\x01\x01\x00\xc9\xfe\x92\xef\x00\x00\x00\x00IEND\xaeB`\x82"
    )
    spec = ReferenceLayoutSpec(
        header=HeaderSpec(
            logo_path=str(logo_file),
            logo_width_inches=0.69,
            logo_height_inches=0.91,
            logo_position="left",
            text_align="center",
            bold_lines=True,
        ),
        metadata_table=MetadataTableSpec(
            enabled=True,
            num_columns=3,
            column_widths_inches=[3.0, 1.4, 1.6],
            borders="none",
            bold_labels=True,
        ),
        question_layout=QuestionLayoutSpec(marks_alignment="right", mcq_option_layout="horizontal"),
        sections=SectionSpec(uppercase=True, align="center", page_break_before=False),
    )
    spec.instructions.numbering_style = "1)"
    spec.instructions.bold = True
    spec.instructions.italic = True

    natural_md = (
        "# Progressive Education Society's\n"
        "## Modern College (Autonomous)\n"
        "**End Semester Examination: Nov 2026**\n\n"
        "- **Program:** B.Sc. Computer Science\n"
        "- **Semester:** IV\n"
        "- **SET:** A\n"
        "- **Marks:** 35\n"
        "- **Time:** 2 Hr\n"
        "- **Course:** Operating Systems I\n\n"
        "**Instructions to the candidate:**\n\n"
        "1. All sections are compulsory.\n"
        "2. Figures to the right indicate full marks.\n\n"
        "## section: a\n\n"
        "**Q1) Solve the following Multiple-Choice Question [5]**\n\n"
        "1. Which component manages hardware?\n"
        "a. Shell\n"
        "b. Kernel\n"
        "c. Linker\n"
        "d. Loader\n\n"
        "## section: b\n\n"
        "Q2) Attempt ANY FOUR: [8]\n\n"
        "a. Define PCB.\n"
    )

    out_docx = tmp_path / "natural_rendered.docx"
    render_markdown_with_layout_spec(natural_md, spec, out_docx)
    validate_generated_docx(out_docx)

    doc = Document(str(out_docx))

    # 1. Header: 3-column symmetric table with logo in col 0 and centered text in col 1
    hdr_tbl = doc.tables[0]
    assert len(hdr_tbl.columns) == 3
    assert hdr_tbl.rows[0].cells[0].width == hdr_tbl.rows[0].cells[2].width
    assert hdr_tbl.rows[0].cells[1].paragraphs[0].alignment == 1  # CENTER
    assert len(hdr_tbl._tbl.xpath(".//w:drawing")) == 1

    # 2. Metadata: real 3-column table with bold labels (not flattened paragraphs)
    meta_tbl = doc.tables[1]
    assert len(meta_tbl.columns) == 3
    assert any(r.bold for r in meta_tbl.rows[0].cells[0].paragraphs[0].runs)

    # 3. Instructions: separate paragraphs with 1) and 2) numbering and bold+italic
    instr_paras = [p for p in doc.paragraphs if p.text.startswith(("1) ", "2) "))]
    assert len(instr_paras) == 2
    assert all(r.bold and r.italic for p in instr_paras for r in p.runs if r.text.strip())

    # 4. Sections: uppercase and centered
    sec_paras = [p for p in doc.paragraphs if p.text in ("SECTION: A", "SECTION: B")]
    assert len(sec_paras) == 2
    assert all(p.alignment == 1 for p in sec_paras)

    # 5. Marks: real right-aligned tab stop on Q1) and Q2)
    q1_para = next(p for p in doc.paragraphs if "Q1)" in p.text)
    assert "\t[5]" in q1_para.text
    assert len(q1_para.paragraph_format.tab_stops) >= 1

    # 6. MCQ horizontal table (4 columns) from multi-line a-d options
    mcq_tbl = doc.tables[2]
    assert len(mcq_tbl.columns) == 4
    assert mcq_tbl.rows[0].cells[1].text.strip() == "b. Kernel"


def test_logo_extracted_from_docx_persisted_and_rendered(tmp_path: pathlib.Path):
    """Logo embedded in a reference .docx is extracted to OUTPUT_DIR, saved in .layout.json, and rendered."""
    logo_bytes = (
        b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
        b"\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc\xf8\xcf\xc0"
        b"\x00\x00\x03\x01\x01\x00\xc9\xfe\x92\xef\x00\x00\x00\x00IEND\xaeB`\x82"
    )
    logo_src = tmp_path / "college_logo.png"
    logo_src.write_bytes(logo_bytes)

    ref_docx = tmp_path / "with_logo_ref.docx"
    ref_doc = Document()
    p_hdr = ref_doc.add_paragraph("Example University")
    p_hdr.alignment = 1
    p_hdr.add_run().add_picture(str(logo_src), width=Inches(0.75), height=Inches(0.85))
    tbl = ref_doc.add_table(rows=2, cols=3)
    tbl.rows[0].cells[0].text = "Program: MCA"
    tbl.rows[0].cells[1].text = "Semester: IV"
    tbl.rows[1].cells[0].text = "Code: MCA401"
    tbl.rows[1].cells[2].text = "Marks: 35"
    ref_doc.save(str(ref_docx))

    res = asyncio.run(
        generate_userreference_markdown_handler(
            reference_file_path=str(ref_docx),
            file_prefix="logo_extract_test",
        )
    )
    md_path = _extract_path_after(res, "Reference-based Markdown template created at:", ".md")
    layout_path = md_path.with_suffix(".layout.json")
    docx_path = md_path.with_suffix(".docx")
    spec = ReferenceLayoutSpec.model_validate_json(layout_path.read_text(encoding="utf-8"))
    extracted_logo = pathlib.Path(spec.header.logo_path)
    try:
        assert extracted_logo.exists()
        assert extracted_logo.resolve().is_relative_to(OUTPUT_DIR.resolve())

        filled = (
            "# Example University\n\n"
            "- **Program:** B.Sc.\n"
            "- **Semester:** IV\n"
            "- **Code:** CS101\n"
            "- **Marks:** 35\n\n"
            "## Instructions:\n\n"
            "1. Attempt all.\n\n"
            "# SECTION: A\n\n"
            "## Q1) Short answer [35]\n\n"
            "a. Define OS.\n"
        )
        md_path.write_text(filled, encoding="utf-8")
        conv_res = asyncio.run(convert_markdown_to_question_paper_handler(str(md_path)))
        assert "Question paper DOCX generated successfully at:" in conv_res
        assert "Could not deterministically detect" not in conv_res

        out_doc = Document(str(docx_path))
        # Header table has logo drawing
        assert len(out_doc.tables[0]._tbl.xpath(".//w:drawing")) == 1
        # Metadata table preserves exact 2x3 row_template cell placement
        meta_tbl = out_doc.tables[1]
        assert len(meta_tbl.rows) == 2
        assert len(meta_tbl.columns) == 3
        assert "Program:" in meta_tbl.rows[0].cells[0].text
        assert "Semester:" in meta_tbl.rows[0].cells[1].text
        assert meta_tbl.rows[0].cells[2].text.strip() == ""
        assert "Code:" in meta_tbl.rows[1].cells[0].text
        assert meta_tbl.rows[1].cells[1].text.strip() == ""
        assert "Marks:" in meta_tbl.rows[1].cells[2].text
    finally:
        md_path.unlink(missing_ok=True)
        layout_path.unlink(missing_ok=True)
        docx_path.unlink(missing_ok=True)
        extracted_logo.unlink(missing_ok=True)


def test_convert_rejects_logo_outside_output_dir(tmp_path: pathlib.Path):
    """Security: convert_markdown_to_question_paper rejects logo_path outside OUTPUT_DIR."""
    outside_logo = tmp_path / "outside.png"
    outside_logo.write_bytes(b"\x89PNG\r\n\x1a\n")
    md_file = tmp_path / "paper.md"
    md_file.write_text("# University\n\nMarks: 10\n\n1. Explain AI. **[10]**\n", encoding="utf-8")

    bad_spec = ReferenceLayoutSpec(
        header=HeaderSpec(logo_path=str(outside_logo), logo_position="left")
    )
    with pytest.raises(ValueError) as exc_info:
        generate_question_paper(str(md_file), layout_spec=bad_spec.model_dump())
    assert "outside the MCP output directory" in str(exc_info.value)


