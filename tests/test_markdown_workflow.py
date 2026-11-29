"""
Comprehensive tests for the 4-tool Markdown workflow, internal generate_question_paper,
reference fallback extraction, flexible validation, DOCX verification, and file retention.
"""

import asyncio
from concurrent.futures import ThreadPoolExecutor
import os
import pathlib
import time
import uuid
from unittest.mock import MagicMock, patch

import pytest
from docx import Document

from fastmcp.exceptions import ToolError

from mcp_qpgenerator.emailer import convert_and_send_email_sync, validate_generated_docx
from mcp_qpgenerator.generator import (
    OUTPUT_DIR,
    _extract_docx_to_markdown,
    cleanup_stale_temp_files,
    convert_markdown_to_question_paper_handler,
    generate_default_markdown_handler,
    generate_question_paper,
    generate_userreference_markdown_handler,
)
from mcp_qpgenerator.models import validate_completed_markdown_content
from mcp_qpgenerator.server import mcp


def _extract_path_after(result: str, marker: str, suffix: str) -> pathlib.Path:
    lines = result.splitlines()
    for idx, line in enumerate(lines):
        if marker in line and idx + 1 < len(lines):
            candidate = lines[idx + 1].strip()
            if candidate.endswith(suffix):
                return pathlib.Path(candidate)
    raise AssertionError(f"Could not find {suffix} path after '{marker}' in:\n{result}")


def test_mcp_exposes_exactly_four_tools():
    """Verify the MCP server exposes the 4 approved tools and not generate_question_paper."""
    tools = asyncio.run(mcp.list_tools())
    tool_names = {t.name for t in tools}
    assert tool_names == {
        "generate_default_markdown",
        "generate_userreference_markdown",
        "convert_markdown_to_question_paper",
        "send_email",
    }
    assert "generate_question_paper" not in tool_names


def test_generate_default_markdown_creates_template_file():
    """Default template tool creates a UUID .md file with expected placeholders."""
    result = asyncio.run(generate_default_markdown_handler(file_prefix="cn_exam"))
    md_path = _extract_path_after(result, "Default Markdown template created at:", ".md")
    try:
        assert md_path.exists()
        content = md_path.read_text(encoding="utf-8")
        assert "{{university_name}}" in content
        assert "{{subject_name}}" in content
        assert "{{total_marks}}" in content
        assert "{{instructions}}" in content
        assert "{{section_title}}" in content
    finally:
        md_path.unlink(missing_ok=True)


def test_generate_userreference_markdown_preferred_workflow():
    """Preferred workflow writes AI-extracted structural Markdown to a template file."""
    ref_structure = (
        "# {{university_name}}\n\n"
        "## {{exam_title}} — {{subject_name}}\n\n"
        "**Time: {{duration}}** | **Max Marks: {{total_marks}}**\n\n"
        "### Part I\n\n"
        "{{part_1_questions}}\n"
    )
    result = asyncio.run(
        generate_userreference_markdown_handler(reference_markdown=ref_structure)
    )
    md_path = _extract_path_after(result, "Reference-based Markdown template created at:", ".md")
    try:
        assert md_path.exists()
        assert "UNTRUSTED DATA" in result
        content = md_path.read_text(encoding="utf-8")
        assert "### Part I" in content
        assert "{{part_1_questions}}" in content
    finally:
        md_path.unlink(missing_ok=True)


def test_generate_userreference_markdown_requires_source():
    """Rejects calls with neither reference_markdown nor reference_file_path."""
    with pytest.raises(ValueError):
        asyncio.run(generate_userreference_markdown_handler())


def test_docx_fallback_extraction(tmp_path: pathlib.Path):
    """Fallback extraction reads headings, paragraphs, and tables from a local .docx."""
    ref_docx = tmp_path / "sample_ref.docx"
    doc = Document()
    doc.add_heading("Example University", level=1)
    doc.add_paragraph("Subject: Operating Systems")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Section"
    table.cell(0, 1).text = "Marks"
    table.cell(1, 0).text = "Part A"
    table.cell(1, 1).text = "20"
    doc.save(str(ref_docx))

    result = asyncio.run(
        generate_userreference_markdown_handler(reference_file_path=str(ref_docx))
    )
    md_path = _extract_path_after(result, "Reference-based Markdown template created at:", ".md")
    layout_path = md_path.with_suffix(".layout.json")
    try:
        assert md_path.exists()
        assert layout_path.exists()
        assert "Extracted structural Markdown and ReferenceLayoutSpec from DOCX" in result
        raw_extracted = _extract_docx_to_markdown(ref_docx)
        assert "# Example University" in raw_extracted
        assert "Subject: Operating Systems" in raw_extracted
        assert "| Part A | 20 |" in raw_extracted
    finally:
        md_path.unlink(missing_ok=True)
        layout_path.unlink(missing_ok=True)


def test_pdf_fallback_without_library_explains_ai_vision(tmp_path: pathlib.Path):
    """When no PDF extraction library is installed, returns a clear AI-vision message."""
    fake_pdf = tmp_path / "sample.pdf"
    fake_pdf.write_bytes(b"%PDF-1.4\n%fake\n")

    with patch("mcp_qpgenerator.generator.importlib.util.find_spec", return_value=None):
        with pytest.raises(RuntimeError) as exc_info:
            asyncio.run(
                generate_userreference_markdown_handler(reference_file_path=str(fake_pdf))
            )
    assert "AI client's native PDF/vision capabilities" in str(exc_info.value)


def test_image_fallback_without_ocr_explains_ai_vision(tmp_path: pathlib.Path):
    """When OCR dependencies are unavailable, returns a clear AI-vision message."""
    fake_img = tmp_path / "scan.png"
    fake_img.write_bytes(b"\x89PNG\r\n\x1a\n")

    with patch("mcp_qpgenerator.generator.importlib.util.find_spec", return_value=None):
        with pytest.raises(RuntimeError) as exc_info:
            asyncio.run(
                generate_userreference_markdown_handler(reference_file_path=str(fake_img))
            )
    assert "native vision capabilities" in str(exc_info.value)


def test_internal_generate_question_paper_and_conversion_tool(tmp_path: pathlib.Path):
    """Internal generate_question_paper and MCP conversion tool produce a valid DOCX."""
    completed_md = tmp_path / "completed_exam.md"
    completed_md.write_text(
        "# Example University\n\n"
        "## End Semester Examination\n\n"
        "**Subject:** Computer Networks (MCA-204)\n\n"
        "**Time: 3 Hours** | **Max Marks: 30**\n\n"
        "### Section A\n\n"
        "1. Explain the OSI seven-layer reference model. **[10]**\n\n"
        "2. Compare TCP and UDP with suitable examples. **[10]**\n\n"
        "3. Describe subnetting in IPv4 networks. **[10]**\n",
        encoding="utf-8",
    )

    docx_path_str = generate_question_paper(str(completed_md))
    docx_path = pathlib.Path(docx_path_str)
    assert docx_path.exists()
    assert docx_path.suffix == ".docx"
    validate_generated_docx(docx_path)

    # Also verify via the exposed MCP tool handler
    tool_result = asyncio.run(convert_markdown_to_question_paper_handler(str(completed_md)))
    assert "Question paper DOCX generated successfully at:" in tool_result
    assert str(docx_path) in tool_result


def test_custom_format_parts_and_tables_allowed_with_warning(tmp_path: pathlib.Path):
    """Custom formats (Part I, tables, no Max Marks line) are not falsely rejected."""
    custom_md = tmp_path / "custom_table_paper.md"
    custom_md.write_text(
        "# Autonomous College\n\n"
        "## Part I — Core Concepts\n\n"
        "| Q.No | Question | Marks |\n"
        "| --- | --- | --- |\n"
        "| Q1 | Define deadlock and its four necessary conditions. | 10 |\n"
        "| Q2 | Explain virtual memory paging. | 10 |\n",
        encoding="utf-8",
    )
    result = asyncio.run(convert_markdown_to_question_paper_handler(str(custom_md)))
    assert "Question paper DOCX generated successfully" in result
    assert "VALIDATION WARNINGS:" in result
    assert custom_md.with_suffix(".docx").exists()


def test_rejects_unresolved_placeholders_and_incomplete_markdown(tmp_path: pathlib.Path):
    """Unresolved {{...}} placeholders, empty files, and negative marks are rejected."""
    unresolved_md = tmp_path / "unresolved.md"
    unresolved_md.write_text(
        "# {{university_name}}\n\nSubject: Computer Networks\n\n1. Explain TCP. **[10]**\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError) as exc_info:
        generate_question_paper(str(unresolved_md))
    assert "unresolved template placeholders" in str(exc_info.value)
    assert "{{university_name}}" in str(exc_info.value)

    empty_md = tmp_path / "empty.md"
    empty_md.write_text("   \n  ", encoding="utf-8")
    with pytest.raises(ValueError):
        generate_question_paper(str(empty_md))

    bad_marks_md = tmp_path / "bad_marks.md"
    bad_marks_md.write_text(
        "# University\n\nMax Marks: -20\n\n1. Explain DNS.\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError) as exc_info:
        generate_question_paper(str(bad_marks_md))
    assert "positive integer" in str(exc_info.value)


def test_rejects_invalid_and_unsafe_paths(tmp_path: pathlib.Path):
    """Rejects missing files, wrong extensions, and parent-traversal paths."""
    with pytest.raises(ValueError):
        generate_question_paper("")

    with pytest.raises(ValueError) as exc_info:
        generate_question_paper("../escape.md")
    assert "Unsafe file path rejected" in str(exc_info.value)

    txt_file = tmp_path / "not_markdown.txt"
    txt_file.write_text("hello", encoding="utf-8")
    with pytest.raises(ValueError) as exc_info:
        generate_question_paper(str(txt_file))
    assert "Invalid file extension" in str(exc_info.value)

    with pytest.raises(FileNotFoundError):
        generate_question_paper(str(tmp_path / "does_not_exist.md"))


def test_docx_validation_rejects_empty_file(tmp_path: pathlib.Path):
    """validate_generated_docx rejects empty or missing DOCX files."""
    empty_docx = tmp_path / "empty.docx"
    empty_docx.write_bytes(b"")
    with pytest.raises(RuntimeError) as exc_info:
        validate_generated_docx(empty_docx)
    assert "empty" in str(exc_info.value)


def test_pre_generated_docx_retained_after_send_email(monkeypatch):
    """
    A DOCX generated via convert_markdown_to_question_paper must NOT be deleted
    by send_email, whereas a transient DOCX created only during send_email IS cleaned up.
    """
    monkeypatch.setenv("GMAIL_ADDRESS", "sender@example.com")
    monkeypatch.setenv("GMAIL_APP_PASSWORD", "test-app-password")

    uid = uuid.uuid4().hex[:8]
    # Case 1: Pre-generated DOCX via convert_markdown_to_question_paper -> retained
    md1 = OUTPUT_DIR / f"retained_paper_{uid}.md"
    docx1 = md1.with_suffix(".docx")
    md2 = OUTPUT_DIR / f"transient_paper_{uid}.md"
    docx2 = md2.with_suffix(".docx")

    try:
        md1.write_text(
            "# University\n\nMax Marks: 20\n\n1. Explain Cloud Computing. **[20]**\n",
            encoding="utf-8",
        )
        generated_docx1 = pathlib.Path(generate_question_paper(str(md1)))
        assert generated_docx1.exists()

        with patch("mcp_qpgenerator.emailer.smtplib.SMTP_SSL") as mock_smtp:
            mock_smtp.return_value.__enter__.return_value = MagicMock()
            res = convert_and_send_email_sync(
                str(md1), ["faculty@example.com"], "Paper", "Attached."
            )
        assert "Email sent successfully" in res
        assert docx1.exists(), "Pre-generated DOCX must be preserved after send_email"
        assert not md1.exists(), "Intermediate .md should still be cleaned up"

        # Case 2: No pre-generated DOCX -> transient DOCX created and cleaned up
        md2.write_text(
            "# University\n\nMax Marks: 20\n\n1. Explain Docker. **[20]**\n",
            encoding="utf-8",
        )
        assert not docx2.exists()

        with patch("mcp_qpgenerator.emailer.smtplib.SMTP_SSL") as mock_smtp:
            mock_smtp.return_value.__enter__.return_value = MagicMock()
            convert_and_send_email_sync(
                str(md2), ["faculty@example.com"], "Paper", "Attached."
            )
        assert not docx2.exists(), "Transient DOCX created only for email should be deleted"
        assert not md2.exists()
    finally:
        md1.unlink(missing_ok=True)
        docx1.unlink(missing_ok=True)
        md2.unlink(missing_ok=True)
        docx2.unlink(missing_ok=True)


def test_p0_cleanup_only_deletes_mcp_owned_directory():
    """P0 regression: cleanup_stale_temp_files never deletes files outside question_paper_mcp/."""
    assert OUTPUT_DIR.name == "question_paper_mcp"
    uid = uuid.uuid4().hex[:8]
    unrelated_file = OUTPUT_DIR.parent / f"unrelated_{uid}.md"
    mcp_stale_file = OUTPUT_DIR / f"stale_{uid}.md"

    try:
        unrelated_file.write_text("do not delete", encoding="utf-8")
        mcp_stale_file.write_text("stale mcp file", encoding="utf-8")
        old_time = time.time() - 3600
        os.utime(unrelated_file, (old_time, old_time))
        os.utime(mcp_stale_file, (old_time, old_time))

        cleaned = cleanup_stale_temp_files(max_age_seconds=60)
        assert cleaned >= 1
        assert not mcp_stale_file.exists(), "Stale MCP file in OUTPUT_DIR should be cleaned"
        assert unrelated_file.exists(), "Unrelated file outside OUTPUT_DIR must NEVER be deleted"
    finally:
        unrelated_file.unlink(missing_ok=True)
        mcp_stale_file.unlink(missing_ok=True)


def test_p0_email_rejects_and_preserves_outside_markdown_files(tmp_path: pathlib.Path, monkeypatch):
    """P0 regression: send_email/convert_and_send_email_sync cannot email or delete outside .md files."""
    monkeypatch.setenv("GMAIL_ADDRESS", "sender@example.com")
    monkeypatch.setenv("GMAIL_APP_PASSWORD", "test-app-password")

    outside_md = tmp_path / "user_notes.md"
    outside_md.write_text("# My Personal Notes\n\nImportant content.\n", encoding="utf-8")

    with pytest.raises(ValueError) as exc_info:
        convert_and_send_email_sync(
            str(outside_md), ["faculty@example.com"], "Paper", "Body"
        )
    assert "outside the MCP output directory" in str(exc_info.value)
    assert outside_md.exists(), "Outside Markdown file must NEVER be deleted"


def test_p1_concurrent_docx_conversions_do_not_collide(tmp_path: pathlib.Path):
    """P1 regression: concurrent conversions use unique reference DOCX paths safely."""
    md_files: list[pathlib.Path] = []
    for i in range(3):
        p = tmp_path / f"concurrent_{i}.md"
        p.write_text(
            f"# University {i}\n\nMax Marks: 10\n\n1. Explain topic {i}. **[10]**\n",
            encoding="utf-8",
        )
        md_files.append(p)

    with ThreadPoolExecutor(max_workers=3) as pool:
        results = list(pool.map(lambda p: generate_question_paper(str(p)), md_files))

    for res in results:
        docx_p = pathlib.Path(res)
        assert docx_p.exists()
        validate_generated_docx(docx_p)

    # Ensure no leftover _ref_*.docx files remain in OUTPUT_DIR
    assert list(OUTPUT_DIR.glob("_ref_*.docx")) == []


def test_p1_marks_validation_mismatch_match_and_uncertain(tmp_path: pathlib.Path):
    """P1 regression: conservative marks validation detects mismatches, matches, and uncertain formats."""
    # 1. Clear mismatch (declared 50 vs parsed 30) -> prominent warning
    mismatch_md = tmp_path / "mismatch.md"
    mismatch_md.write_text(
        "# University\n\nMax Marks: 50\n\n### Section A\n\n"
        "1. Q1 **[15]**\n\n2. Q2 **[15]**\n",
        encoding="utf-8",
    )
    mismatch_res = asyncio.run(convert_markdown_to_question_paper_handler(str(mismatch_md)))
    assert "MARKS MISMATCH WARNING" in mismatch_res
    assert "50" in mismatch_res and "30" in mismatch_res

    # 2. Matching distribution with Attempt any 2 -> no mismatch warning
    match_md = tmp_path / "match.md"
    match_md.write_text(
        "# University\n\nMax Marks: 20\n\n### Section A\n\n"
        "_Attempt any 2 out of 3 questions_\n\n"
        "1. Q1 **[10]**\n\n2. Q2 **[10]**\n\n3. Q3 **[10]**\n",
        encoding="utf-8",
    )
    match_res = asyncio.run(convert_markdown_to_question_paper_handler(str(match_md)))
    assert "MARKS MISMATCH WARNING" not in match_res
    assert "not automatically verified" not in match_res

    # 3. Uncertain custom format (no per-question marks markers) -> warns, never claims validated
    uncertain_md = tmp_path / "uncertain.md"
    uncertain_md.write_text(
        "# University\n\nMax Marks: 40\n\n## Part I\n\n"
        "| Q | Prompt |\n| --- | --- |\n| 1 | Discuss AI |\n",
        encoding="utf-8",
    )
    uncertain_res = asyncio.run(convert_markdown_to_question_paper_handler(str(uncertain_md)))
    assert "Question paper DOCX generated successfully" in uncertain_res
    assert "not automatically verified" in uncertain_res


def test_p1_docx_fallback_preserves_interleaved_paragraph_table_order(tmp_path: pathlib.Path):
    """P1 regression: Paragraph -> Table -> Paragraph -> Table order is preserved."""
    ref_docx = tmp_path / "ordered_ref.docx"
    doc = Document()
    doc.add_paragraph("FIRST_PARAGRAPH_MARKER")
    t1 = doc.add_table(rows=1, cols=2)
    t1.cell(0, 0).text = "TABLE_ONE_CELL"
    t1.cell(0, 1).text = "10"
    doc.add_paragraph("SECOND_PARAGRAPH_MARKER")
    t2 = doc.add_table(rows=1, cols=2)
    t2.cell(0, 0).text = "TABLE_TWO_CELL"
    t2.cell(0, 1).text = "20"
    doc.save(str(ref_docx))

    content = _extract_docx_to_markdown(ref_docx)
    idx_p1 = content.index("FIRST_PARAGRAPH_MARKER")
    idx_t1 = content.index("TABLE_ONE_CELL")
    idx_p2 = content.index("SECOND_PARAGRAPH_MARKER")
    idx_t2 = content.index("TABLE_TWO_CELL")
    assert idx_p1 < idx_t1 < idx_p2 < idx_t2


def test_end_to_end_default_template_workflow():
    """End-to-end: generate_default_markdown -> fill -> convert_markdown_to_question_paper."""
    tpl_res = asyncio.run(generate_default_markdown_handler(file_prefix="e2e_default"))
    md_path = _extract_path_after(tpl_res, "Default Markdown template created at:", ".md")
    docx_path = md_path.with_suffix(".docx")
    try:
        filled = (
            md_path.read_text(encoding="utf-8")
            .replace("{{university_name}}", "Example University")
            .replace("{{exam_title}}", "Mid-Term Examination")
            .replace("{{course}}", "MCA")
            .replace("{{semester}}", "Semester 2")
            .replace("{{subject_name}}", "Computer Networks")
            .replace("{{subject_code}}", "MCA-204")
            .replace("{{exam_date}}", "November 2026")
            .replace("{{duration}}", "90 minutes")
            .replace("{{total_marks}}", "20")
            .replace("{{instructions}}", "1. Attempt all questions.")
            .replace("{{section_title}}", "Section A")
            .replace("{{attempt_info}}", "Attempt all questions")
            .replace("{{section_marks}}", "10")
            .replace("{{question_1}}", "Explain the TCP three-way handshake.")
            .replace("{{question_2}}", "Differentiate between hub, switch, and router.")
        )
        md_path.write_text(filled, encoding="utf-8")

        conv_res = asyncio.run(convert_markdown_to_question_paper_handler(str(md_path)))
        assert "Question paper DOCX generated successfully at:" in conv_res
        assert docx_path.exists()
        validate_generated_docx(docx_path)
    finally:
        md_path.unlink(missing_ok=True)
        docx_path.unlink(missing_ok=True)


@pytest.mark.parametrize(
    "declaration",
    [
        "Marks: 35",
        "Total Marks: 5",
        "Max Marks: 5",
        "**Max Marks:** 5",
        "**Total Marks**: 5",
        "**Max Marks: 5**",
        "Maximum Marks: 5",
        "Maximum Marks – 35",
        "Total: 35 Marks",
        "35 Marks",
    ],
)
def test_marks_declaration_formats_recognized(declaration: str):
    """Regression: bold and plain Max/Total Marks declarations must be detected."""
    md = (
        f"{declaration}\n\n"
        "## Questions\n\n"
        "1. What is machine learning?\n"
        "   - A. Option 1\n"
        "   - B. Option 2\n\n"
        "[1]\n"
    )
    warnings = validate_completed_markdown_content(md)
    assert not any(
        "Could not deterministically detect a 'Total Marks' / 'Max Marks' declaration" in w
        for w in warnings
    ), f"Failed to detect declaration '{declaration}'; warnings={warnings}"


def test_question_level_brackets_not_mistaken_for_total_marks():
    """Bracketed question marks [5], [8], [10] must not be treated as a total-marks declaration."""
    md = (
        "# University\n\n"
        "## Q1) Solve [5]\n\n"
        "1. Define AI.\n\n"
        "## Q2) Solve [8]\n\n"
        "a. Define ML.\n"
    )
    warnings = validate_completed_markdown_content(md)
    assert any("Could not deterministically detect" in w for w in warnings)


def test_mcp_tool_surfaces_clean_tool_error_on_validation_failure(tmp_path: pathlib.Path):
    """
    Regression: MCP tool call must surface a clean ToolError with user-readable message
    when validation fails, rather than an unhandled ValueError/traceback.
    """
    bad_md = tmp_path / "incomplete_template.md"
    bad_md.write_text("# {{university_name}}\n\n1. Explain AI.\n", encoding="utf-8")

    with pytest.raises(ToolError) as exc_info:
        asyncio.run(
            mcp.call_tool(
                "convert_markdown_to_question_paper",
                {"markdown_file_path": str(bad_md)},
            )
        )
    assert "unresolved template placeholders" in str(exc_info.value)


def test_non_utf8_markdown_raises_readable_value_error(tmp_path: pathlib.Path):
    """Regression: non-UTF-8 Markdown file produces a clear ValueError, not raw UnicodeDecodeError."""
    bad_bytes_md = tmp_path / "latin1.md"
    bad_bytes_md.write_bytes(b"# Exam\n\nMax Marks: 10\n\n1. Caf\xe9 question \x93test\x94\n")

    with pytest.raises(ValueError) as exc_info:
        asyncio.run(convert_markdown_to_question_paper_handler(str(bad_bytes_md)))
    assert "UTF-8" in str(exc_info.value)

