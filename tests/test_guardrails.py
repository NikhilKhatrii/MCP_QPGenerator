"""
Automated pytest suite for Phase 1 conversational guardrails,
server-side validation, question-paper generation, and email confirmation.
"""

import asyncio
import pathlib
from unittest.mock import patch

import pytest

from mcp_qpgenerator.emailer import send_email_handler
from mcp_qpgenerator.generator import generate_question_paper_handler
from mcp_qpgenerator.server import mcp


def _valid_payload() -> dict:
    """Return a minimal valid question-paper generation payload."""
    return {
        "subject_name": "Cloud Computing",
        "syllabus": [
            "Virtualization",
            "Cloud Architecture",
            "AWS",
            "Cloud Security",
            "Docker and Kubernetes",
        ],
        "total_marks": 30,
        "duration": "90 minutes",
        "sections": [
            {
                "section_title": "Section A",
                "section_marks": 10,
                "attempt_info": "Attempt all questions",
                "questions": [
                    "Explain hypervisors and compare Type-1 vs Type-2 virtualization.",
                    "Describe cloud deployment models with suitable examples.",
                    "Discuss container orchestration using Docker and Kubernetes.",
                ],
            }
        ],
        "course": "MCA",
        "semester": "Semester 3",
        "difficulty": "Medium",
    }


def _extract_md_path(result: str) -> pathlib.Path:
    """Extract the generated markdown file path from the tool response."""
    for line in result.splitlines():
        candidate = line.strip()
        if candidate.endswith(".md"):
            return pathlib.Path(candidate)
    raise AssertionError(f"Could not find .md path in response:\n{result}")


def test_server_has_guardrail_instructions():
    """Verify FastMCP server exposes conversational guardrail instructions."""
    assert mcp.instructions is not None
    assert "Rule A" in mcp.instructions
    assert "Rule B" in mcp.instructions
    assert "Rule C" in mcp.instructions
    assert "Rule D" in mcp.instructions
    assert "Rule E" in mcp.instructions


def test_1_missing_syllabus_rejected():
    """Test 1: Attempt to generate a paper without providing a syllabus."""
    payload = _valid_payload()
    payload["syllabus"] = ""

    with pytest.raises(ValueError) as exc_info:
        asyncio.run(generate_question_paper_handler(**payload))

    msg = str(exc_info.value)
    assert "Question paper generation cannot proceed." in msg
    assert "Syllabus/topics" in msg


def test_2_missing_subject_name_rejected():
    """Test 2: Attempt generation without a subject name (or whitespace-only)."""
    payload = _valid_payload()
    payload["subject_name"] = "   "

    with pytest.raises(ValueError) as exc_info:
        asyncio.run(generate_question_paper_handler(**payload))

    msg = str(exc_info.value)
    assert "Question paper generation cannot proceed." in msg
    assert "Subject name" in msg


def test_3_missing_total_marks_rejected():
    """Test 3: Attempt generation without total marks."""
    payload = _valid_payload()
    payload["total_marks"] = None

    with pytest.raises(ValueError) as exc_info:
        asyncio.run(generate_question_paper_handler(**payload))

    msg = str(exc_info.value)
    assert "Question paper generation cannot proceed." in msg
    assert "Total marks" in msg


@pytest.mark.parametrize("bad_marks", [0, -10])
def test_4_invalid_marks_rejected(bad_marks: int):
    """Test 4: Attempt generation with zero or negative marks."""
    payload = _valid_payload()
    payload["total_marks"] = bad_marks

    with pytest.raises(ValueError) as exc_info:
        asyncio.run(generate_question_paper_handler(**payload))

    msg = str(exc_info.value)
    assert "Question paper generation cannot proceed." in msg
    assert "positive integer" in msg


def test_5_missing_duration_rejected():
    """Test 5: Attempt generation without examination duration."""
    payload = _valid_payload()
    payload["duration"] = ""

    with pytest.raises(ValueError) as exc_info:
        asyncio.run(generate_question_paper_handler(**payload))

    msg = str(exc_info.value)
    assert "Question paper generation cannot proceed." in msg
    assert "Examination duration" in msg


def test_6_empty_sections_rejected():
    """Test 6: Attempt generation without any questions or sections."""
    payload = _valid_payload()
    payload["sections"] = []

    with pytest.raises(ValueError) as exc_info:
        asyncio.run(generate_question_paper_handler(**payload))

    msg = str(exc_info.value)
    assert "Question paper generation cannot proceed." in msg
    assert "Question structure / sections" in msg


def test_7_valid_request_succeeds():
    """Test 7: Provide all required information with a valid structure."""
    payload = _valid_payload()
    result = asyncio.run(generate_question_paper_handler(**payload))

    assert "Question paper generated successfully" in result
    assert "NEXT STEPS FOR AGENT" in result

    md_path = _extract_md_path(result)
    try:
        assert md_path.exists()
        content = md_path.read_text(encoding="utf-8")
        assert "Cloud Computing" in content
        assert "Max Marks: 30" in content
        assert "Time: 90 minutes" in content
        assert "Section A" in content
    finally:
        md_path.unlink(missing_ok=True)


def test_8_invalid_marks_distribution_rejected():
    """Test 8: Sections whose marks do not match total_marks must be rejected."""
    payload = _valid_payload()
    payload["total_marks"] = 30
    payload["sections"] = [
        {
            "section_title": "Section A",
            "section_marks": 10,
            "attempt_info": "Attempt all questions",
            "questions": [
                "Question 1",
                "Question 2",
                "Question 3",
                "Question 4",
                "Question 5",
            ],
        }
    ]

    with pytest.raises(ValueError) as exc_info:
        asyncio.run(generate_question_paper_handler(**payload))

    msg = str(exc_info.value)
    assert "Marks distribution mismatch" in msg
    assert "50" in msg
    assert "30" in msg


def test_8b_attempt_any_n_marks_distribution_supported():
    """Verify 'Attempt any N' correctly computes effective section marks."""
    payload = _valid_payload()
    payload["total_marks"] = 20
    payload["sections"] = [
        {
            "section_title": "Section A",
            "section_marks": 10,
            "attempt_info": "Attempt any 2 out of 3 questions",
            "questions": ["Q1", "Q2", "Q3"],
        }
    ]

    result = asyncio.run(generate_question_paper_handler(**payload))
    md_path = _extract_md_path(result)
    try:
        assert md_path.exists()
    finally:
        md_path.unlink(missing_ok=True)


def test_9_email_confirmation_safeguard_blocks_unconfirmed():
    """Test 9: Attempting to send an email without explicit confirmation must fail."""
    with patch("mcp_qpgenerator.emailer.convert_and_send_email_sync") as mock_send:
        with pytest.raises(ValueError) as exc_info:
            asyncio.run(
                send_email_handler(
                    markdown_file_path="/tmp/fake_paper.md",
                    recipients=["faculty@example.com"],
                    user_confirmed=False,
                )
            )

        assert "User confirmation has not been explicitly granted" in str(exc_info.value)
        mock_send.assert_not_called()


def test_10_email_with_confirmation_passes_safeguard():
    """Test 10: Valid email arguments with explicit confirmation pass validation (mocked)."""
    with patch(
        "mcp_qpgenerator.emailer.convert_and_send_email_sync",
        return_value="Email sent successfully to: faculty@example.com",
    ) as mock_send:
        result = asyncio.run(
            send_email_handler(
                markdown_file_path="/tmp/fake_paper.md",
                recipients=[" faculty@example.com "],
                subject="Cloud Computing Question Paper",
                body="Please find attached.",
                user_confirmed=True,
            )
        )

        assert "Email sent successfully" in result
        mock_send.assert_called_once_with(
            "/tmp/fake_paper.md",
            ["faculty@example.com"],
            "Cloud Computing Question Paper",
            "Please find attached.",
        )

