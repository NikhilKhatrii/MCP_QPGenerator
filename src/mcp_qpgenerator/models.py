"""
Pydantic models and validation schemas for MCP Question Paper Generator.
Enforces strict guardrails for question-paper inputs and email dispatching.
"""

import pathlib
import re
from typing import Any

from pydantic import BaseModel, Field, ValidationError, field_validator, model_validator


def _normalize_syllabus(value: Any) -> list[str]:
    """Normalize a syllabus string or list of strings into non-empty topic items."""
    if value is None:
        return []
    if isinstance(value, str):
        parts = re.split(r"[\n,;]+", value)
        return [part.strip() for part in parts if part and part.strip()]
    if isinstance(value, list):
        items: list[str] = []
        for item in value:
            if isinstance(item, str) and item.strip():
                items.append(item.strip())
        return items
    raise ValueError("Syllabus must be a string or a list of topic strings.")


class SectionInput(BaseModel):
    """Validated structure for a single question paper section."""

    section_title: str = Field(..., description="Section heading, e.g. 'Section A'.")
    section_marks: int = Field(..., gt=0, description="Marks per question in this section.")
    attempt_info: str = Field(
        default="",
        description="Optional attempt instruction, e.g. 'Attempt any 5 out of 8 questions'.",
    )
    questions: list[str] = Field(
        ...,
        min_length=1,
        description="List of non-empty question strings in this section.",
    )

    @field_validator("section_title")
    @classmethod
    def _validate_title(cls, v: str) -> str:
        if not v or not v.strip():
            raise ValueError("Section title cannot be empty or whitespace.")
        return v.strip()

    @field_validator("attempt_info")
    @classmethod
    def _clean_attempt_info(cls, v: str) -> str:
        return v.strip() if v else ""

    @field_validator("questions")
    @classmethod
    def _validate_questions(cls, v: list[str]) -> list[str]:
        cleaned = [q.strip() for q in v if isinstance(q, str) and q.strip()]
        if not cleaned or len(cleaned) != len(v):
            raise ValueError("Every question in a section must be a non-empty string.")
        return cleaned

    def effective_marks(self) -> int:
        """
        Calculate total marks contributed by this section.
        Respects 'any N' attempt instructions when present.
        """
        match = re.search(r"\bany\s+(\d+)\b", self.attempt_info, re.IGNORECASE)
        if match:
            attempt_count = int(match.group(1))
            if attempt_count <= 0 or attempt_count > len(self.questions):
                raise ValueError(
                    f"Section '{self.section_title}' specifies 'any {attempt_count}' "
                    f"questions, but has {len(self.questions)} question(s)."
                )
            return self.section_marks * attempt_count
        return self.section_marks * len(self.questions)


class QuestionPaperArgs(BaseModel):
    """Validated schema for generate_question_paper inputs."""

    subject_name: str = Field(..., description="Full subject name.")
    syllabus: list[str] = Field(..., min_length=1, description="Syllabus topics.")
    total_marks: int = Field(..., gt=0, description="Total marks for the paper.")
    duration: str = Field(..., description="Examination duration, e.g. '90 minutes' or '3 Hours'.")
    sections: list[SectionInput] = Field(..., min_length=1, description="Question paper sections.")

    # Additional optional metadata with sensible minor defaults
    university_name: str = Field(default="University Examination")
    exam_title: str = Field(default="Question Paper")
    subject_code: str = Field(default="")
    course: str = Field(default="")
    semester: str = Field(default="")
    exam_date: str = Field(default="")
    difficulty: str = Field(default="")
    instructions: list[str] = Field(default_factory=list)
    show_roll_no: bool = Field(default=True)

    @field_validator("subject_name", "duration")
    @classmethod
    def _require_non_empty_text(cls, v: str, info) -> str:
        if not isinstance(v, str) or not v.strip():
            raise ValueError(f"{info.field_name} cannot be empty or whitespace.")
        return v.strip()

    @field_validator("syllabus", mode="before")
    @classmethod
    def _parse_syllabus(cls, v: Any) -> list[str]:
        topics = _normalize_syllabus(v)
        if not topics:
            raise ValueError("Syllabus/topics must be provided and non-empty.")
        return topics

    @field_validator("university_name", mode="before")
    @classmethod
    def _default_university(cls, v: Any) -> str:
        if isinstance(v, str) and v.strip():
            return v.strip()
        return "University Examination"

    @field_validator("exam_title", mode="before")
    @classmethod
    def _default_exam_title(cls, v: Any) -> str:
        if isinstance(v, str) and v.strip():
            return v.strip()
        return "Question Paper"

    @field_validator("subject_code", "course", "semester", "exam_date", "difficulty", mode="before")
    @classmethod
    def _clean_optional_text(cls, v: Any) -> str:
        return v.strip() if isinstance(v, str) else ""

    @field_validator("instructions", mode="before")
    @classmethod
    def _clean_instructions(cls, v: Any) -> list[str]:
        if not v:
            return []
        return [item.strip() for item in v if isinstance(item, str) and item.strip()]

    @model_validator(mode="after")
    def _validate_marks_distribution(self) -> "QuestionPaperArgs":
        computed_total = sum(sec.effective_marks() for sec in self.sections)
        if computed_total != self.total_marks:
            raise ValueError(
                f"Marks distribution mismatch: section marks total {computed_total}, "
                f"which does not match total_marks ({self.total_marks})."
            )
        return self


def validate_question_paper_args(
    *,
    subject_name: str | None,
    syllabus: str | list[str] | None,
    total_marks: int | None,
    duration: str | None,
    sections: list[dict] | None,
    university_name: str = "University Examination",
    exam_title: str = "Question Paper",
    subject_code: str = "",
    course: str = "",
    semester: str = "",
    exam_date: str = "",
    difficulty: str = "",
    instructions: list[str] | None = None,
    show_roll_no: bool = True,
) -> QuestionPaperArgs:
    """
    Validate all question-paper inputs and raise a clear, actionable ValueError
    listing missing information and/or invalid values.
    """
    missing: list[str] = []
    invalid: list[str] = []

    if not isinstance(subject_name, str) or not subject_name.strip():
        missing.append("Subject name")

    try:
        parsed_syllabus = _normalize_syllabus(syllabus)
        if not parsed_syllabus:
            missing.append("Syllabus/topics")
    except ValueError as exc:
        invalid.append(str(exc))

    if total_marks is None:
        missing.append("Total marks")
    elif not isinstance(total_marks, int) or isinstance(total_marks, bool) or total_marks <= 0:
        invalid.append(f"Total marks must be a positive integer (got {total_marks!r}).")

    if not isinstance(duration, str) or not duration.strip():
        missing.append("Examination duration")

    if not sections:
        missing.append("Question structure / sections")

    if missing or invalid:
        lines = ["Question paper generation cannot proceed."]
        if missing:
            lines.append("")
            lines.append("Missing information:")
            lines.extend(f"- {item}" for item in missing)
        if invalid:
            lines.append("")
            lines.append("Invalid values:")
            lines.extend(f"- {item}" for item in invalid)
        lines.append("")
        lines.append("Please provide or correct these details before generating the question paper.")
        raise ValueError("\n".join(lines))

    try:
        return QuestionPaperArgs(
            subject_name=subject_name,  # type: ignore[arg-type]
            syllabus=syllabus,          # type: ignore[arg-type]
            total_marks=total_marks,    # type: ignore[arg-type]
            duration=duration,          # type: ignore[arg-type]
            sections=sections,          # type: ignore[arg-type]
            university_name=university_name,
            exam_title=exam_title,
            subject_code=subject_code,
            course=course,
            semester=semester,
            exam_date=exam_date,
            difficulty=difficulty,
            instructions=instructions or [],
            show_roll_no=show_roll_no,
        )
    except ValidationError as exc:
        error_lines = [
            "Question paper generation cannot proceed.",
            "",
            "Invalid values:",
        ]
        for err in exc.errors():
            loc = ".".join(str(part) for part in err.get("loc", ()))
            msg = err.get("msg", "Invalid value")
            prefix = f"{loc}: " if loc else ""
            error_lines.append(f"- {prefix}{msg}")
        error_lines.append("")
        error_lines.append("Please correct these details before generating the question paper.")
        raise ValueError("\n".join(error_lines)) from exc


class SendEmailArgs(BaseModel):
    """Explicit Pydantic schema model for send_email tool parameters."""

    markdown_file_path: str = Field(
        ...,
        description="Absolute path to the temporary .md file produced by generate_question_paper.",
    )
    recipients: list[str] = Field(
        ...,
        min_length=1,
        description="Explicit list of recipient email addresses. CRITICAL: The AI agent MUST NOT guess or auto-fill email addresses without asking the user directly in chat.",
    )
    subject: str = Field(
        default="Question Paper",
        description="Email subject line. MUST be explicitly confirmed by the user or default to 'Question Paper'.",
    )
    body: str = Field(
        default="Please find the attached question paper.",
        description="Plain-text body of the email.",
    )
    user_confirmed: bool = Field(
        default=False,
        description="Mandatory security confirmation flag. MUST only be set to True after the user has explicitly reviewed the preview and granted permission to dispatch the email. Never set to True autonomously.",
    )


class GenerateDefaultMarkdownArgs(BaseModel):
    """Validated inputs for generate_default_markdown."""

    file_prefix: str = Field(
        default="question_paper",
        description="Optional short prefix for the generated template filename.",
    )

    @field_validator("file_prefix", mode="before")
    @classmethod
    def _clean_prefix(cls, v: Any) -> str:
        if not isinstance(v, str) or not v.strip():
            return "question_paper"
        cleaned = re.sub(r"[^\w\-]", "_", v.strip())
        return cleaned or "question_paper"


class GenerateUserReferenceMarkdownArgs(BaseModel):
    """Validated inputs for generate_userreference_markdown."""

    reference_markdown: str = Field(
        default="",
        description="Structural Markdown extracted by the AI client from the reference document.",
    )
    reference_file_path: str = Field(
        default="",
        description="Fallback local file path (.docx, .pdf, image) if AI client cannot inspect directly.",
    )
    file_prefix: str = Field(
        default="reference_template",
        description="Optional short prefix for the generated template filename.",
    )

    @field_validator("reference_markdown", "reference_file_path", mode="before")
    @classmethod
    def _clean_text(cls, v: Any) -> str:
        return v.strip() if isinstance(v, str) else ""

    @field_validator("file_prefix", mode="before")
    @classmethod
    def _clean_prefix(cls, v: Any) -> str:
        if not isinstance(v, str) or not v.strip():
            return "reference_template"
        cleaned = re.sub(r"[^\w\-]", "_", v.strip())
        return cleaned or "reference_template"

    @model_validator(mode="after")
    def _require_source(self) -> "GenerateUserReferenceMarkdownArgs":
        if not self.reference_markdown and not self.reference_file_path:
            raise ValueError(
                "Either 'reference_markdown' (preferred: AI-extracted structure) or "
                "'reference_file_path' (fallback local file path) must be provided."
            )
        return self


def validate_safe_file_path(
    file_path: str,
    *,
    expected_suffixes: tuple[str, ...] = (".md",),
    must_exist: bool = True,
    allowed_dir: pathlib.Path | None = None,
) -> pathlib.Path:
    """
    Validate that a file path is non-empty, contains no null bytes or parent-traversal
    segments, has an allowed suffix, optionally resides inside allowed_dir, and
    (optionally) exists as a regular file.
    """
    if not isinstance(file_path, str) or not file_path.strip():
        raise ValueError("File path cannot be empty.")
    if "\x00" in file_path:
        raise ValueError("Invalid file path: contains null byte.")

    raw = pathlib.Path(file_path.strip())
    if ".." in raw.parts:
        raise ValueError(f"Unsafe file path rejected (parent traversal '..' not allowed): {file_path}")

    resolved = raw.resolve()
    if allowed_dir is not None:
        allowed_resolved = allowed_dir.resolve()
        if not resolved.is_relative_to(allowed_resolved):
            raise ValueError(
                f"Access denied: path '{file_path}' is outside the MCP output directory '{allowed_resolved}'."
            )

    if expected_suffixes and resolved.suffix.lower() not in expected_suffixes:
        allowed = ", ".join(expected_suffixes)
        raise ValueError(f"Invalid file extension '{resolved.suffix}'. Expected one of: {allowed}")

    if must_exist:
        if not resolved.exists():
            raise FileNotFoundError(f"File not found: {file_path}")
        if not resolved.is_file():
            raise ValueError(f"Path is not a regular file: {file_path}")

    return resolved


def _extract_reliable_question_marks(content: str) -> tuple[int | None, str]:
    """
    Conservatively extract visible question marks from Markdown when unambiguous.
    Returns (computed_total, status_note). Returns (None, reason) if uncertain.
    """
    lines = content.splitlines()
    # Split into section blocks on ### or ## headings that look like sections/parts/units
    section_blocks: list[tuple[str, list[str]]] = []
    current_title = ""
    current_lines: list[str] = []

    for line in lines:
        heading_match = re.match(r"^(#{2,4})\s+(.+)$", line.strip())
        if heading_match and re.search(r"\b(section|part|unit)\b", heading_match.group(2), re.IGNORECASE):
            if current_title or current_lines:
                section_blocks.append((current_title, current_lines))
            current_title = heading_match.group(2).strip()
            current_lines = []
        else:
            current_lines.append(line)
    if current_title or current_lines:
        section_blocks.append((current_title, current_lines))

    total = 0
    found_any_marks = False

    for sec_title, sec_lines in section_blocks:
        sec_text = "\n".join(sec_lines)
        q_marks: list[int] = []
        for sline in sec_lines:
            stripped = sline.strip()
            # Match question lines ending with **[10]**, [10], or (10 marks)
            is_question_line = bool(re.match(r"^(?:\d+|Q\d+)[.)]\s+", stripped, re.IGNORECASE))
            if not is_question_line:
                continue
            m = re.search(r"(?:\*\*\[(\d+)\]\*\*|\[(\d+)\]|\((\d+)\s*marks?\))\s*$", stripped, re.IGNORECASE)
            if m:
                val = int(next(g for g in m.groups() if g is not None))
                q_marks.append(val)

        if not q_marks:
            continue

        found_any_marks = True
        attempt_match = re.search(r"(?<![a-zA-Z0-9])attempt\s+any\s+(\d+)\b", sec_text, re.IGNORECASE)
        if attempt_match:
            attempt_n = int(attempt_match.group(1))
            if attempt_n <= 0 or attempt_n > len(q_marks):
                return None, (
                    f"Section '{sec_title or 'Untitled'}' specifies 'attempt any {attempt_n}' "
                    f"but {len(q_marks)} marked question(s) were parsed; skipping automatic marks sum."
                )
            if len(set(q_marks)) != 1:
                return None, (
                    f"Section '{sec_title or 'Untitled'}' has 'attempt any {attempt_n}' with varying "
                    "question marks; cannot deterministically compute section total."
                )
            total += attempt_n * q_marks[0]
        else:
            total += sum(q_marks)

    if not found_any_marks:
        return None, "Could not reliably parse per-question marks; marks distribution was not automatically verified."

    return total, f"Parsed visible question/section marks total: {total}."


def _extract_declared_total_marks(content: str) -> int | None:
    """
    Extract declared total marks from common exam header/metadata formats:
    'Marks: 35', 'Total Marks: 35', 'Max Marks: 35', 'Maximum Marks – 35',
    'Total: 35 Marks', or standalone '35 Marks'.
    Avoids false positives from bracketed question marks like [5], [8], [10].
    """
    patterns = (
        r"(?:Max(?:imum)?\s*Marks|Total\s*Marks|(?<![A-Za-z])Marks)\*{0,2}\s*[:\-–—]\s*\*{0,2}\s*(-?\d+)\b",
        r"\bTotal\*{0,2}\s*[:\-–—]\s*\*{0,2}\s*(-?\d+)\s*Marks\b",
    )
    for pat in patterns:
        m = re.search(pat, content, re.IGNORECASE)
        if m:
            return int(m.group(1))

    # Standalone "<N> Marks" on a non-question line (not bracketed [N])
    for line in content.splitlines():
        stripped = line.strip()
        if re.match(r"^(?:\d+[.)]|Q\d+)", stripped, re.IGNORECASE):
            continue
        m = re.match(r"^\*{0,2}(-?\d+)\s*Marks\*{0,2}$", stripped, re.IGNORECASE)
        if m:
            return int(m.group(1))
    return None


def validate_completed_markdown_content(content: str) -> list[str]:
    """
    Validate a completed Markdown question paper before DOCX conversion.
    Accommodates Sections, Parts, Units, Tables, and custom reference formats.
    Returns a list of non-fatal warnings/notes when deterministic checks are uncertain
    or detect a marks mismatch.
    Raises ValueError for genuinely incomplete, empty, or invalid documents.
    """
    if not isinstance(content, str) or not content.strip():
        raise ValueError("Markdown file is empty or contains only whitespace.")

    unresolved = re.findall(r"\{\{[^{}]+\}\}", content)
    if unresolved:
        unique_placeholders = sorted(set(unresolved))
        raise ValueError(
            "Markdown question paper is incomplete and still contains unresolved template "
            f"placeholders: {', '.join(unique_placeholders)}"
        )

    non_empty_lines = [line.strip() for line in content.splitlines() if line.strip()]
    if len(non_empty_lines) < 3:
        raise ValueError(
            "Markdown question paper appears incomplete (too little content to form a valid paper)."
        )

    warnings: list[str] = []

    # Check for declared total marks
    declared_total = _extract_declared_total_marks(content)
    if declared_total is not None:
        if declared_total <= 0:
            raise ValueError(
                f"Invalid total marks ({declared_total}): Total/Maximum Marks must be a positive integer."
            )
    else:
        warnings.append(
            "Could not deterministically detect a 'Total Marks' / 'Max Marks' declaration; "
            "marks distribution was not automatically verified."
        )

    # Conservatively compare declared total vs parsed question/section marks when reliable
    parsed_total, parse_note = _extract_reliable_question_marks(content)
    if declared_total is not None:
        if parsed_total is None:
            warnings.append(parse_note)
        elif parsed_total != declared_total:
            warnings.append(
                f"MARKS MISMATCH WARNING: Declared total is {declared_total}, "
                f"but parsed question/section marks sum to {parsed_total}. Please review before finalizing."
            )

    # Check for presence of question-like structure (headings, numbered items, table rows, Q-prefixes)
    has_question_markers = bool(
        re.search(r"(?m)^(?:#{1,4}\s+|(?:\d+|Q\d+)[.)]\s+|\|.+\|)", content)
    )
    if not has_question_markers:
        warnings.append(
            "Document does not use standard Markdown headings, numbered questions, or tables; "
            "please verify the layout visually."
        )

    return warnings


def validate_reference_isolation(
    md_content: str,
    source_identity: dict[str, str],
    *,
    confirm_reference_metadata_reuse: bool = False,
    confirm_reference_logo_reuse: bool = False,
    has_logo: bool = False,
) -> tuple[bool, list[str]]:
    """
    Enforce reference isolation guardrails server-side:
    1. Detect when multiple identifying fields from the reference's source_identity
       appear in the new Markdown without explicit `confirm_reference_metadata_reuse=True`.
    2. Omit the reference logo if the document's institution differs from (or is
       unconfirmed against) the reference institution unless `confirm_reference_logo_reuse=True`.
    Returns (allow_logo, warnings).
    """
    warnings: list[str] = []
    if not source_identity:
        return True, warnings

    lowered = md_content.lower()
    matched_fields: list[str] = []
    for key, val in source_identity.items():
        v = val.strip().lower()
        if len(v) >= 5 and v in lowered:
            matched_fields.append(f"{key}={val!r}")

    if not confirm_reference_metadata_reuse and len(matched_fields) >= 2:
        raise ValueError(
            "Reference isolation guardrail triggered: the Markdown contains identifying metadata "
            f"from the reference document ({', '.join(matched_fields)}) without explicit user "
            "confirmation. Confirm with the user whether to reuse reference metadata "
            "(confirm_reference_metadata_reuse=True) or replace it with the user's own exam metadata."
        )

    allow_logo = True
    if has_logo and not confirm_reference_logo_reuse:
        ref_inst = source_identity.get("institution", "").strip().lower()
        if ref_inst and ref_inst not in lowered:
            allow_logo = False
            warnings.append(
                "Reference logo omitted: document institution differs from (or was not confirmed for) "
                "the reference institution. Set confirm_reference_logo_reuse=True only if the user "
                "confirmed reusing the same institution's logo."
            )

    return allow_logo, warnings
