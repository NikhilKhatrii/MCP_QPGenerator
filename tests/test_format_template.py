from mcp_qpgenerator.generator import build_markdown_content

def test_format_template_replaces_metadata_and_sections():
    template = """# {{university_name}}
## {{exam_title}}
Subject: {{subject_name}}
Duration: {{duration}} | Marks: {{total_marks}}
{{student_name}}
{{roll_number}}
{{instructions}}
{{sections}}
"""
    result = build_markdown_content(
        university_name="Example University",
        exam_title="Mid-Term Examination",
        subject_name="AI",
        subject_code="AI101",
        course="MCA",
        semester="Semester 2",
        exam_date="",
        total_marks=10,
        duration="60 minutes",
        instructions=["Attempt all questions"],
        sections=[{
            "section_title": "Section A",
            "section_marks": 5,
            "attempt_info": "Attempt both questions",
            "questions": ["Explain AI", "Define ML"],
        }],
        format_template=template,
    )
    assert "Example University" in result
    assert "Mid-Term Examination" in result
    assert "Subject: AI" in result
    assert "Duration: 60 minutes | Marks: 10" in result
    assert "Student Name:" in result
    assert "Roll Number:" in result
    assert "Attempt all questions" in result
    assert "Explain AI" in result and "Define ML" in result
    assert "{{" not in result
