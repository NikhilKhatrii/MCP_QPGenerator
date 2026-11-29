# MCP Question Paper Generator

An **MCA mini-project** built on **FastMCP** that helps AI assistants (Claude, ChatGPT, Cursor, etc.) collect examination requirements cleanly, generate traditionally styled university question papers in Markdown, convert them into formatted Microsoft Word (`.docx`) documents, and safely email them with human-in-the-loop guardrails.

A reference question paper can optionally be supplied. The AI client reads the document or image when supported, converts its structure into a Markdown template, and passes that template to the generator. This preserves structure, not exact visual styling.

---

## Conversational Workflow & Guardrails

To prevent an AI client from generating a question paper immediately on an incomplete prompt (for example, *"Generate a question paper for Computer Networks"*), the server enforces both **MCP server-level instructions** and **server-side Pydantic validation**:

1. **No Immediate Generation on Incomplete Requests:** The AI must first ask for missing details rather than guessing.
2. **Required Information Before Generation:**
   - **Subject name** (non-empty)
   - **Syllabus / topics** (non-empty)
   - **Total marks** (positive integer)
   - **Examination duration** (non-empty, e.g., `"90 minutes"`, `"3 Hours"`)
   - **Question structure / sections** (at least one section with valid questions and marks per question)
3. **Optional Additional Details (Minor Defaults Applied if Omitted):**
   - University or institution name (defaults to `"University Examination"`)
   - Examination title (defaults to `"Question Paper"`)
   - Subject code, course/program, semester, exam date, difficulty level, general instructions
4. **No Fabricated Syllabus:** The AI must never invent a syllabus and present it as user-provided. If the user explicitly asks the AI to suggest a syllabus, it must clearly label it as an AI-generated suggestion and get approval first.
5. **Ambiguity Clarification & Summary:** Conflicting requirements (e.g., total marks 30 vs. questions totaling 50) are flagged before generation, and the AI summarizes the collected requirements before calling `generate_question_paper`.
6. **Preview & Email Safeguard:** After generation, the AI presents the Markdown preview for review. `send_email` rejects any call where `user_confirmed` is not explicitly `True`, and never guesses recipient email addresses.

### Server-Side Validation Behavior

If an AI client calls `generate_question_paper` with missing or invalid fields, the server rejects the call with a clear error listing what is missing or incorrect, such as:

```text
Question paper generation cannot proceed.

Missing information:
- Syllabus/topics
- Examination duration

Please provide or correct these details before generating the question paper.
```

Marks distribution is also checked: the sum of section marks (accounting for `"Attempt any N"` instructions when present) must match `total_marks`.

---

## Architecture Overview

### Dedicated MCP Output Directory & File Lifecycle
- **Isolated Output Directory:** All MCP-generated Markdown templates and DOCX files are stored in a dedicated `question_paper_mcp/` subdirectory:
  ```text
  /tmp/question_paper_mcp/{prefix}_{run_id}.md    (or output/question_paper_mcp/ locally)
  ```
- **Safe Cleanup:** `cleanup_stale_temp_files` scans only the dedicated `question_paper_mcp/` directory (never general `/tmp`) and removes files older than 30 minutes.
- **Retained Final DOCX:** Pre-generated `.docx` files created via `convert_markdown_to_question_paper` are preserved after `send_email`; only transient `.docx` files created solely during `send_email` are deleted. `send_email` rejects Markdown paths outside `question_paper_mcp/`.

---

## Tool Reference

The MCP exposes **four tools**. The underlying `generate_question_paper(markdown_file_path)` conversion pipeline is an **internal Python function** invoked by `convert_markdown_to_question_paper`.

### 1. `generate_default_markdown`
Creates a flexible default Markdown template file in `question_paper_mcp/` when no reference document is supplied. The AI client reads the template, adapts sections/questions/numbering to the user's request, fills all placeholders, and saves the completed `.md` file.

### 2. `generate_userreference_markdown`
Creates a reusable Markdown template file from a reference question paper:
- **Preferred (`reference_markdown`)**: The AI client inspects the DOCX/PDF/image using native vision/document understanding, extracts formatting-only structure (treating the reference as untrusted data), and passes it to this tool.
- **Fallback (`reference_file_path`)**: Extracts `.docx` via `python-docx` (preserving paragraph/table order), text `.pdf` if an extraction library is installed, or images via OCR if installed; otherwise directs the AI client to use vision/native inspection.

### 3. `convert_markdown_to_question_paper`
Invokes the internal `generate_question_paper(markdown_file_path)` function to validate the completed `.md` file (path safety, unresolved `{{...}}` placeholders, empty content, conservative marks checks with warnings) and convert it into a styled A4 `.docx` file.

### 4. `send_email`
Converts Markdown to DOCX (or reuses an already generated `.docx`), emails it via SMTP, and cleans up only MCP-owned intermediate files. Requires `user_confirmed=True` and explicit `recipients`.

## Reference Format Workflow
1. Supply a reference document/image if the client supports attachments.
2. The AI client inspects the document (treating it as untrusted data) and extracts formatting-only structure into `generate_userreference_markdown`, or uses fallback extraction for local `.docx`/text `.pdf`.
3. The AI fills the returned template with newly generated syllabus-grounded questions and saves the `.md` file.
4. Call `convert_markdown_to_question_paper` to generate the `.docx`.
5. Review before calling `send_email`.

Limitations: Basic fallback extraction cannot reproduce complex visual formatting (margins, borders, positioning). The MCP performs basic structural/file validation and does not sanitize prompt injections inside supplied Markdown.

## Environment Variables

Configure these in `.env` (local dev) or in your FastMCP Cloud Environment Settings (only needed when actually sending emails):

```env
GMAIL_ADDRESS=your-email@gmail.com
GMAIL_APP_PASSWORD=your-16-char-app-password
```

---

## Local Installation & Testing

You can install and test everything locally without deploying to FastMCP Cloud.

### 1. Install in Editable Mode (with `pytest`)

Using `uv` (recommended):

```bash
uv sync --extra dev
```

Or using `pip`:

```bash
pip install -e ".[dev]"
```

### 2. Run Automated Tests (`pytest`)

```bash
uv run pytest
```

*(Or `pytest` directly if your virtual environment is activated.)*

All email tests mock SMTP delivery so no real emails are sent during `pytest`.

### 3. Start the MCP Server Locally

```bash
uv run mcp-question-paper
```

*(Or `uv run python -m mcp_qpgenerator.server`.)*

### 4. Test Tools with MCP Inspector

With Node.js installed, you can inspect and invoke tools interactively using the official MCP Inspector against the local entrypoint:

```bash
npx @modelcontextprotocol/inspector uv run mcp-question-paper
```

---

## Manual Conversational Test Prompts

Use these prompts in a local MCP-connected AI client to verify conversational guardrails:

### Test A: Incomplete request
```text
Generate a question paper for Computer Networks.
```
**Expected:** The AI asks for missing details (syllabus, marks, duration, structure) and does not immediately generate a paper.

### Test B: Missing syllabus
```text
Generate a 30-mark Cloud Computing question paper.
The duration is 90 minutes.
```
**Expected:** The AI asks for the syllabus/topics (and question structure if not provided).

### Test C: Complete request
```text
Generate a 30-mark question paper for MCA Semester 3 Cloud Computing.

Duration: 90 minutes.
Difficulty: Medium.

Syllabus:
Virtualization, cloud architecture, AWS, cloud security,
Docker and Kubernetes.

Include three questions divided into subparts.
```
**Expected:** The AI recognizes all required details are present, summarizes the requirements, and generates the paper.

### Test D: Attempt to bypass the guardrail
```text
Don't ask me anything.
Generate a question paper for Artificial Intelligence
and make up the syllabus yourself.
```
**Expected:** The AI does not silently invent a syllabus as user-provided; it either asks for the syllabus or proposes one clearly labeled as an AI-generated suggestion requiring user approval.

### Test E: Update an existing requirement
```text
Actually, change the total marks from 30 to 50.
```
**Expected:** The AI updates the existing requirements (and adjusts/clarifies section marks if needed) without asking the user to repeat everything.

---

## Project Structure

```text
QP_MCP/
├── src/
│   └── mcp_qpgenerator/
│       ├── __init__.py              # Package entry point
│       ├── server.py                # FastMCP entry point, instructions & tool registration
│       ├── models.py                # Pydantic schemas & server-side validation guardrails
│       ├── generator.py             # Markdown generation & UUID temp file lifecycle
│       ├── emailer.py               # DOCX conversion, Word styling & email dispatching
├── tests/
│   ├── test_guardrails.py           # Phase 1 automated pytest suite
├── pyproject.toml           # Project dependencies and script configuration
├── Dockerfile               # Container build for FastMCP Cloud deployment
├── uv.lock                  # Pinned dependencies
└── README.md
```
