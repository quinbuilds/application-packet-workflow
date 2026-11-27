# Packet Workflow

## Setup

```powershell
python -m venv .\.venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r .\requirements-packet-workflow.txt
```

## Start a packet

1. Put current background, preferred templates, and research notes in `private/`.
2. Copy `packet_specs.sample.json` into `private/` and fill in the actual role and job description. All paths inside the spec and the path passed to `--spec` are relative to the repository root.
3. Draft and complete the two content-review passes in the [procedure](application_packet_procedure.md).
4. Add reviewed edits to the spec or edit the copied Word documents directly.

```powershell
python .\packet_workflow.py doctor --spec private/packet.json
python .\packet_workflow.py build --spec private/packet.json
python .\packet_workflow.py export --spec private/packet.json
```

Omit `draft_edits` to start with exact template copies. To populate a template from a spec, use the `resume` and `cover-letter` keys in `draft_edits`. Under each key, map zero-based body paragraph indexes to lists of run edits. Each edit gives a zero-based `run` number, its exact current text in `before`, and the replacement in `text`. The builder checks the original text so changes to template structure fail before a draft is saved. Editing individual runs retains their styling and paragraph formatting. Use Word directly for headers, tables, and more extensive layout revisions.

Each packet gets a dedicated directory under `generated/`. Set a new `output_dir` for a rebuild so earlier drafts and manual edits remain available. Export reads the current DOCX files from that directory. It creates separate PDFs and writes a PNG of each page to `_pdf_review/` after checking for pages with no extractable text.

Use `export --combine` for a form that needs one attachment. The combined PDF puts the resume first and preserves both separate PDFs. After changing either DOCX, re-export with `--combine` if you plan to use a combined attachment. Check the employer's instructions and file-size limit before submitting.
