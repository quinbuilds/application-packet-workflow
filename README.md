# Application Packet Workflow

Reusable workflow for generating tailored application packets from a job description, base career context, research notes, and styled resume/cover-letter templates.

This shareable base contains workflow instructions, a CLI script, sample specs, prompt guidance, and placeholder templates. It does not contain personal application outputs, private background indexes, caches, rendered PDF review images, or `.git` state.

## Workflow Assets

- `./PACKET_WORKFLOW.md`: CLI workflow and operating instructions.
- `./application_packet_procedure.md`: End-to-end drafting, review, rendering, and quality-control procedure.
- `./packet_workflow.py`: Reusable packet-generation CLI.
- `./packet_specs.sample.json`: Example packet spec to copy and edit.
- `./requirements-packet-workflow.txt`: Python dependencies.
- `./setup_packet_workflow.ps1`: Optional Windows setup helper.
- `./use_workspace_tools.ps1`: Optional helper that adds local tools to `PATH` for the current PowerShell session.
- `./internet_research_template.md`: Compact research artifact template.
- `./positioning_guide.md`: Replaceable base positioning guide.
- `./templates/resume-template.docx`: Placeholder editable resume template.
- `./templates/cover-letter-template.docx`: Placeholder editable cover-letter template.
- `./background/base_context.md`: Replaceable background context prompt.
- `./background/application_repository/README.md`: Notes for optional retrieval examples.

## Prompt A New User First

Before using the workflow for someone new, collect updated starting templates and base context. Keep all paths relative to this folder.

Ask for:

- Current resume template or styled source resume to replace `./templates/resume-template.docx`.
- Current cover-letter template or styled source cover letter to replace `./templates/cover-letter-template.docx`.
- Base resume facts, career history, education, skills, and claim boundaries to update `./background/base_context.md`.
- Positioning rules or role-specific framing to update `./positioning_guide.md`.
- Target job description text to put in `./packet_specs.sample.json` or a copied spec file.
- Company or role research notes using `./internet_research_template.md`.
- Any private details that should never appear in generated drafts.

Useful first prompt:

```text
I can build this from the Application Packet Workflow. Please provide your current styled resume template for ./templates/resume-template.docx, your cover-letter template for ./templates/cover-letter-template.docx, your base career context for ./background/base_context.md, and the target job description/research notes for a copied packet spec based on ./packet_specs.sample.json. Tell me any claims, companies, dates, contact details, or private facts that should not appear in shared drafts.
```

Useful prompt to generate a first example:

```text
Please help me create a safe first example for this workflow. Ask me for a fictional or public-domain target role, a generic candidate profile, and any boundaries for what should not be included. Then generate example content for ./background/base_context.md, ./positioning_guide.md, ./internet_research_template.md, and a copied packet spec based on ./packet_specs.sample.json. Keep the example generic, avoid real private information, and use only relative paths.
```

## Basic Use

1. Replace `./templates/resume-template.docx` and `./templates/cover-letter-template.docx` with the new user's templates.
2. Update `./background/base_context.md` and `./positioning_guide.md`.
3. Copy `./packet_specs.sample.json` to a new spec file and fill in the target role fields.
4. Run:

```powershell
python .\packet_workflow.py doctor
python .\packet_workflow.py build --spec .\packet_specs.sample.json
```

Generated packets go into the relative output folder named by each packet spec entry.

## Cache Policy

Do not share generated cache folders or local state. Exclude:

- `./.tools/`
- `./__pycache__/`
- `./.git/`
- `./_pdf_review/`
- `./background/application_repository/text_cache/`
- generated PDFs and company-specific packet folders unless intentionally sharing a completed packet
