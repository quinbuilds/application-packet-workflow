# Packet Workflow

This workflow turns a target job description and current user context into a resume/cover-letter packet while preserving relative paths and avoiding private cache/output state.

## Setup

```powershell
python -m venv .\.venv
.\.venv\Scripts\Activate.ps1
pip install -r .\requirements-packet-workflow.txt
```

Optional:

```powershell
.\setup_packet_workflow.ps1
```

## Standard Run

1. Copy `./packet_specs.sample.json` to a target-specific spec file.
2. Replace the placeholder values in the copied spec.
3. Confirm `./background/base_context.md` reflects the current user.
4. Confirm `./positioning_guide.md` reflects the target role type and the user's claim boundaries.
5. Confirm `./templates/resume-template.docx` and `./templates/cover-letter-template.docx` are the user's preferred styles.
6. Run:

```powershell
python .\packet_workflow.py doctor --spec .\packet_specs.sample.json
python .\packet_workflow.py build --spec .\packet_specs.sample.json
```

## Relative Path Rule

All assets in specs and documentation should use paths relative to this repository root, for example:

- `./templates/resume-template.docx`
- `./templates/cover-letter-template.docx`
- `./background/base_context.md`
- `./internet_research_template.md`

Avoid absolute local paths, machine-specific drive letters, and personal cache directories.

## Generate A Safe First Example

If a new user wants an example before using real materials, prompt them for fictional or public-domain inputs:

```text
Let's create a safe example packet before using private materials. Please provide a fictional company, fictional role, generic candidate profile, and any boundaries for what should not be included. I will generate example content for ./background/base_context.md, ./positioning_guide.md, ./internet_research_template.md, and a copied spec based on ./packet_specs.sample.json using only relative paths.
```

## Review Gate

Before sharing generated drafts, check:

- Does every claim come from `./background/base_context.md`, the user's supplied materials, or target research?
- Are placeholders removed?
- Are private notes, cache paths, and local usernames absent?
- Are generated outputs intentionally included, or should only the workflow be shared?
