"""Build editable application packet starter files from relative-path specs."""

from __future__ import annotations

import argparse
import json
import re
import shutil
from pathlib import Path
from typing import Any


REPO_ROOT = Path(__file__).resolve().parent
DEFAULT_SPEC = REPO_ROOT / "packet_specs.sample.json"


def slugify(value: str) -> str:
    slug = re.sub(r"[^a-zA-Z0-9]+", "-", value.strip().lower()).strip("-")
    return slug or "packet"


def resolve_relative(path_value: str | None, *, base: Path = REPO_ROOT) -> Path | None:
    if not path_value:
        return None
    path = Path(path_value)
    if path.is_absolute():
        raise ValueError(f"Use a relative path instead of absolute path: {path_value}")
    return (base / path).resolve()


def load_spec(spec_path: Path) -> dict[str, Any]:
    with spec_path.open("r", encoding="utf-8") as handle:
        data = json.load(handle)
    if "packets" not in data or not isinstance(data["packets"], list):
        raise ValueError("Spec must contain a 'packets' list.")
    return data


def doctor(spec_path: Path) -> None:
    data = load_spec(spec_path)
    required = ["base_context", "resume_template", "cover_letter_template"]
    for index, packet in enumerate(data["packets"], start=1):
        print(f"Packet {index}: {packet.get('company', '[company]')} - {packet.get('role', '[role]')}")
        for key in required:
            resolved = resolve_relative(packet.get(key))
            if resolved and resolved.exists():
                print(f"  ok {key}: {packet[key]}")
            else:
                print(f"  missing {key}: {packet.get(key)}")


def build(spec_path: Path) -> None:
    data = load_spec(spec_path)
    for packet in data["packets"]:
        company = packet.get("company", "Company")
        role = packet.get("role", "Role")
        default_output = f"./generated/{slugify(company)}-{slugify(role)}"
        output_dir = resolve_relative(packet.get("output_dir", default_output))
        if output_dir is None:
            raise ValueError("output_dir could not be resolved.")
        output_dir.mkdir(parents=True, exist_ok=True)

        resume_template = resolve_relative(packet.get("resume_template"))
        cover_template = resolve_relative(packet.get("cover_letter_template"))
        if not resume_template or not resume_template.exists():
            raise FileNotFoundError(f"Missing resume template: {packet.get('resume_template')}")
        if not cover_template or not cover_template.exists():
            raise FileNotFoundError(f"Missing cover letter template: {packet.get('cover_letter_template')}")

        prefix = f"{slugify(company)}-{slugify(role)}"
        shutil.copy2(resume_template, output_dir / f"{prefix}-resume.docx")
        shutil.copy2(cover_template, output_dir / f"{prefix}-cover-letter.docx")

        notes = output_dir / f"{prefix}-packet-notes.md"
        notes.write_text(
            "\n".join(
                [
                    f"# {company} - {role}",
                    "",
                    "## Job Description",
                    packet.get("job_description", ""),
                    "",
                    "## Research Notes",
                    f"See `{packet.get('research_notes', './internet_research_template.md')}`.",
                    "",
                    "## Drafting Checklist",
                    "- Update copied resume template.",
                    "- Update copied cover-letter template.",
                    "- Verify every claim against base context.",
                    "- Remove placeholders before sharing.",
                    "",
                ]
            ),
            encoding="utf-8",
        )
        print(f"Built packet starter: {output_dir.relative_to(REPO_ROOT)}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Application packet workflow helper")
    parser.add_argument("command", choices=["doctor", "build"])
    parser.add_argument("--spec", default=str(DEFAULT_SPEC), help="Relative spec path")
    args = parser.parse_args()

    spec_path = resolve_relative(args.spec)
    if spec_path is None:
        raise ValueError("Spec path is required.")

    if args.command == "doctor":
        doctor(spec_path)
    else:
        build(spec_path)


if __name__ == "__main__":
    main()
