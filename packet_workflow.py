"""Prepare editable application packets and export reviewed drafts."""

from __future__ import annotations

import argparse
import json
import re
import shutil
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any


REPO_ROOT = Path(__file__).resolve().parent
DEFAULT_SPEC = "packet_specs.sample.json"
DOCUMENTS = (("resume", "resume_template"), ("cover-letter", "cover_letter_template"))


def slugify(value: str) -> str:
    return re.sub(r"[^a-zA-Z0-9]+", "-", value.strip().lower()).strip("-") or "packet"


def resolve_relative(value: str) -> Path:
    path = Path(value)
    if path.anchor:
        raise ValueError(f"Use a repository-relative path: {value}")
    result = (REPO_ROOT / path).resolve()
    if not result.is_relative_to(REPO_ROOT):
        raise ValueError(f"Path must stay inside the repository: {value}")
    return result


def load_packets(spec_path: Path) -> list[dict[str, Any]]:
    data = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    packets = data.get("packets") if isinstance(data, dict) else None
    if not isinstance(packets, list) or not packets or not all(isinstance(p, dict) for p in packets):
        raise ValueError("Spec must contain a nonempty 'packets' list of objects.")
    return packets


def output_paths(packet: dict[str, Any]) -> tuple[Path, str]:
    prefix = f"{slugify(packet.get('company', 'Company'))}-{slugify(packet.get('role', 'Role'))}"
    folder = resolve_relative(packet.get("output_dir", f"generated/{prefix}"))
    if not folder.is_relative_to(REPO_ROOT / "generated") or folder == REPO_ROOT / "generated":
        raise ValueError("Use a dedicated output folder under generated/.")
    return folder, prefix


def input_file(packet: dict[str, Any], key: str) -> Path:
    value = packet.get(key)
    if not value:
        raise ValueError(f"Specify {key} in each packet.")
    path = resolve_relative(value)
    if not path.is_file():
        raise FileNotFoundError(f"Missing {key}: {value}")
    return path


def write_draft(template: Path, edits: dict[str, list[dict[str, Any]]], destination: Path) -> None:
    from docx import Document

    document = Document(template)
    for index, replacements in edits.items():
        paragraph_index = int(index)
        if not 0 <= paragraph_index < len(document.paragraphs):
            raise ValueError(f"{template.name}: paragraph {index} is outside the template.")
        paragraph = document.paragraphs[paragraph_index]
        for replacement in replacements:
            run_index = replacement["run"]
            if not 0 <= run_index < len(paragraph.runs):
                raise ValueError(f"{template.name}: paragraph {index} has no run {run_index}.")
            run = paragraph.runs[run_index]
            if run.text != replacement["before"]:
                raise ValueError(f"{template.name}: expected text differs at paragraph {index}, run {run_index}.")
            run.text = replacement["text"]
    document.save(destination)


def build(packet: dict[str, Any]) -> None:
    folder, prefix = output_paths(packet)
    if folder.exists():
        raise FileExistsError(f"Output already exists: {folder.relative_to(REPO_ROOT)}. Choose a new revision folder.")
    base_context = input_file(packet, "base_context")
    research = input_file(packet, "research_notes") if packet.get("research_notes") else None
    templates = {name: input_file(packet, key) for name, key in DOCUMENTS}
    edits = packet.get("draft_edits", {})
    unknown_documents = edits.keys() - templates.keys()
    if unknown_documents:
        raise ValueError(f"Unknown draft documents: {', '.join(sorted(unknown_documents))}")

    folder.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=folder.parent) as temporary:
        staged = Path(temporary) / folder.name
        staged.mkdir()
        for name, template in templates.items():
            target = staged / f"{prefix}-{name}.docx"
            if name in edits:
                write_draft(template, edits[name], target)
            else:
                shutil.copy2(template, target)

        jd = packet.get("job_description", "")
        (staged / "job_description.txt").write_text(jd.rstrip() + "\n", encoding="utf-8")
        if research:
            shutil.copy2(research, staged / "internet_research.md")
        (staged / f"{prefix}-packet-notes.md").write_text(
            f"# {packet.get('company', 'Company')} · {packet.get('role', 'Role')}\n\n"
            "## Job description\n\n" + jd + "\n\n"
            "## Inputs\n\n"
            f"- Career context: `{base_context.relative_to(REPO_ROOT).as_posix()}`\n"
            + ("- Research: `internet_research.md`\n" if research else "")
            + "\n## Review record\n\n"
            "- Evidence and argument review: pending\n"
            "- Hiring-reader review: pending\n"
            "- Page-by-page PDF review: pending\n",
            encoding="utf-8",
        )
        staged.rename(folder)
    print(f"Built packet drafts: {folder.relative_to(REPO_ROOT)}")


def inspect_pdf(path: Path, review_folder: Path) -> int:
    import fitz

    with fitz.open(path) as document:
        if not document.page_count:
            raise ValueError(f"{path.name} has no pages.")
        for number, page in enumerate(document, start=1):
            if not page.get_text().strip():
                raise ValueError(f"{path.name} page {number} has no extractable text.")
            page.get_pixmap(matrix=fitz.Matrix(1.4, 1.4), alpha=False).save(
                review_folder / f"{path.stem}-page-{number}.png"
            )
        return document.page_count


def export(packet: dict[str, Any], combine: bool) -> None:
    import fitz
    import win32com.client

    folder, prefix = output_paths(packet)
    drafts = [folder / f"{prefix}-{name}.docx" for name, _ in DOCUMENTS]
    for draft in drafts:
        if not draft.is_file():
            raise FileNotFoundError(f"Build the packet first. Missing {draft.relative_to(REPO_ROOT)}.")

    with TemporaryDirectory(dir=folder) as temporary:
        staged = Path(temporary)
        review_folder = staged / "_pdf_review"
        review_folder.mkdir()
        pdfs = [staged / draft.with_suffix(".pdf").name for draft in drafts]
        word = win32com.client.DispatchEx("Word.Application")
        try:
            word.Visible = False
            word.DisplayAlerts = 0
            for draft, pdf in zip(drafts, pdfs, strict=True):
                document = word.Documents.Open(str(draft), ReadOnly=True, AddToRecentFiles=False)
                try:
                    document.ExportAsFixedFormat(str(pdf), 17)
                finally:
                    document.Close(False)
        finally:
            word.Quit()

        counts = [inspect_pdf(pdf, review_folder) for pdf in pdfs]
        if combine:
            combined = staged / f"{prefix}-application.pdf"
            with fitz.open() as merged:
                for pdf in pdfs:
                    with fitz.open(pdf) as source:
                        merged.insert_pdf(source)
                if merged.page_count != sum(counts):
                    raise RuntimeError("Combined PDF does not contain both complete documents.")
                merged.save(combined)
            pdfs.append(combined)
        for pdf in pdfs:
            pdf.replace(folder / pdf.name)
        destination = folder / "_pdf_review"
        destination.mkdir(exist_ok=True)
        for draft in drafts:
            for old_image in destination.glob(f"{draft.stem}-page-*.png"):
                old_image.unlink()
        for image in review_folder.iterdir():
            image.replace(destination / image.name)

    print(f"Exported {folder.relative_to(REPO_ROOT)} (resume: {counts[0]} pages, cover letter: {counts[1]} pages).")
    print("Inspect every page in _pdf_review before using the PDFs.")


def doctor(packet: dict[str, Any]) -> None:
    folder, prefix = output_paths(packet)
    print(f"Packet: {prefix}")
    for key in ("base_context", *(key for _, key in DOCUMENTS)):
        print(f"  ok {key}: {input_file(packet, key).relative_to(REPO_ROOT)}")
    if packet.get("research_notes"):
        print(f"  ok research_notes: {input_file(packet, 'research_notes').relative_to(REPO_ROOT)}")
    print(f"  output: {folder.relative_to(REPO_ROOT)}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("command", choices=("doctor", "build", "export"))
    parser.add_argument("--spec", default=DEFAULT_SPEC, help="Repository-relative spec path")
    parser.add_argument("--combine", action="store_true", help="Export a resume-first combined PDF")
    args = parser.parse_args()
    if args.combine and args.command != "export":
        parser.error("--combine requires export.")
    try:
        packets = load_packets(resolve_relative(args.spec))
        for packet in packets:
            if args.command == "doctor":
                doctor(packet)
            elif args.command == "build":
                build(packet)
            else:
                export(packet, args.combine)
    except (ImportError, KeyError, OSError, TypeError, ValueError) as exc:
        parser.exit(1, f"Packet workflow: {exc}\n")


if __name__ == "__main__":
    main()
