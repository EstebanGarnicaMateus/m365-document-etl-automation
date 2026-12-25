# -*- coding: utf-8 -*-
"""
Sanitized Document ETL Generator.

Reads a structured CSV roster/schedule and optionally an institutional DOCX
template (supporting {{placeholder}} substitution) to generate standardized
individual .docx reports.
"""

from __future__ import annotations

import argparse
import csv
import unicodedata
from pathlib import Path

import docx


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_CSV = BASE_DIR / "sample_data" / "students_sample.csv"
DEFAULT_OUTPUT_DIR = BASE_DIR / "output_docs"


def normalize_text(value: str) -> str:
    """Normalize Unicode accents and trim whitespace."""
    nfkd = unicodedata.normalize("NFKD", value or "")
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch)).strip()


def load_records(csv_path: Path) -> list[dict[str, str]]:
    """Load records from a UTF-8 CSV file."""
    with csv_path.open("r", encoding="utf-8", newline="") as handle:
        return [dict(row) for row in csv.DictReader(handle)]


def _replace_placeholders_in_paragraph(paragraph: docx.text.paragraph.Paragraph, mapping: dict[str, str]) -> None:
    """Replace {{key}} tokens inside a paragraph while preserving style when possible."""
    full_text = paragraph.text
    if "{{" not in full_text:
        return
    updated = full_text
    for key, val in mapping.items():
        updated = updated.replace(f"{{{{{key}}}}}", val)
    if updated == full_text:
        return
    if paragraph.runs:
        paragraph.runs[0].text = updated
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.text = updated


def apply_template(template_path: Path, mapping: dict[str, str]) -> docx.document.Document:
    """Load a DOCX template and replace placeholders across paragraphs and tables."""
    doc = docx.Document(template_path)
    for paragraph in doc.paragraphs:
        _replace_placeholders_in_paragraph(paragraph, mapping)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    _replace_placeholders_in_paragraph(paragraph, mapping)
    return doc


def generate_report(record: dict[str, str], output_dir: Path, template_path: Path | None = None) -> Path:
    """Generate an individual standardized DOCX report for a single record."""
    output_dir.mkdir(parents=True, exist_ok=True)
    mapping = {k: (v or "").strip() for k, v in record.items()}

    if template_path is not None:
        doc = apply_template(template_path, mapping)
    else:
        doc = docx.Document()
        doc.add_heading(f"Individual Report #{mapping['id']}", level=1)
        doc.add_paragraph(f"Name: {mapping['student_name']}")
        doc.add_paragraph(f"Group: {mapping['group']}")
        doc.add_paragraph(f"Advisor: {mapping['advisor']}")
        doc.add_paragraph(f"Schedule Slot: {mapping['slot_start']} - {mapping['slot_end']}")

    safe_name = normalize_text(mapping["student_name"]).replace(" ", "_")
    out_path = output_dir / f"Report_{mapping['id']}_{safe_name}.docx"
    doc.save(out_path)
    return out_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Generate standardized individual DOCX reports from a CSV file."
    )
    parser.add_argument(
        "--csv",
        type=Path,
        default=DEFAULT_CSV,
        help="Path to the UTF-8 input CSV file (defaults to sample_data/students_sample.csv).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_OUTPUT_DIR,
        help="Directory where generated DOCX files will be written.",
    )
    parser.add_argument(
        "--template",
        type=Path,
        default=None,
        help="Optional DOCX template containing {{column_name}} placeholders.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    if args.template is not None and not args.template.exists():
        raise FileNotFoundError(f"Template not found: {args.template}")

    records = load_records(args.csv)
    generated = [generate_report(rec, args.output, args.template) for rec in records]
    print(f"Generated {len(generated)} standardized DOCX reports in {args.output}")


if __name__ == "__main__":
    main()
