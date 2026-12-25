# -*- coding: utf-8 -*-
"""
Sanitized Document ETL Generator.

Reads a student/schedule CSV, an institutional DOCX template, and optional
supplementary inputs to generate standardized individual .docx reports.
"""

from __future__ import annotations

import csv
import unicodedata
from pathlib import Path

import docx


BASE_DIR = Path(__file__).resolve().parent
SAMPLE_CSV = BASE_DIR / "sample_data" / "students_sample.csv"
OUTPUT_DIR = BASE_DIR / "output_docs"


def normalize_text(value: str) -> str:
    """Normalize Unicode accents and trim whitespace."""
    nfkd = unicodedata.normalize("NFKD", value or "")
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch)).strip()


def load_records(csv_path: Path) -> list[dict[str, str]]:
    """Load and normalize records from a UTF-8 CSV file."""
    with csv_path.open("r", encoding="utf-8", newline="") as handle:
        return [dict(row) for row in csv.DictReader(handle)]


def generate_report(record: dict[str, str], output_dir: Path) -> Path:
    """Generate an individual standardized DOCX report for a single record."""
    output_dir.mkdir(parents=True, exist_ok=True)
    doc = docx.Document()
    doc.add_heading(f"Individual Report #{record['id']}", level=1)
    doc.add_paragraph(f"Name: {record['student_name']}")
    doc.add_paragraph(f"Group: {record['group']}")
    doc.add_paragraph(f"Advisor: {record['advisor']}")
    doc.add_paragraph(f"Schedule Slot: {record['slot_start']} - {record['slot_end']}")

    safe_name = normalize_text(record["student_name"]).replace(" ", "_")
    out_path = output_dir / f"Report_{record['id']}_{safe_name}.docx"
    doc.save(out_path)
    return out_path


def main() -> None:
    records = load_records(SAMPLE_CSV)
    generated = [generate_report(rec, OUTPUT_DIR) for rec in records]
    print(f"Generated {len(generated)} standardized DOCX reports in {OUTPUT_DIR}")


if __name__ == "__main__":
    main()
