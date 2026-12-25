# Microsoft 365 Document ETL & Power Automate Packaging

A **Python** automation suite that eliminates manual operational bottlenecks in multi-source document generation and **Microsoft Teams / Power Automate** workflow orchestration.

## Operational Impact
- **~93% Workload Reduction:** Cut recurring document preparation and workflow coordination time from **~30 hours to ~2 hours**.
- **Scale:** Automated standardized individual `.docx` report generation and scheduled Teams channel communications across **6 parallel groups (~140 users)**.

## Architecture & Components
1. **Multi-Source Document ETL (`document_etl_generator.py`):**
   - Ingests structured `CSV` rosters/schedules and merges them with institutional `.docx` templates.
   - Normalizes Unicode strings (`unicodedata`) and outputs standardized, ready-to-distribute `.docx` deliverables.
2. **Programmatic Power Automate Packaging (`flow_package_builder.py`):**
   - Generates importable **Microsoft Power Automate / Azure Logic Apps** `.zip` flow packages (`definition.json`) directly from Python.
   - Implements **idempotent state tracking** using a `sent_log` file in **OneDrive for Business** to prevent duplicate posts in **Microsoft Teams** channels.

## Tech Stack
- **Language:** Python 3.10+
- **Libraries:** `python-docx`, `PyMuPDF` (`fitz` in full production pipeline), `csv`, `json`, `uuid`, `zipfile`, `unicodedata`
- **Enterprise Ecosystem:** Microsoft Power Automate (Logic Apps JSON schema), Microsoft Teams, OneDrive for Business

## Quickstart (Sanitized Sample)

```powershell
pip install python-docx
python document_etl_generator.py
python flow_package_builder.py
```

> **Privacy Notice:** All production rosters, templates, and Microsoft 365 connection IDs have been removed. Only sanitized sample data (`sample_data/students_sample.csv`) and environment-variable placeholders (`PA_ONEDRIVE_CONN_NAME`, `PA_TEAMS_CONN_NAME`) are included.

## Author
**Esteban Garnica Mateus** — Physicist | Process Automation Specialist & Data Analyst
[LinkedIn](https://www.linkedin.com/in/esteban-garnica-mateus/) · [GitHub](https://github.com/EstebanGarnicaMateus)
