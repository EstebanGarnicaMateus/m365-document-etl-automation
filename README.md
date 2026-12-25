# Microsoft 365 Document ETL & Power Automate Packaging

A **Python** automation toolkit built to cut manual bottlenecks in recurring document generation and **Microsoft Teams / Power Automate** channel scheduling.

## Operational Impact
- **Nearly 93% less preparation time:** Reduced recurring document creation and scheduling coordination from about **30 hours to 2 hours**.
- **Scale:** Automated standardized individual `.docx` reports and scheduled Teams posts across **6 groups (around 140 users)**.

## How It Works

```mermaid
flowchart LR
    A[CSV Roster & Schedule] --> B[document_etl_generator.py]
    T[Optional DOCX Template] --> B
    B --> C[Individual Standardized DOCX Reports]

    S[schedule_sample.json] --> D[flow_package_builder.py]
    D --> E[Power Automate ZIP Package]
    E --> F[Hourly Recurrence Trigger]
    F --> G[Read sent_log.json on OneDrive]
    G --> H{Due & Not Yet Sent?}
    H -->|Yes| I[Post to Microsoft Teams Channel]
    I --> J[Update sent_log.json]
    H -->|No| K[Skip to Prevent Duplicates]
```

## Components
1. **Document ETL Generator (`document_etl_generator.py`)**
   - Reads UTF-8 CSV rosters (`sample_data/students_sample.csv` by default) and normalizes Unicode text for safe filenames.
   - Optionally loads a custom `.docx` template and replaces `{{column_name}}` placeholders across paragraphs and tables.
2. **Programmatic Power Automate Builder (`flow_package_builder.py`)**
   - Generates an importable **Power Automate / Azure Logic Apps** `.zip` flow package (`definition.json`) from `sample_data/schedule_sample.json`.
   - Includes a real idempotent state-tracking loop (`Get_sent_log` → `Initialize_sent_ids` → `Parse_schedule` → `Apply_to_each_post` → `Condition_not_already_sent` → `Post_message_in_Teams` → `Persist_sent_log_OneDrive`) so messages are never duplicated.

## Tech Stack
- **Language:** Python 3.10+
- **Libraries:** `python-docx`, standard library (`argparse`, `csv`, `json`, `pathlib`, `unicodedata`, `uuid`, `zipfile`)
- **Microsoft 365 Ecosystem:** Power Automate (Logic Apps JSON schema), Microsoft Teams, OneDrive for Business

## Quickstart (Sanitized Sample)

```powershell
pip install -r requirements.txt

# 1. Generate sample DOCX reports (or pass --template my_template.docx)
python document_etl_generator.py --csv sample_data/students_sample.csv --output output_docs

# 2. Build an importable Power Automate ZIP package
$env:PA_ONEDRIVE_CONN_NAME = "your-onedrive-conn-id"
$env:PA_TEAMS_CONN_NAME    = "your-teams-conn-id"
$env:PA_TEAM_ID            = "your-team-id"
$env:PA_CHANNEL_ID         = "your-channel-id"
python flow_package_builder.py --schedule sample_data/schedule_sample.json --output Teams_Scheduled_Posts_Flow.zip
```

> **Privacy Notice:** Production rosters, institutional templates, and Microsoft 365 connection IDs are excluded. Only fictional sample files (`sample_data/`) and environment-variable placeholders are committed.

## Author
**Esteban Garnica Mateus** — Physicist · Junior Data Analyst & Process Automation  
[Portfolio](https://estebangarnicamateus.github.io/) · [LinkedIn](https://www.linkedin.com/in/esteban-garnica-mateus/) · [GitHub](https://github.com/EstebanGarnicaMateus)
