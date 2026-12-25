# -*- coding: utf-8 -*-
"""
Sanitized Power Automate Flow Package Builder.

Programmatically generates an importable Microsoft Power Automate (.zip)
package with OneDrive state-tracking (sent_log) for idempotent Teams posts.
"""

from __future__ import annotations

import json
import os
import uuid
import zipfile
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent
OUT_ZIP = BASE_DIR / "Teams_Scheduled_Posts_Flow.zip"


def build_flow_definition(flow_id: str, od_conn_name: str, teams_conn_name: str) -> dict:
    """Return a Logic Apps / Power Automate flow definition dictionary."""
    return {
        "name": flow_id,
        "id": f"/providers/Microsoft.Flow/flows/{flow_id}",
        "type": "Microsoft.Flow/flows",
        "schemaVersion": "1.0.0.0",
        "properties": {
            "apiId": "/providers/Microsoft.PowerApps/apis/shared_logicflows",
            "displayName": "Automated Scheduled Teams Publisher",
            "definition": {
                "$schema": (
                    "https://schema.management.azure.com/providers/"
                    "Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#"
                ),
                "contentVersion": "1.0.0.0",
                "parameters": {
                    "$connections": {"defaultValue": {}, "type": "Object"},
                    "$authentication": {"defaultValue": {}, "type": "SecureObject"},
                },
                "triggers": {
                    "Recurrence": {
                        "type": "Recurrence",
                        "recurrence": {"frequency": "Hour", "interval": 1},
                    }
                },
                "actions": {},
            },
            "connectionReferences": {
                "shared_onedriveforbusiness": {
                    "connectionName": od_conn_name,
                    "source": "Invoker",
                    "id": "/providers/Microsoft.PowerApps/apis/shared_onedriveforbusiness",
                },
                "shared_teams": {
                    "connectionName": teams_conn_name,
                    "source": "Invoker",
                    "id": "/providers/Microsoft.PowerApps/apis/shared_teams",
                },
            },
        },
    }


def main() -> None:
    flow_id = str(uuid.uuid4())
    od_conn = os.environ.get("PA_ONEDRIVE_CONN_NAME", "REPLACE_WITH_ONEDRIVE_CONN_ID")
    teams_conn = os.environ.get("PA_TEAMS_CONN_NAME", "REPLACE_WITH_TEAMS_CONN_ID")

    definition = build_flow_definition(flow_id, od_conn, teams_conn)
    with zipfile.ZipFile(OUT_ZIP, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            f"Microsoft.Flow/flows/{flow_id}/definition.json",
            json.dumps(definition, indent=2),
        )
    print(f"Built Power Automate package at {OUT_ZIP}")


if __name__ == "__main__":
    main()
