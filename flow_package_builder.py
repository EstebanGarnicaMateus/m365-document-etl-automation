# -*- coding: utf-8 -*-
"""
Sanitized Power Automate Flow Package Builder.

Programmatically generates an importable Microsoft Power Automate (.zip)
package implementing idempotent scheduled posts in Microsoft Teams backed by
a sent_log.json state file in OneDrive for Business.
"""

from __future__ import annotations

import argparse
import json
import os
import uuid
import zipfile
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_SCHEDULE = BASE_DIR / "sample_data" / "schedule_sample.json"
DEFAULT_OUT_ZIP = BASE_DIR / "Teams_Scheduled_Posts_Flow.zip"


def load_schedule(schedule_path: Path) -> list[dict]:
    """Load scheduled post definitions from a UTF-8 JSON file."""
    with schedule_path.open("r", encoding="utf-8") as handle:
        data = json.load(handle)
    if not isinstance(data, list):
        raise ValueError("Schedule JSON must be a list of post objects.")
    return data


def build_flow_definition(
    flow_id: str,
    schedule: list[dict],
    od_conn_name: str,
    teams_conn_name: str,
    team_id: str,
    channel_id: str,
    sent_log_path: str,
) -> dict:
    """Return a Logic Apps / Power Automate flow definition dictionary."""
    actions = {
        "Get_sent_log": {
            "type": "OpenApiConnection",
            "inputs": {
                "host": {
                    "connectionName": "shared_onedriveforbusiness",
                    "operationId": "GetFileContentByPath",
                    "apiId": "/providers/Microsoft.PowerApps/apis/shared_onedriveforbusiness",
                },
                "parameters": {
                    "path": sent_log_path,
                    "inferContentType": True,
                },
            },
            "runAfter": {},
        },
        "Initialize_sent_ids": {
            "type": "InitializeVariable",
            "inputs": {
                "variables": [
                    {
                        "name": "SentPostIds",
                        "type": "array",
                        "value": "@json(string(body('Get_sent_log')))",
                    }
                ]
            },
            "runAfter": {"Get_sent_log": ["Succeeded"]},
        },
        "Parse_schedule": {
            "type": "Compose",
            "inputs": schedule,
            "runAfter": {"Initialize_sent_ids": ["Succeeded"]},
        },
        "Apply_to_each_post": {
            "type": "Foreach",
            "foreach": "@outputs('Parse_schedule')",
            "runAfter": {"Parse_schedule": ["Succeeded"]},
            "actions": {
                "Condition_not_already_sent": {
                    "type": "If",
                    "expression": {
                        "and": [
                            {
                                "not": {
                                    "contains": [
                                        "@variables('SentPostIds')",
                                        "@items('Apply_to_each_post')?['post_id']",
                                    ]
                                }
                            },
                            {
                                "lessOrEquals": [
                                    "@items('Apply_to_each_post')?['publish_at_utc']",
                                    "@utcNow()",
                                ]
                            },
                        ]
                    },
                    "actions": {
                        "Post_message_in_Teams": {
                            "type": "OpenApiConnection",
                            "inputs": {
                                "host": {
                                    "connectionName": "shared_teams",
                                    "operationId": "PostMessageToConversation",
                                    "apiId": "/providers/Microsoft.PowerApps/apis/shared_teams",
                                },
                                "parameters": {
                                    "poster": "Flow bot",
                                    "location": "Channel",
                                    "body/recipient/groupId": team_id,
                                    "body/recipient/channelId": channel_id,
                                    "body/messageBody": (
                                        "<p><strong>@{items('Apply_to_each_post')?['title']}</strong></p>"
                                        "<p>@{items('Apply_to_each_post')?['message']}</p>"
                                    ),
                                },
                            },
                            "runAfter": {},
                        },
                        "Append_and_update_sent_log": {
                            "type": "AppendToArrayVariable",
                            "inputs": {
                                "name": "SentPostIds",
                                "value": "@items('Apply_to_each_post')?['post_id']",
                            },
                            "runAfter": {"Post_message_in_Teams": ["Succeeded"]},
                        },
                        "Persist_sent_log_OneDrive": {
                            "type": "OpenApiConnection",
                            "inputs": {
                                "host": {
                                    "connectionName": "shared_onedriveforbusiness",
                                    "operationId": "CreateFile",
                                    "apiId": "/providers/Microsoft.PowerApps/apis/shared_onedriveforbusiness",
                                },
                                "parameters": {
                                    "folderPath": str(Path(sent_log_path).parent).replace("\\", "/"),
                                    "name": Path(sent_log_path).name,
                                    "body": "@string(variables('SentPostIds'))",
                                },
                            },
                            "runAfter": {"Append_and_update_sent_log": ["Succeeded"]},
                        },
                    },
                    "else": {"actions": {}},
                    "runAfter": {},
                }
            },
        },
    }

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
                "actions": actions,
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


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Build an importable Power Automate ZIP package with idempotent Teams scheduling."
    )
    parser.add_argument(
        "--schedule",
        type=Path,
        default=DEFAULT_SCHEDULE,
        help="Path to the scheduled posts JSON file.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_OUT_ZIP,
        help="Output ZIP path for the generated Power Automate package.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    schedule = load_schedule(args.schedule)

    flow_id = str(uuid.uuid4())
    od_conn = os.environ.get("PA_ONEDRIVE_CONN_NAME", "REPLACE_WITH_ONEDRIVE_CONN_ID")
    teams_conn = os.environ.get("PA_TEAMS_CONN_NAME", "REPLACE_WITH_TEAMS_CONN_ID")
    team_id = os.environ.get("PA_TEAM_ID", "REPLACE_WITH_TEAM_ID")
    channel_id = os.environ.get("PA_CHANNEL_ID", "REPLACE_WITH_CHANNEL_ID")
    sent_log_path = os.environ.get("PA_SENT_LOG_PATH", "/Automation/sent_log.json")

    definition = build_flow_definition(
        flow_id=flow_id,
        schedule=schedule,
        od_conn_name=od_conn,
        teams_conn_name=teams_conn,
        team_id=team_id,
        channel_id=channel_id,
        sent_log_path=sent_log_path,
    )
    with zipfile.ZipFile(args.output, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            f"Microsoft.Flow/flows/{flow_id}/definition.json",
            json.dumps(definition, indent=2),
        )
    print(f"Built Power Automate package with {len(schedule)} scheduled posts at {args.output}")


if __name__ == "__main__":
    main()
