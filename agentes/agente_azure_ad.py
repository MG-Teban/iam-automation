"""
IAM Agent for Azure AD + M365.
Processes a CSV file and executes onboarding/offboarding flows
using Claude as the reasoning engine and Microsoft Graph API tools.

Usage:
    python agents/azure_ad_agent.py --csv employees.csv
    python agents/azure_ad_agent.py --csv employees.csv --setup  # Force reconfiguration
"""

import os
import sys
import csv
import json
import argparse
import logging
from pathlib import Path
from typing import Any

import anthropic
from dotenv import load_dotenv, set_key

# Ensure the project root is in the Python path
sys.path.insert(0, str(Path(__file__).parent.parent))

from tools.azure_tools import (
    generate_email,
    create_user,
    disable_user,
    revoke_sessions,
    check_group,
    create_group,
    assign_group,
    assign_license,
    remove_licenses,
    send_welcome_email,
    send_offboarding_notification,
    get_user,
)

# ─── Logging ──────────────────────────────────────────────────────────────────

# Save logs to /app/data if running in Docker, otherwise in the project root
LOG_DIR = Path("/app/data") if Path("/app/data").exists() else Path(__file__).parent.parent
LOG_FILE = LOG_DIR / "iam_azure.log"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(str(LOG_FILE), encoding="utf-8"),
    ],
)
logger = logging.getLogger(__name__)

# ─── .env file path ───────────────────────────────────────────────────────────

ENV_PATH = Path(__file__).parent.parent / ".env"


# ─── Interactive setup ────────────────────────────────────────────────────────

def run_setup() -> None:
    """
    Interactively prompts the user for required credentials
    and saves them to the project's .env file.
    """
    print("\n" + "═" * 55)
    print("  ⚙️   Initial Setup — Azure AD IAM Agent")
    print("═" * 55)
    print("Please provide the following values to connect to your Azure tenant.")
    print("They will be saved in the .env file (never pushed to Git).\n")

    fields = [
        ("AZURE_TENANT_ID",     "Azure Tenant ID"),
        ("AZURE_CLIENT_ID",     "Azure Client ID (App Registration)"),
        ("AZURE_CLIENT_SECRET", "Azure Client Secret"),
        ("CORPORATE_DOMAIN",    "Corporate domain (e.g. company.com)"),
        ("ADMIN_EMAIL",         "Administrator email for notifications"),
        ("ANTHROPIC_API_KEY",   "Anthropic API Key (Claude)"),
    ]

    # Create .env if it does not exist
    ENV_PATH.touch(exist_ok=True)

    for key, label in fields:
        value = input(f"  {label}: ").strip()
        if value:
            set_key(str(ENV_PATH), key, value)

    print("\n✅ Configuration saved to .env\n")


def check_configuration() -> bool:
    """Verifies that all required environment variables are set."""
    required = [
        "AZURE_TENANT_ID",
        "AZURE_CLIENT_ID",
        "AZURE_CLIENT_SECRET",
        "CORPORATE_DOMAIN",
        "ADMIN_EMAIL",
        "ANTHROPIC_API_KEY",
    ]
    missing = [v for v in required if not os.environ.get(v)]
    if missing:
        logger.warning(f"Missing variables in .env: {', '.join(missing)}")
        return False
    return True


# ─── Tool definitions for Claude ──────────────────────────────────────────────

TOOLS: list[dict] = [
    {
        "name": "generate_email",
        "description": "Generates the corporate email for a new employee using the format: first_letter_of_first_name.last_name@domain.com",
        "input_schema": {
            "type": "object",
            "properties": {
                "first_name": {"type": "string", "description": "Employee's first name"},
                "last_name":  {"type": "string", "description": "Employee's last name"},
            },
            "required": ["first_name", "last_name"],
        },
    },
    {
        "name": "create_user",
        "description": "Creates a new user in Azure AD with a temporary password",
        "input_schema": {
            "type": "object",
            "properties": {
                "first_name":  {"type": "string"},
                "last_name":   {"type": "string"},
                "email":       {"type": "string"},
                "job_title":   {"type": "string"},
                "department":  {"type": "string"},
            },
            "required": ["first_name", "last_name", "email", "job_title", "department"],
        },
    },
    {
        "name": "disable_user",
        "description": "Disables a user account in Azure AD",
        "input_schema": {
            "type": "object",
            "properties": {
                "email": {"type": "string", "description": "User's corporate email"},
            },
            "required": ["email"],
        },
    },
    {
        "name": "revoke_sessions",
        "description": "Revokes all active session tokens for the user",
        "input_schema": {
            "type": "object",
            "properties": {
                "email": {"type": "string"},
            },
            "required": ["email"],
        },
    },
    {
        "name": "check_group",
        "description": "Checks if an Azure AD group exists by name. Returns the group or null.",
        "input_schema": {
            "type": "object",
            "properties": {
                "group_name": {"type": "string"},
            },
            "required": ["group_name"],
        },
    },
    {
        "name": "create_group",
        "description": "Creates a new security group in Azure AD for a department",
        "input_schema": {
            "type": "object",
            "properties": {
                "group_name":  {"type": "string"},
                "description": {"type": "string"},
            },
            "required": ["group_name"],
        },
    },
    {
        "name": "assign_group",
        "description": "Adds a user to an Azure AD group",
        "input_schema": {
            "type": "object",
            "properties": {
                "user_id":  {"type": "string", "description": "User ID in Azure AD"},
                "group_id": {"type": "string", "description": "Group ID in Azure AD"},
            },
            "required": ["user_id", "group_id"],
        },
    },
    {
        "name": "assign_license",
        "description": "Assigns the Microsoft 365 Business Basic license to the user (includes email, Teams, and Office)",
        "input_schema": {
            "type": "object",
            "properties": {
                "user_id": {"type": "string"},
            },
            "required": ["user_id"],
        },
    },
    {
        "name": "remove_licenses",
        "description": "Removes all M365 licenses assigned to the user (used during offboarding)",
        "input_schema": {
            "type": "object",
            "properties": {
                "email": {"type": "string"},
            },
            "required": ["email"],
        },
    },
    {
        "name": "send_welcome_email",
        "description": "Sends a welcome email to the new employee with their account credentials",
        "input_schema": {
            "type": "object",
            "properties": {
                "first_name":       {"type": "string"},
                "corporate_email":  {"type": "string"},
                "department":       {"type": "string"},
                "job_title":        {"type": "string"},
            },
            "required": ["first_name", "corporate_email", "department", "job_title"],
        },
    },
    {
        "name": "send_offboarding_notification",
        "description": "Notifies the administrator that the offboarding process has been completed",
        "input_schema": {
            "type": "object",
            "properties": {
                "user_email": {"type": "string"},
                "full_name":  {"type": "string"},
            },
            "required": ["user_email", "full_name"],
        },
    },
]

# ─── Tool name → Python function mapping ──────────────────────────────────────

TOOL_MAP: dict[str, Any] = {
    "generate_email":               generate_email,
    "create_user":                  create_user,
    "disable_user":                 disable_user,
    "revoke_sessions":              revoke_sessions,
    "check_group":                  check_group,
    "create_group":                 create_group,
    "assign_group":                 assign_group,
    "assign_license":               assign_license,
    "remove_licenses":              remove_licenses,
    "send_welcome_email":           send_welcome_email,
    "send_offboarding_notification": send_offboarding_notification,
}


# ─── Tool executor ────────────────────────────────────────────────────────────

def execute_tool(name: str, params: dict) -> str:
    """Executes a tool and returns the result as a JSON string."""
    if name not in TOOL_MAP:
        return json.dumps({"error": f"Tool '{name}' not found"})

    try:
        logger.info(f"Executing tool: {name} | params: {params}")
        result = TOOL_MAP[name](**params)
        logger.info(f"Tool {name} completed: {result}")
        return json.dumps(result, ensure_ascii=False, default=str)
    except Exception as e:
        error_msg = f"Error in tool '{name}': {str(e)}"
        logger.error(error_msg)
        return json.dumps({"error": error_msg})


# ─── Agent loop ───────────────────────────────────────────────────────────────

def run_agent(prompt: str) -> str:
    """
    Runs the Claude agent loop with Azure AD tools.
    Continues iterating until Claude returns a final response without tool_use.
    """
    client = anthropic.Anthropic(api_key=os.environ["ANTHROPIC_API_KEY"])

    messages = [{"role": "user", "content": prompt}]

    system_prompt = """You are an IAM agent specialized in Azure AD and Microsoft 365.
Your task is to execute user onboarding and offboarding processes using the available Microsoft Graph API tools.

Rules:
- Onboarding: ALWAYS generate the email first, then create the user, check/create the group, assign the group, assign the license, and send the welcome email.
- Offboarding: ALWAYS disable the user, revoke sessions, remove licenses, and notify the administrator.
- If a group does not exist, create it before assigning the user.
- Report each step clearly.
- If an error occurs in any step, report it and continue with the remaining steps."""

    while True:
        response = client.messages.create(
            model="claude-sonnet-4-6",
            max_tokens=4096,
            system=system_prompt,
            tools=TOOLS,
            messages=messages,
        )

        # Append assistant response to history
        messages.append({"role": "assistant", "content": response.content})

        # If no tool_use, the agent has finished
        if response.stop_reason == "end_turn":
            final_text = next(
                (b.text for b in response.content if hasattr(b, "text")), ""
            )
            return final_text

        # Process tool_use blocks
        tool_results = []
        for block in response.content:
            if block.type == "tool_use":
                result = execute_tool(block.name, block.input)
                tool_results.append({
                    "type": "tool_result",
                    "tool_use_id": block.id,
                    "content": result,
                })

        # Append tool results and continue the loop
        messages.append({"role": "user", "content": tool_results})


# ─── CSV processing ───────────────────────────────────────────────────────────

REQUIRED_COLUMNS = {"first_name", "last_name", "email", "department", "job_title", "start_date", "type"}


def validate_row(row: dict, row_number: int) -> list[str]:
    """Validates a CSV row and returns a list of errors found."""
    errors = []

    missing = REQUIRED_COLUMNS - set(row.keys())
    if missing:
        errors.append(f"Row {row_number}: missing columns: {missing}")
        return errors

    row_type = row.get("type", "").lower().strip()
    if row_type not in ("onboarding", "offboarding"):
        errors.append(f"Row {row_number}: 'type' must be 'onboarding' or 'offboarding', got: '{row_type}'")

    if row_type == "offboarding" and not row.get("email", "").strip():
        errors.append(f"Row {row_number}: 'email' is required for offboarding")

    return errors


def process_csv(csv_path: str) -> None:
    """Reads the CSV file and runs the agent for each employee."""
    path = Path(csv_path)
    if not path.exists():
        logger.error(f"CSV file not found: {csv_path}")
        sys.exit(1)

    with open(path, newline="", encoding="utf-8") as file:
        reader = csv.DictReader(file)
        rows = list(reader)

    if not rows:
        logger.warning("The CSV file is empty.")
        return

    # Validate header columns
    missing_headers = REQUIRED_COLUMNS - set(rows[0].keys())
    if missing_headers:
        logger.error(f"CSV is missing required columns: {missing_headers}")
        sys.exit(1)

    logger.info(f"Processing {len(rows)} employee(s) from {csv_path}")
    print(f"\n📋 Processing {len(rows)} employee(s)...\n")

    for i, row in enumerate(rows, start=2):
        full_name = f"{row.get('first_name', '')} {row.get('last_name', '')}".strip()
        row_type = row.get("type", "").lower().strip()

        # Validate row
        errors = validate_row(row, i)
        if errors:
            for error in errors:
                logger.error(error)
            print(f"  ❌ Row {i} ({full_name}): validation errors, skipping.")
            continue

        print(f"  ▶ [{row_type.upper()}] {full_name} — Department: {row['department']}")
        logger.info(f"Starting {row_type} for: {full_name}")

        # Build the prompt for the agent
        prompt = f"""
Process the following employee:

- First name: {row['first_name']}
- Last name: {row['last_name']}
- Email (offboarding only): {row.get('email', 'N/A')}
- Department: {row['department']}
- Job title: {row['job_title']}
- Start date: {row['start_date']}
- Process type: {row_type}

Execute the complete {row_type} flow for this employee.
"""

        result = run_agent(prompt)
        print(f"  ✅ Completed: {full_name}\n")
        logger.info(f"Result for {full_name}:\n{result}")

    print("═" * 55)
    print("  Processing complete. See iam_azure.log for details.")
    print("═" * 55 + "\n")


# ─── Entry point ──────────────────────────────────────────────────────────────

def main() -> None:
    parser = argparse.ArgumentParser(
        description="IAM Agent for Azure AD — Onboarding/Offboarding from CSV"
    )
    parser.add_argument(
        "--csv",
        required=True,
        help="Path to the CSV file with employees to process",
    )
    parser.add_argument(
        "--setup",
        action="store_true",
        help="Force the setup wizard even if a .env file already exists",
    )
    args = parser.parse_args()

    # Load .env if it exists
    load_dotenv(str(ENV_PATH))

    # Run setup if first time or forced with --setup
    if args.setup or not check_configuration():
        run_setup()
        load_dotenv(str(ENV_PATH), override=True)

    # Final configuration check
    if not check_configuration():
        logger.error("Incomplete configuration. Run with --setup to configure.")
        sys.exit(1)

    # Process the CSV
    process_csv(args.csv)


if __name__ == "__main__":
    main()
