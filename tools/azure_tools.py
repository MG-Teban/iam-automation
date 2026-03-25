"""
Tools for interacting with the Microsoft Graph API (Azure AD + M365).
Each function represents an atomic action the agent can execute.
"""

import os
import unicodedata
import requests
import msal
from typing import Optional


# ─── Authentication ───────────────────────────────────────────────────────────

def _get_token() -> str:
    """Obtains an access token for Microsoft Graph using app credentials."""
    tenant_id = os.environ["AZURE_TENANT_ID"]
    client_id = os.environ["AZURE_CLIENT_ID"]
    client_secret = os.environ["AZURE_CLIENT_SECRET"]

    app = msal.ConfidentialClientApplication(
        client_id=client_id,
        client_credential=client_secret,
        authority=f"https://login.microsoftonline.com/{tenant_id}",
    )

    result = app.acquire_token_for_client(
        scopes=["https://graph.microsoft.com/.default"]
    )

    if "access_token" not in result:
        raise RuntimeError(
            f"Failed to obtain token: {result.get('error_description', 'unknown error')}"
        )

    return result["access_token"]


def _headers() -> dict:
    """Returns headers with the authorization token."""
    return {
        "Authorization": f"Bearer {_get_token()}",
        "Content-Type": "application/json",
    }


GRAPH_URL = "https://graph.microsoft.com/v1.0"


# ─── Utilities ────────────────────────────────────────────────────────────────

def _normalize_text(text: str) -> str:
    """Removes accents and special characters to generate valid email addresses."""
    normalized = unicodedata.normalize("NFD", text)
    return "".join(c for c in normalized if unicodedata.category(c) != "Mn")


def generate_email(first_name: str, last_name: str) -> str:
    """
    Generates the corporate email using the format:
    first_letter_of_first_name.last_name@domain.com
    Example: John Smith → j.smith@company.com
    """
    domain = os.environ["CORPORATE_DOMAIN"]
    first_letter = _normalize_text(first_name[0]).lower()
    clean_last_name = _normalize_text(last_name).lower().replace(" ", "")
    return f"{first_letter}.{clean_last_name}@{domain}"


# ─── Users ────────────────────────────────────────────────────────────────────

def create_user(
    first_name: str,
    last_name: str,
    email: str,
    job_title: str,
    department: str,
) -> dict:
    """
    Creates a new user in Azure AD with a temporary password.
    Returns the created user object including their ID.
    """
    display_name = f"{first_name} {last_name}"
    mail_nickname = email.split("@")[0]

    payload = {
        "accountEnabled": True,
        "displayName": display_name,
        "givenName": first_name,
        "surname": last_name,
        "mailNickname": mail_nickname,
        "userPrincipalName": email,
        "jobTitle": job_title,
        "department": department,
        "passwordProfile": {
            # Temporary password — user must change it on first sign-in
            "forceChangePasswordNextSignIn": True,
            "password": "Temporal@2024!",
        },
    }

    response = requests.post(
        f"{GRAPH_URL}/users",
        headers=_headers(),
        json=payload,
    )
    response.raise_for_status()
    return response.json()


def disable_user(email: str) -> dict:
    """
    Disables a user account in Azure AD.
    Returns confirmation of the operation.
    """
    user = get_user(email)
    user_id = user["id"]

    response = requests.patch(
        f"{GRAPH_URL}/users/{user_id}",
        headers=_headers(),
        json={"accountEnabled": False},
    )
    response.raise_for_status()
    return {"status": "disabled", "user": email, "id": user_id}


def get_user(email: str) -> dict:
    """Retrieves user data by email (userPrincipalName)."""
    response = requests.get(
        f"{GRAPH_URL}/users/{email}",
        headers=_headers(),
    )
    response.raise_for_status()
    return response.json()


def revoke_sessions(email: str) -> dict:
    """
    Revokes all active session tokens for the user.
    The user will be signed out from all devices.
    """
    user = get_user(email)
    user_id = user["id"]

    response = requests.post(
        f"{GRAPH_URL}/users/{user_id}/revokeSignInSessions",
        headers=_headers(),
    )
    response.raise_for_status()
    return {"status": "sessions_revoked", "user": email}


# ─── Groups ───────────────────────────────────────────────────────────────────

def check_group(group_name: str) -> Optional[dict]:
    """
    Checks if a group exists by name.
    Returns the group if it exists, None otherwise.
    """
    response = requests.get(
        f"{GRAPH_URL}/groups",
        headers=_headers(),
        params={"$filter": f"displayName eq '{group_name}'", "$select": "id,displayName"},
    )
    response.raise_for_status()
    groups = response.json().get("value", [])
    return groups[0] if groups else None


def create_group(group_name: str, description: str = "") -> dict:
    """
    Creates a new security group in Azure AD.
    Used when the employee's department does not have an existing group.
    """
    payload = {
        "displayName": group_name,
        "description": description or f"Group for department {group_name}",
        "mailEnabled": False,
        "mailNickname": _normalize_text(group_name).lower().replace(" ", "-"),
        "securityEnabled": True,
    }

    response = requests.post(
        f"{GRAPH_URL}/groups",
        headers=_headers(),
        json=payload,
    )
    response.raise_for_status()
    return response.json()


def assign_group(user_id: str, group_id: str) -> dict:
    """Adds a user as a member of an Azure AD group."""
    payload = {
        "@odata.id": f"{GRAPH_URL}/directoryObjects/{user_id}"
    }

    response = requests.post(
        f"{GRAPH_URL}/groups/{group_id}/members/$ref",
        headers=_headers(),
        json=payload,
    )
    response.raise_for_status()
    return {"status": "user_added_to_group", "user_id": user_id, "group_id": group_id}


# ─── M365 Licenses ────────────────────────────────────────────────────────────

def get_basic_license_sku() -> str:
    """
    Retrieves the SKU ID for the Microsoft 365 Business Basic license
    available in the tenant.
    """
    response = requests.get(
        f"{GRAPH_URL}/subscribedSkus",
        headers=_headers(),
    )
    response.raise_for_status()

    skus = response.json().get("value", [])

    # Look for known M365 Business Basic SKU part numbers
    for sku in skus:
        part_number = sku.get("skuPartNumber", "").upper()
        if any(name in part_number for name in ["SMB_BUSINESS", "O365_BUSINESS", "M365_BUSINESS_BASIC"]):
            return sku["skuId"]
        if sku.get("skuPartNumber") in ["O365_BUSINESS_ESSENTIALS", "SMB_BUSINESS", "O365_BUSINESS_PREMIUM"]:
            return sku["skuId"]

    # Fallback: return the first SKU with available units
    for sku in skus:
        if sku.get("prepaidUnits", {}).get("enabled", 0) > sku.get("consumedUnits", 0):
            return sku["skuId"]

    raise RuntimeError("No available M365 license found in the tenant.")


def assign_license(user_id: str) -> dict:
    """
    Assigns the Microsoft 365 Business Basic license to the user.
    Includes: Exchange Online, Teams, and basic Office apps.
    """
    sku_id = get_basic_license_sku()

    payload = {
        "addLicenses": [{"skuId": sku_id}],
        "removeLicenses": [],
    }

    response = requests.post(
        f"{GRAPH_URL}/users/{user_id}/assignLicense",
        headers=_headers(),
        json=payload,
    )
    response.raise_for_status()
    return {"status": "license_assigned", "user_id": user_id, "sku_id": sku_id}


def remove_licenses(email: str) -> dict:
    """
    Removes all M365 licenses assigned to the user.
    Used during the offboarding process.
    """
    user = get_user(email)
    user_id = user["id"]

    # Retrieve current licenses for the user
    license_response = requests.get(
        f"{GRAPH_URL}/users/{user_id}/licenseDetails",
        headers=_headers(),
    )
    license_response.raise_for_status()
    licenses = license_response.json().get("value", [])

    if not licenses:
        return {"status": "no_licenses", "user": email}

    sku_ids = [lic["skuId"] for lic in licenses]

    payload = {
        "addLicenses": [],
        "removeLicenses": sku_ids,
    }

    response = requests.post(
        f"{GRAPH_URL}/users/{user_id}/assignLicense",
        headers=_headers(),
        json=payload,
    )
    response.raise_for_status()
    return {"status": "licenses_removed", "user": email, "removed_skus": sku_ids}


# ─── Email notifications ──────────────────────────────────────────────────────

def send_email(recipient: str, subject: str, html_body: str) -> dict:
    """
    Sends an email using the Microsoft Graph API (Mail.Send permission).
    The sender is the administrator configured in ADMIN_EMAIL.
    """
    admin_email = os.environ["ADMIN_EMAIL"]

    payload = {
        "message": {
            "subject": subject,
            "body": {
                "contentType": "HTML",
                "content": html_body,
            },
            "toRecipients": [
                {"emailAddress": {"address": recipient}}
            ],
        },
        "saveToSentItems": True,
    }

    response = requests.post(
        f"{GRAPH_URL}/users/{admin_email}/sendMail",
        headers=_headers(),
        json=payload,
    )
    response.raise_for_status()
    return {"status": "email_sent", "recipient": recipient, "subject": subject}


def send_welcome_email(first_name: str, corporate_email: str, department: str, job_title: str) -> dict:
    """Sends a welcome email to the new employee with their account credentials."""
    subject = f"Welcome to the team, {first_name}!"
    body = f"""
    <h2>Welcome, {first_name}!</h2>
    <p>Your corporate account has been successfully created.</p>
    <table>
        <tr><td><b>Email:</b></td><td>{corporate_email}</td></tr>
        <tr><td><b>Department:</b></td><td>{department}</td></tr>
        <tr><td><b>Job Title:</b></td><td>{job_title}</td></tr>
        <tr><td><b>Temporary Password:</b></td><td>Temporal@2024!</td></tr>
    </table>
    <p>For security reasons, you will be required to change your password on first sign-in.</p>
    <p>Sign in at: <a href="https://portal.office.com">portal.office.com</a></p>
    <br>
    <p><i>This message was automatically generated by the IAM system.</i></p>
    """
    return send_email(corporate_email, subject, body)


def send_offboarding_notification(user_email: str, full_name: str) -> dict:
    """Notifies the administrator that the offboarding process has been completed."""
    admin_email = os.environ["ADMIN_EMAIL"]
    subject = f"Offboarding completed: {full_name}"
    body = f"""
    <h2>Offboarding process completed</h2>
    <p>The following user has been deprovisioned from the system:</p>
    <table>
        <tr><td><b>Name:</b></td><td>{full_name}</td></tr>
        <tr><td><b>Email:</b></td><td>{user_email}</td></tr>
    </table>
    <p>Actions performed:</p>
    <ul>
        <li>✅ Account disabled in Azure AD</li>
        <li>✅ Active sessions revoked</li>
        <li>✅ M365 licenses removed</li>
    </ul>
    <br>
    <p><i>This message was automatically generated by the IAM system.</i></p>
    """
    return send_email(admin_email, subject, body)
