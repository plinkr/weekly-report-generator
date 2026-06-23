#!/usr/bin/env python3
"""
gmail_sender.py - Sends the report via email using the Gmail API with OAuth2.

First execution:
    The browser will open to authorize your Google Workspace account.
    The token will be saved in token.json for all subsequent executions.
    The refresh token does not expire, so you do not need to re-authorize.

Subsequent executions (cron):
    Reads token.json, refreshes it automatically if needed, and sends the email.
    No human intervention required.

Prerequisites:
    1. In the Google Cloud Console, create a project and enable the "Gmail API".
    2. Under "Credentials", create an "OAuth 2.0 Client ID" of type "Desktop app".
    3. Download the JSON and save it as credentials.json (same folder).
    4. The first time, run the script with --send; the browser will open.


"""

import base64
import re
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

# Minimum scopes required: send email and view profile
SCOPES = [
    "https://www.googleapis.com/auth/gmail.send",
    "https://www.googleapis.com/auth/gmail.metadata"
]


def _get_credentials(credentials_file: str, token_file: str) -> Credentials:
    """
    Obtains valid OAuth2 credentials.
    - If token.json exists and is valid, uses it directly.
    - If expired, refreshes it automatically.
    - If it does not exist, launches the authorization flow in the browser.
    """
    creds = None

    if Path(token_file).exists():
        creds = Credentials.from_authorized_user_file(token_file, SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            print("Refreshing access token...")
            creds.refresh(Request())
        else:
            print("First-time authentication: opening browser...")
            if not Path(credentials_file).exists():
                raise FileNotFoundError(
                    f"Could not find '{credentials_file}'.\n"
                    "Please download it from the Google Cloud Console:\n"
                    "  1. Go to: APIs & Services -> Credentials\n"
                    "  2. Click 'Create Credentials' -> 'OAuth client ID'\n"
                    "  3. Application type: Select 'Desktop app'\n"
                    "  4. Name: Enter a name below the type selection (e.g., 'Weekly Report Generator')\n"
                    "  5. Click 'Create'\n"
                    f"  6. In the confirmation dialog, click 'Download JSON' and save it here as '{credentials_file}'"
                )
            flow = InstalledAppFlow.from_client_secrets_file(credentials_file, SCOPES)
            creds = flow.run_local_server(port=0)

        with open(token_file, "w") as f:
            f.write(creds.to_json())
        print(f"  Token saved to '{token_file}'")

    return creds


def _build_message(
        sender: str,
        to: str,
        subject: str,
        body: str,
        attachment: str,
) -> dict:
    """
    Builds the MIME message with the .docx attachment and encodes it in base64.
    """
    if isinstance(to, list):
        to_str = ", ".join(to)
    else:
        emails = [email.strip() for email in re.split(r'[,\s;]+', to) if email.strip()]
        to_str = ", ".join(emails)

    msg = MIMEMultipart()
    msg["From"] = sender
    msg["To"] = to_str
    msg["Subject"] = subject

    msg.attach(MIMEText(body, "plain", "utf-8"))

    attachment_path = Path(attachment)
    if not attachment_path.exists():
        raise FileNotFoundError(f"Attachment not found: {attachment}")

    with open(attachment_path, "rb") as f:
        part = MIMEApplication(
            f.read(),
            Name=attachment_path.name,
        )
    part["Content-Disposition"] = f'attachment; filename="{attachment_path.name}"'
    msg.attach(part)

    raw = base64.urlsafe_b64encode(msg.as_bytes()).decode()
    return {"raw": raw}


def send_email(
        to: str,
        subject: str,
        body: str,
        attachment: str,
        credentials: str = "credentials.json",
        token_file: str = "token.json",
        sender: str = None,
):
    """
    Sends the weekly report via email.

    Args:
        to:          Recipient's email address(es). Can be a list, or a string
                     of addresses separated by commas, semicolons, or spaces.
        subject:     Email subject
        body:        Email body (plain text)
        attachment:  Path to the attached .docx file
        credentials: Path to credentials.json (OAuth client secret)
        token_file:  Path to token.json (persists across runs)
        sender:      Sender (if None, uses the authenticated user: "me")
    """
    creds = _get_credentials(credentials, token_file)
    service = build("gmail", "v1", credentials=creds)

    if sender is None:
        profile = service.users().getProfile(userId="me").execute()
        sender = profile.get("emailAddress", "me")

    # If sender is just an email (doesn't have name formatted with <...>), try to get the display name from settings
    if isinstance(sender, str) and "@" in sender and "<" not in sender:
        email_addr = sender.strip()
        display_name = None
        try:
            send_as_settings = service.users().settings().sendAs().list(userId="me").execute()
            send_as_list = send_as_settings.get("sendAs", [])
            for alias in send_as_list:
                if alias.get("sendAsEmail") == email_addr:
                    display_name = alias.get("displayName")
                    break
            if not display_name and send_as_list:
                for alias in send_as_list:
                    if alias.get("isDefault"):
                        display_name = alias.get("displayName")
                        break
        except Exception:
            pass

        if not display_name:
            # Try to generate a display name from the email prefix (e.g. aliet.exposito@proton.me -> Aliet Exposito)
            prefix = email_addr.split("@")[0]
            name_parts = re.split(r'[-._+]+', prefix)
            display_name = " ".join(part.capitalize() for part in name_parts if part)

        if display_name:
            sender = f'"{display_name}" <{email_addr}>'

    print(f"  Sending from: {sender}")

    message = _build_message(sender, to, subject, body, attachment)

    try:
        sent = service.users().messages().send(
            userId="me",
            body=message,
        ).execute()
        print(f"  Message sent. ID: {sent['id']}")
    except HttpError as err:
        raise RuntimeError(f"Error sending email: {err}") from err


def setup_auth(credentials: str = "credentials.json", token_file: str = "token.json"):
    """
    Runs only the authentication flow and saves the token.
    Useful for running manually the first time before configuring cron.

    Usage:
        python gmail_sender.py --setup
    """
    print("Starting OAuth2 authentication flow with Google...")
    creds = _get_credentials(credentials, token_file)
    service = build("gmail", "v1", credentials=creds)
    profile = service.users().getProfile(userId="me").execute()
    print(f"Successful authentication as: {profile.get('emailAddress')}")
    print(f"    Token saved to: {token_file}")
    print("\nYou can now configure the cron job without manual interaction.")


if __name__ == "__main__":
    import argparse
    import sys

    p = argparse.ArgumentParser(description="Gmail OAuth2 Authentication")
    p.add_argument("--setup", action="store_true", help="Only authenticate and save token")
    p.add_argument("--credentials", default="credentials.json")
    p.add_argument("--token", default="token.json")
    args = p.parse_args()

    if args.setup:
        try:
            setup_auth(args.credentials, args.token)
        except FileNotFoundError as e:
            print(f"Error: {e}", file=sys.stderr)
            sys.exit(1)
        except Exception as e:
            print(f"Error during authentication flow: {e}", file=sys.stderr)
            sys.exit(1)
    else:
        print("Usage: python gmail_sender.py --setup")
        print("Or import send_email() from weekly_report.py")
