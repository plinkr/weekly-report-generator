#!/usr/bin/env python3
"""
weekly_report.py - Generates a weekly report based on git history. The repo must use conventional commits.

Usage:
    python weekly_report.py \
        --repo /path/to/repo \
        --branch-origen develop \
        --branch-destino main \
        --commit-base abc1234 \
        [--week-start 2026-06-15]   # optional; if omitted, uses the current week (Mon-Sun)
        [--output report.docx]      # if omitted, uses `reports/informe_semana_YYYYMMDD.docx`
        [--send]                    # sends email upon completion and saves state
        [--dry-run]                 # generates the docx, but does NOT send email and does NOT save state (preview mode)
"""

import argparse
import json
import shutil
import sys
from datetime import date, timedelta
from pathlib import Path

from docx_builder import build_docx
from git_changelog import build_daily_data
from gmail_sender import send_email

STATE_FILE = Path(__file__).parent / ".weekly_report_state.json"


def load_state() -> dict:
    if not STATE_FILE.exists():
        try:
            with open(STATE_FILE, "w", encoding="utf-8") as f:
                json.dump({}, f, indent=2)
        except Exception:
            pass
        return {}

    try:
        if STATE_FILE.stat().st_size == 0:
            return {}
        with open(STATE_FILE, "r", encoding="utf-8") as f:
            content = f.read()
            if not content.strip():
                return {}
            return json.loads(content)
    except Exception as e:
        print(f"Error loading state file {STATE_FILE}: {e}")
    return {}


def save_state(repo_path: str, branch_origen: str, commit_hash: str):
    state = load_state()
    abs_repo_path = str(Path(repo_path).resolve())
    key = f"{abs_repo_path}::{branch_origen}"
    state[key] = commit_hash
    try:
        with open(STATE_FILE, "w", encoding="utf-8") as f:
            json.dump(state, f, indent=2, ensure_ascii=False)
        print(f"State saved: {branch_origen} @ {commit_hash[:8]} for {abs_repo_path}")
    except Exception as e:
        print(f"Error saving state file {STATE_FILE}: {e}")


def get_stored_commit(repo_path: str, branch_origen: str) -> str:
    state = load_state()
    abs_repo_path = str(Path(repo_path).resolve())
    key = f"{abs_repo_path}::{branch_origen}"
    return state.get(key)


def get_branch_head_commit(repo_path: str, branch: str) -> str:
    from git_changelog import _git, _resolve_branch
    resolved = _resolve_branch(repo_path, branch)
    return _git(["rev-parse", resolved], repo_path)


def resolve_to_full_sha(repo_path: str, commit: str) -> str:
    from git_changelog import _git
    try:
        return _git(["rev-parse", commit], repo_path)
    except Exception:
        return commit


def get_commit_range_dates(repo_path: str, commit_base: str, branch: str) -> tuple[date, date] | tuple[None, None]:
    from git_changelog import _git, _resolve_branch
    resolved = _resolve_branch(repo_path, branch)
    try:
        out = _git(
            ["log", f"{commit_base}..{resolved}", "--pretty=format:%ad", "--date=format:%Y-%m-%d"],
            repo_path
        )
    except Exception:
        return None, None
    dates = []
    for line in out.splitlines():
        line = line.strip()
        if line:
            try:
                dates.append(date.fromisoformat(line))
            except ValueError:
                pass
    if not dates:
        return None, None
    return min(dates), max(dates)


def monday_of_current_week() -> date:
    today = date.today()
    return today - timedelta(days=today.weekday())


def parse_args():
    p = argparse.ArgumentParser(
        description="Generates and sends a weekly development .docx report from a git repo that uses conventional commits.")
    p.add_argument("--repo", required=True, help="Path to the git repository")
    p.add_argument("--branch-origen", default="develop", help="Working branch (default: develop)")
    p.add_argument("--branch-destino", default="main", help="Production branch (default: main)")
    p.add_argument("--commit-base", default=None,
                   help="Base commit hash for git-cliff (optional if previous state exists)")
    p.add_argument("--cliff-bin", default=None,
                   help="Path to git-cliff binary (default: searches in PATH)")
    p.add_argument("--week-start", default=None, help="Start date of the week YYYY-MM-DD (default: current Monday)")
    p.add_argument("--locale", default=None, help="Locale for date formatting (e.g., es_ES.UTF-8, en_US.UTF-8)")
    p.add_argument("--date-format", default="%d/%m/%Y", help="Date format to use in report (default: %%d/%%m/%%Y)")
    p.add_argument("--output", default=None,
                   help="Output path for the .docx file (default: reports/informe_semana_YYYYMMDD.docx)")
    group = p.add_mutually_exclusive_group()
    group.add_argument("--send", action="store_true", help="Sends the email after generating the docx")
    group.add_argument("--dry-run", action="store_true",
                       help="Generates the docx without sending email and without saving state (preview/test mode)")
    p.add_argument("--to", default=None,
                   help="Email recipient(s). Can be multiple addresses separated by commas, semicolons, or spaces (e.g., aliet.exposito@proton.me).")
    p.add_argument("--from-email", default=None, help="Email sender (e.g., plinkr.coder@gmail.com)")
    p.add_argument("--sender-name", default=None, help="Sender display name")
    p.add_argument("--credentials", default="credentials.json", help="Path to Google OAuth credentials.json")
    p.add_argument("--token", default="token.json", help="Path to token.json (created on first login)")
    args = p.parse_args()
    if args.send:
        if not args.to:
            p.error("the following arguments are required when using --send: --to")
        if not args.from_email:
            p.error("the following arguments are required when using --send: --from-email")
    return args


def main():
    args = parse_args()

    # Resolve cliff_bin first to exit early if it is not found
    cliff_bin = (
            args.cliff_bin
            or shutil.which("git-cliff")
    )
    if not cliff_bin:
        print(
            "Error: git-cliff binary not found in PATH. Please install git-cliff or provide its path using --cliff-bin.",
            file=sys.stderr)
        sys.exit(1)

    # Determine commit_base and current_head
    try:
        current_head_commit = get_branch_head_commit(args.repo, args.branch_origen)
    except Exception as e:
        print(f"Error obtaining the HEAD of branch '{args.branch_origen}' in '{args.repo}': {e}")
        sys.exit(1)

    commit_base = args.commit_base
    if not commit_base:
        commit_base = get_stored_commit(args.repo, args.branch_origen)
        if not commit_base:
            print(
                f"Error: --commit-base is required because there is no previous saved commit for {args.repo} @ {args.branch_origen}")
            sys.exit(1)
        print(f"Using base commit retrieved from state: {commit_base}")
    else:
        print(f"Using provided base commit: {commit_base}")

    # Resolve commit_base to full SHA to ensure correct comparison and execution
    commit_base = resolve_to_full_sha(args.repo, commit_base)

    if commit_base == current_head_commit:
        print(
            f"No new commits since last run ({commit_base[:8]}). The repository is already up to date.")
        sys.exit(0)

    if args.week_start:
        week_start = date.fromisoformat(args.week_start)
        week_end = week_start + timedelta(days=6)  # Sunday
    else:
        # Try to determine date range dynamically from new commits
        min_date, max_date = get_commit_range_dates(args.repo, commit_base, args.branch_origen)
        if min_date and max_date:
            week_start = min_date
            week_end = max_date
            print(
                f"Week automatically detected (from commits): {week_start.isoformat()} to {week_end.isoformat()}")
        else:
            week_start = monday_of_current_week()
            # The report covers the PREVIOUS week (past Monday-Sunday)
            week_start -= timedelta(weeks=1)
            week_end = week_start + timedelta(days=6)  # Sunday
            print(f"Week (default): {week_start.isoformat()} to {week_end.isoformat()}")

    # Resolve credentials relative to script's directory if relative and not found in CWD
    credentials_path = args.credentials
    if not Path(credentials_path).is_absolute():
        resolved_cred = Path(__file__).parent / credentials_path
        if resolved_cred.exists() or not Path(credentials_path).exists():
            credentials_path = str(resolved_cred)

    # Resolve token relative to script's directory if relative and not found in CWD
    token_path = args.token
    if not Path(token_path).is_absolute():
        resolved_token = Path(__file__).parent / token_path
        if resolved_token.parent.exists() or not Path(token_path).exists():
            token_path = str(resolved_token)

    reports_dir = Path(__file__).parent / "reports"
    if args.output:
        out_p = Path(args.output)
        if not out_p.is_absolute():
            if out_p.parts and out_p.parts[0] == "reports":
                output_path_obj = Path(__file__).parent / out_p
            else:
                output_path_obj = reports_dir / out_p
        else:
            output_path_obj = out_p
    else:
        output_path_obj = reports_dir / f"informe_semana_{week_start.strftime('%Y%m%d')}.docx"

    output_path_obj.parent.mkdir(parents=True, exist_ok=True)
    output_path = str(output_path_obj)

    print("Extracting commits from repository...")
    daily_data = build_daily_data(
        repo_path=args.repo,
        branch_origen=args.branch_origen,
        branch_destino=args.branch_destino,
        commit_base=commit_base,
        cliff_bin=cliff_bin,
        week_start=week_start,
        week_end=week_end,
        locale_name=args.locale,
    )

    print("Generating Word document...")
    build_docx(
        daily_data=daily_data,
        week_start=week_start,
        week_end=week_end,
        output_path=output_path,
        locale_name=args.locale,
        date_format=args.date_format,
    )
    print(f"Document generated: {output_path}")

    if args.send:
        print("Sending email...")
        dias = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
        day_start = dias[week_start.weekday()]
        day_end = dias[week_end.weekday()]
        subject = f"Informe de Avances - Semana de Desarrollo - Fechas: {day_start} {week_start.strftime('%d/%m/%Y')} - {day_end} {week_end.strftime('%d/%m/%Y')}"
        body = (
            f"Hola,\n\n"
            f"aquí adjunto los cambios y avances en el desarrollo de la semana pasada.\n\n"
            f"Saludos cordiales,\nAliet"
        )
        try:
            sender = f'"{args.sender_name}" <{args.from_email}>' if args.sender_name else args.from_email
            send_email(
                to=args.to,
                subject=subject,
                body=body,
                attachment=output_path,
                credentials=credentials_path,
                token_file=token_path,
                sender=sender,
            )
            print(f"Email sent to {args.to}")
        except FileNotFoundError as e:
            print(f"Error: {e}", file=sys.stderr)
            sys.exit(1)
        except Exception as e:
            print(f"Error sending email: {e}", file=sys.stderr)
            sys.exit(1)
    elif args.dry_run:
        print("Dry-run: email NOT sent.")
    else:
        print("No --send: email not sent. Use --send to send it.")

    # Save current HEAD state after successful execution and sending
    if not args.dry_run:
        save_state(args.repo, args.branch_origen, current_head_commit)
    else:
        print("Dry-run: state NOT saved.")


if __name__ == "__main__":
    main()
