#!/usr/bin/env python3
"""
git_changelog.py - Extracts commits from the repository grouped by day.

Strategy:
1. Retrieve commit dates directly from the git repository using `git log`
   for the commit range `commit_base..branch_origen`. This establishes a
   mapping of commit hash to date.

2. Retrieve merges to the destination branch (e.g., develop to main) within
   the specified week, filtering them strictly by the source and destination
   branches to identify relevant deployment/release merges.

3. Call git-cliff with '--context' to obtain structured repository history in
   JSON format. This avoids generating markdown text and allows direct programmatic
   parsing of commit groups, scopes, messages, bodies, and breaking change flags.

4. Process and group commits by day:
   - Commits are associated with their specific date (using the pre-built date map
     or falling back to the author/committer timestamp in the JSON).
   - Commits are filtered by the current week range.
   - Commit section names (groups) are cleaned and translated (supporting English
     and Spanish).
   - Commit details are mapped to CommitEntry objects containing message, body,
     scope, and breaking status.

Output structure:
    {
        "2026-03-08": DayData(
            date=date(2026,3,8),
            merges_to_main=["Merge branch 'develop' into main..."],
            sections={
                "Features":    [CommitEntry(message, body, scope, breaking), ...],
                "Refactor":    [...],
                ...
            }
        ),
        ...
    }
"""

import json
import re
import subprocess
import sys
from dataclasses import dataclass, field
from datetime import date
from typing import Optional


@dataclass
class CommitEntry:
    message: str
    body: str = ""
    scope: Optional[str] = None
    breaking: bool = False


@dataclass
class DayData:
    date: date
    merges_to_main: list = field(default_factory=list)
    sections: dict = field(default_factory=dict)


def _git(args: list[str], cwd: str) -> str:
    """Executes a git command and returns stdout as a string."""
    try:
        result = subprocess.run(
            ["git"] + args,
            cwd=cwd,
            capture_output=True,
            check=True,
        )
        return result.stdout.decode("utf-8", errors="replace").strip()
    except FileNotFoundError:
        print("Error: 'git' is not installed or was not found in your PATH. Please install git and try again.",
              file=sys.stderr)
        sys.exit(1)


def _resolve_branch(repo_path: str, branch: str) -> str:
    """
    Verifies if the branch exists locally. If not, tries origin/branch.
    If it still does not exist, returns the original branch.
    """
    try:
        _git(["rev-parse", "--verify", branch], repo_path)
        return branch
    except Exception:
        try:
            _git(["rev-parse", "--verify", f"origin/{branch}"], repo_path)
            return f"origin/{branch}"
        except Exception:
            return branch


def _is_origen_to_destino_merge(msg: str, branch_origen: str, branch_destino: str) -> bool:
    """
    Filters strictly to ensure that the merge is from 'branch_origen' to 'branch_destino'.
    Supports standard git merge patterns and pull requests, including optional additional text.
    """
    first_line = msg.splitlines()[0].strip() if msg else ""
    escaped_origen = re.escape(branch_origen)
    escaped_destino = re.escape(branch_destino)

    # Pattern 1: Merge pull request #\d+ from \S+/origen
    pattern_pr = rf"^Merge pull request #\d+ from \S+/{escaped_origen}(?:\s+into\s+{escaped_destino})?(?:,.*)?$"
    if re.match(pattern_pr, first_line, re.IGNORECASE):
        return True

    # Pattern 2: Merge branch/remote-tracking branch 'origen' (or origin/origen)
    pattern_branch = rf"^Merge\s+(?:remote-tracking\s+)?branch\s+['\"]?(?:origin/)?{escaped_origen}['\"]?(?:\s+of\s+\S+)?(?:\s+into\s+['\"]?{escaped_destino}['\"]?)?(?:,.*)?$"
    if re.match(pattern_branch, first_line, re.IGNORECASE):
        return True

    return False


def _get_commit_dates(repo_path: str, commit_base: str, branch: str) -> dict[str, date]:
    """
    Returns a dict { full_hash: date } for all commits
    between commit_base..branch in the specified branch.
    git log format: HASH<TAB>YYYY-MM-DD
    """
    resolved_branch = _resolve_branch(repo_path, branch)
    out = _git(
        ["log", f"{commit_base}..{resolved_branch}",
         "--pretty=format:%H\t%ad",
         "--date=format:%Y-%m-%d"],
        repo_path,
    )
    mapping = {}
    for line in out.splitlines():
        line = line.strip()
        if not line or "\t" not in line:
            continue
        h, d = line.split("\t", 1)
        try:
            mapping[h] = date.fromisoformat(d)
        except ValueError:
            pass
    return mapping


def _get_merges_to_main(
        repo_path: str,
        branch_origen: str,
        branch_destino: str,
        week_start: date,
        week_end: date,
) -> dict[date, list[str]]:
    """
    Returns a dict { date: [merge_message, ...] } with merges to the production branch
    that occurred within the week and originated from the source branch.
    """
    since = week_start.isoformat()
    until = week_end.isoformat()
    resolved_destino = _resolve_branch(repo_path, branch_destino)
    out = _git(
        ["log", "--merges",
         f"--after={since}",
         f"--before={until} 23:59:59",
         "--pretty=format:===COMMIT-START===%ad%n%B",
         "--date=format:%Y-%m-%d",
         resolved_destino],
        repo_path,
    )
    result: dict[date, list[str]] = {}

    commits = out.split("===COMMIT-START===")
    for commit in commits:
        commit = commit.strip()
        if not commit:
            continue

        lines = commit.splitlines()
        d_str = lines[0].strip()
        msg = "\n".join(lines[1:]).strip()

        try:
            d = date.fromisoformat(d_str)
        except ValueError:
            continue

        if not _is_origen_to_destino_merge(msg, branch_origen, branch_destino):
            continue

        if week_start <= d <= week_end:
            result.setdefault(d, []).append(msg)
    return result


_SECTIONS_MAP = [
    (("feature",), "Features", "Nuevas Funcionalidades"),
    (("bug", "fix"), "Bug Fixes", "Corrección de Errores"),
    (("refactor",), "Refactor", "Refactorización"),
    (("doc",), "Documentation", "Documentación"),
    (("perf",), "Performance", "Rendimiento"),
    (("style",), "Styling", "Estilo"),
    (("test",), "Testing", "Pruebas"),
    (("security",), "Security", "Seguridad"),
    (("revert",), "Revert", "Reversión"),
    (("build",), "Build", "Construcción y Versionado"),
    (("chore", "ci", "miscellaneous"), "Miscellaneous Tasks", "Tareas Misceláneas"),
]


def _clean_section_name(raw: str, is_spanish: bool = False) -> str:
    """
    Cleans and translates the section/group name from git-cliff.
    Defaults to English, falls back to Spanish if requested.
    """
    no_html = re.sub(r"<!--.*?-->", "", raw).strip()
    cleaned = no_html.lower()

    for keywords, en_val, es_val in _SECTIONS_MAP:
        if any(kw in cleaned for kw in keywords):
            return es_val if is_spanish else en_val

    return "Otros" if is_spanish else "Other"


def _run_git_cliff_json(
        repo_path: str,
        cliff_bin: str,
        commit_base: str,
        branch: str,
) -> list[dict]:
    """
    Executes git-cliff with --context to get the structured JSON.
    Returns the list of releases (typically only 1 with non-tagged commits).
    """
    resolved_branch = _resolve_branch(repo_path, branch)
    cmd = [
        cliff_bin,
        "--context",
        f"{commit_base}..{resolved_branch}",
    ]
    try:
        result = subprocess.run(
            cmd,
            cwd=repo_path,
            capture_output=True,
            text=True,
        )
    except FileNotFoundError:
        print(
            f"Error: '{cliff_bin}' was not found in your PATH or is not installed. Please install git-cliff and try again.",
            file=sys.stderr)
        sys.exit(1)

    if result.returncode != 0:
        raise RuntimeError(
            f"git-cliff falló (código {result.returncode}):\n{result.stderr}"
        )

    raw = result.stdout.strip()
    if not raw:
        return []

    try:
        return json.loads(raw)
    except json.JSONDecodeError as e:
        raise RuntimeError(f"git-cliff --context no devolvió JSON válido: {e}\nOutput:\n{raw}")


def build_daily_data(
        repo_path: str,
        branch_origen: str,
        branch_destino: str,
        commit_base: str,
        cliff_bin: str,
        week_start: date,
        week_end: date,
        locale_name: Optional[str] = None,
) -> dict[str, DayData]:
    """
    Builds the daily data dictionary for the report.

    Returns:
        dict keyed by 'YYYY-MM-DD' with DayData sorted by date.
    """

    is_spanish = False
    if locale_name and locale_name.lower().startswith("es"):
        is_spanish = True
    else:
        try:
            import locale as py_locale
            current_loc = py_locale.setlocale(py_locale.LC_TIME)
            if current_loc and current_loc.lower().startswith("es"):
                is_spanish = True
        except Exception:
            pass

    # 1. Hash -> date map from git log
    print("  -> Retrieving commit dates from git log...")
    commit_dates = _get_commit_dates(repo_path, commit_base, branch_origen)

    # 2. Merges to main within the week
    print(f"  -> Searching for merges to '{branch_destino}' during the week...")
    merges_by_day = _get_merges_to_main(
        repo_path, branch_origen, branch_destino, week_start, week_end
    )

    # 3. git-cliff --context -> JSON with commit groups and bodies
    print("  -> Running git-cliff --context to get complete data...")
    releases = _run_git_cliff_json(repo_path, cliff_bin, commit_base, branch_origen)

    # 4. Build day structure
    days: dict[str, DayData] = {}

    # Initialize all days of the week using timedelta
    from datetime import timedelta
    cur = week_start
    while cur <= week_end:
        days[cur.isoformat()] = DayData(date=cur)
        cur += timedelta(days=1)

    # 5. Add merges to the corresponding day
    for d, merge_msgs in merges_by_day.items():
        key = d.isoformat()
        if key in days:
            days[key].merges_to_main.extend(merge_msgs)
        else:
            days[key] = DayData(date=d, merges_to_main=merge_msgs)

    # 6. Distribute git-cliff commits by date
    for release in releases:
        commit_groups = release.get("commit_groups", [])
        if not commit_groups and "commits" in release:
            groups_by_title = {}
            for commit in release["commits"]:
                g_title = commit.get("group") or "Otros"
                groups_by_title.setdefault(g_title, []).append(commit)
            commit_groups = [{"title": title, "commits": commits} for title, commits in groups_by_title.items()]

        for group in commit_groups:
            section_name = _clean_section_name(group.get("title") or "Otros", is_spanish)
            for commit in group.get("commits", []):
                # Get commit date via the hash -> date map
                commit_hash = commit.get("id", "")
                commit_date = None

                # Search by full hash or prefix
                if commit_hash in commit_dates:
                    commit_date = commit_dates[commit_hash]
                else:
                    for full_hash, d in commit_dates.items():
                        if full_hash.startswith(commit_hash) or commit_hash.startswith(full_hash[:8]):
                            commit_date = d
                            break

                # If date is not found, try from the commit's author/committer 'timestamp' field
                if commit_date is None:
                    # git-cliff nests timestamp inside 'author' and 'committer' objects
                    author = commit.get("author") or {}
                    ts = author.get("timestamp")
                    if not ts:
                        committer = commit.get("committer") or {}
                        ts = committer.get("timestamp")
                    if ts:
                        try:
                            from datetime import datetime
                            commit_date = datetime.fromtimestamp(ts).date()
                        except Exception:
                            pass

                # If date is still not found, skip or assign to the first day
                if commit_date is None:
                    print(f"    Warning: Could not determine date for commit {commit_hash[:8]}; skipping")
                    continue

                if not (week_start <= commit_date <= week_end):
                    continue

                key = commit_date.isoformat()
                if key not in days:
                    days[key] = DayData(date=commit_date)

                entry = CommitEntry(
                    message=commit.get("message", "").strip(),
                    body=(commit.get("body") or "").strip(),
                    scope=commit.get("scope") or None,
                    breaking=bool(commit.get("breaking")),
                )
                days[key].sections.setdefault(section_name, []).append(entry)

    return dict(sorted(days.items()))
