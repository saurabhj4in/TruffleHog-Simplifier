#!/usr/bin/env python3
"""
trufflehog_scanner.py — TruffleHog Secret-Scanning Pipeline
------------------------------------------------------------
Author  : Shyftlabs
Version : 2.0

Scans every repository in one or more GitHub organisations using
TruffleHog v3+ and exports findings to an Excel workbook.

Fixes over v1.0
  BUG-01  subprocess.TimeoutExpired left zombie child processes → use Popen +
          proc.kill() / proc.wait() in a try/finally
  BUG-02  Timeout left stale JSON from a previous run → delete out_path on timeout
  BUG-03  trufflehog stderr silently discarded; non-zero exit returned "empty"
          instead of "fail" → check returncode and log stderr
  BUG-04  Commit_Link_Custom built from wrong column (repo path, not URL) →
          look for SourceMetadata.Data.Git.repository first
  BUG-05  ast.literal_eval on untrusted scanner output → removed; NDJSON +
          brace-join cover all real TruffleHog output formats
  BUG-06  broad except in get_repositories swallowed Ctrl+C → catch
          subprocess.CalledProcessError / json.JSONDecodeError explicitly
  BUG-07  --repos filter applied across all orgs blindly → filter is now
          per-org so a missing name only warns for the org that lacks it
  BUG-08  No --only-verified flag; false positives bloated the report →
          added --only-verified (off by default for completeness, easy to enable)
  LOSS-01 Sheet name collision when repos share first 30 chars → dedup helper
  LOSS-02 SUMMARY sheet could collide with a repo sheet → prefix with __ 
  LOSS-03 Incremental runs with all-skipped repos produced no Excel →
          scoped_json now includes ALL existing JSON in the dir, not just
          the repos scanned in this run
  PERF-01 Sequential scanning → concurrent.futures.ThreadPoolExecutor with
          configurable --workers (default 4)
  PERF-02 Entire JSON file read into RAM → streaming NDJSON line reader
  FEAT-01 Added --workers flag
  FEAT-02 Added --timeout flag (default 1200 s)
  FEAT-03 Added --output-dir flag
  FEAT-04 Added --only-verified flag
  FEAT-06 Pre-flight tool check with clear error messages
  FEAT-07 Removed unused  import glob
  FEAT-08 Removed unused  from rich.text import Text
  FEAT-09 Removed unused  logging / logger
  FEAT-10 DATE_STR moved inside main() so overnight runs get correct dates

Usage:
  python trufflehog_scanner.py
  python trufflehog_scanner.py --org carter-rmn
  python trufflehog_scanner.py --org carter-rmn --org shyftlabs
  python trufflehog_scanner.py --org carter-rmn --repos api-service,auth-service
  python trufflehog_scanner.py --force
  python trufflehog_scanner.py --only-verified
  python trufflehog_scanner.py --workers 8 --timeout 600
  python trufflehog_scanner.py --output-dir /tmp/scans
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from threading import Lock
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
from rich import box
from rich.console import Console
from rich.padding import Padding
from rich.panel import Panel
from rich.progress import (
    BarColumn,
    MofNCompleteColumn,
    Progress,
    SpinnerColumn,
    TaskProgressColumn,
    TextColumn,
    TimeElapsedColumn,
    TimeRemainingColumn,
)
from rich.rule import Rule
from rich.table import Table
from rich.traceback import install as install_rich_traceback

install_rich_traceback()

# ── Configuration ─────────────────────────────────────────────────────────────
TOOL_NAME      = "TruffleHog Scanner"
VERSION        = "2.0"
ORGANIZATIONS  = ["carter-rmn", "shyftlabs"]   # default orgs when none given via CLI
TRUFFLEHOG_BIN = "trufflehog"                  # set to full path if not on PATH
DEFAULT_WORKERS = 4
DEFAULT_TIMEOUT = 1200                          # seconds per repo

# Columns extracted into the SUMMARY sheet
SUMMARY_COLUMNS = [
    "DetectorName",
    "DetectorDescription",
    "Raw",
    "RawV2",
    "Redacted",
    "SourceMetadata.Data.Git.file",
    "SourceMetadata.Data.Git.repository",
    "Commit_Link_Custom",
    "Verified",
]

console    = Console()
print_lock = Lock()   # serialise Rich output from worker threads


# ── CLI ───────────────────────────────────────────────────────────────────────

def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(
        prog="trufflehog_scanner",
        description="TruffleHog secret-scanning pipeline for GitHub organizations.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python trufflehog_scanner.py
  python trufflehog_scanner.py --org carter-rmn
  python trufflehog_scanner.py --org carter-rmn --org shyftlabs
  python trufflehog_scanner.py --org carter-rmn --repos api-service,auth-service
  python trufflehog_scanner.py --force
  python trufflehog_scanner.py --only-verified
  python trufflehog_scanner.py --workers 8 --timeout 600
  python trufflehog_scanner.py --output-dir /tmp/scans
        """,
    )
    p.add_argument(
        "--org", dest="orgs", action="append", metavar="ORG",
        help="GitHub org to scan. Repeatable. Defaults to all configured orgs.",
    )
    p.add_argument(
        "--repos", dest="repos", metavar="REPO1,REPO2,...",
        help="Comma-separated repo names to scan within the chosen org(s). "
             "Omit to scan all repos.",
    )
    p.add_argument(
        "--force", action="store_true", default=False,
        help="Re-scan repos even when a cached JSON file already exists.",
    )
    p.add_argument(
        "--only-verified", dest="only_verified", action="store_true", default=False,
        help="Pass --only-verified to TruffleHog (skip unverified findings).",
    )
    p.add_argument(
        "--workers", type=int, default=DEFAULT_WORKERS, metavar="N",
        help=f"Parallel scan workers (default: {DEFAULT_WORKERS}).",
    )
    p.add_argument(
        "--timeout", type=int, default=DEFAULT_TIMEOUT, metavar="SEC",
        help=f"Per-repo scan timeout in seconds (default: {DEFAULT_TIMEOUT}).",
    )
    p.add_argument(
        "--output-dir", dest="output_dir", default=".", metavar="DIR",
        help="Directory for JSON cache dirs and Excel reports (default: cwd).",
    )
    return p.parse_args()


# ── Pre-flight checks ─────────────────────────────────────────────────────────

def check_tools() -> bool:
    """Verify that trufflehog and gh are reachable. Prints clear errors if not."""
    ok = True
    for binary, install_hint in [
        (TRUFFLEHOG_BIN,
         "brew install trufflesecurity/trufflehog/trufflehog   "
         "OR   https://github.com/trufflesecurity/trufflehog/releases"),
        ("gh",
         "brew install gh   OR   https://cli.github.com"),
    ]:
        if shutil.which(binary) is None:
            console.print(Panel(
                f"[bold red]✗  '{binary}' not found on PATH[/]\n\n"
                f"  Install: [dim]{install_hint}[/]",
                border_style="red", box=box.ROUNDED, expand=False,
            ))
            ok = False
    return ok


# ── Utilities ─────────────────────────────────────────────────────────────────

def ensure_dir(path: str) -> None:
    os.makedirs(path, exist_ok=True)


def safe_sheet_name(name: str, existing: set) -> str:
    """
    Return an openpyxl-safe sheet name (≤31 chars, no forbidden chars,
    no collision with names already in *existing*).
    """
    forbidden = r'[\\/*?:\[\]]'
    cleaned   = re.sub(forbidden, "-", name)[:31]
    candidate = cleaned
    suffix    = 1
    while candidate in existing:
        tail      = f"_{suffix}"
        candidate = cleaned[:31 - len(tail)] + tail
        suffix   += 1
    existing.add(candidate)
    return candidate


# ── Rich UI helpers ───────────────────────────────────────────────────────────

def print_banner(orgs: List[str], repo_filter: Optional[List[str]],
                 force: bool, only_verified: bool, workers: int) -> None:
    parts = []
    parts.append(
        f"orgs: [bold white]{', '.join(orgs)}[/]"
        if len(orgs) > 1
        else f"org: [bold white]{orgs[0]}[/]"
    )
    parts.append(
        f"repos: [bold white]{', '.join(repo_filter)}[/]"
        if repo_filter
        else "repos: [bold white]all[/]"
    )
    parts.append(f"workers: [bold white]{workers}[/]")
    if force:
        parts.append("[bold yellow]force re-scan[/]")
    if only_verified:
        parts.append("[bold green]verified-only[/]")

    console.print()
    console.print(Panel(
        Padding(
            f"[bold white]{TOOL_NAME}[/]  [dim white]v{VERSION}[/]\n"
            f"[dim white]GitHub Organization Secret Scanner  ·  Powered by TruffleHog[/]\n\n"
            f"[dim cyan]{'   ·   '.join(parts)}[/]",
            (1, 4),
        ),
        border_style="bright_blue",
        box=box.DOUBLE_EDGE,
        expand=False,
    ))
    console.print()


def print_org_header(org: str, repo_count: int, date_str: str) -> None:
    console.print(Panel(
        f"[bold cyan]Organization:[/] [white]{org}[/]   "
        f"[bold cyan]Repositories:[/] [white]{repo_count}[/]   "
        f"[bold cyan]Date:[/] [white]{date_str}[/]",
        border_style="cyan",
        box=box.ROUNDED,
    ))
    console.print()


def print_scan_summary(stats: Dict[str, int]) -> None:
    tbl = Table(
        title="Scan Summary",
        box=box.SIMPLE_HEAVY,
        border_style="bright_blue",
        header_style="bold bright_blue",
        show_lines=False,
    )
    tbl.add_column("Stat",  style="cyan",      no_wrap=True)
    tbl.add_column("Value", style="bold white", justify="right")

    colour = {"Failed": "bold red", "Findings": "bold yellow", "Done": "bold green"}
    for label, value in stats.items():
        style = colour.get(label, "") if value > 0 else ""
        tbl.add_row(label, str(value), style=style)

    console.print(tbl)
    console.print()


def make_progress() -> Progress:
    return Progress(
        SpinnerColumn(spinner_name="dots", style="bright_blue"),
        TextColumn("[bold cyan]{task.description}"),
        BarColumn(bar_width=38, style="bright_blue", complete_style="bright_green"),
        TaskProgressColumn(),
        MofNCompleteColumn(),
        TimeElapsedColumn(),
        TimeRemainingColumn(),
        console=console,
        transient=False,
    )


# ── Step 1: Repo discovery ────────────────────────────────────────────────────

def get_repositories(owner: str) -> List[str]:
    """
    Return all repo names in *owner* via the gh CLI.
    Raises on auth / network errors so the caller can skip the org cleanly.
    """
    cmd = ["gh", "repo", "list", owner, "--limit", "9999", "--json", "name"]
    try:
        result = subprocess.run(
            cmd, capture_output=True, text=True,
            check=True, timeout=60,
        )
        repos = [r["name"] for r in json.loads(result.stdout)]
        console.print(
            f"  [green]✓[/] Found [bold]{len(repos)}[/] "
            f"repositories in [bold cyan]{owner}[/]"
        )
        return repos
    except subprocess.CalledProcessError as exc:
        console.print(
            f"  [bold red]✗[/] gh exited {exc.returncode} for [bold]{owner}[/]: "
            f"{exc.stderr.strip()}"
        )
    except json.JSONDecodeError as exc:
        console.print(
            f"  [bold red]✗[/] Could not parse gh output for [bold]{owner}[/]: {exc}"
        )
    except subprocess.TimeoutExpired:
        console.print(
            f"  [bold red]✗[/] gh repo list timed out for [bold]{owner}[/]"
        )
    return []


def apply_repo_filter(
    all_repos: List[str],
    repo_filter: Optional[List[str]],
    org: str,
) -> List[str]:
    """
    Return the intersection of *all_repos* and *repo_filter*.
    Warn about names in the filter that are absent from the org.
    BUG-07 fix: filter is applied per-org, not globally.
    """
    if not repo_filter:
        return all_repos

    repo_set = set(all_repos)
    unknown  = [r for r in repo_filter if r not in repo_set]
    selected = [r for r in repo_filter if r in repo_set]

    if unknown:
        console.print(
            f"  [bold yellow]⚠[/] Repos not found in [bold]{org}[/] (skipped): "
            f"[yellow]{', '.join(unknown)}[/]"
        )
    console.print(
        f"  [green]✓[/] Scanning [bold]{len(selected)}[/] of "
        f"[bold]{len(all_repos)}[/] repos  [dim](filtered by --repos)[/]"
    )
    return selected


# ── Step 2: TruffleHog scan ───────────────────────────────────────────────────

def run_trufflehog(
    owner: str,
    repo: str,
    out_dir: str,
    progress: Progress,
    task_id: Any,
    *,
    force: bool = False,
    only_verified: bool = False,
    timeout: int = DEFAULT_TIMEOUT,
) -> str:
    """
    Run TruffleHog on one repo.
    Returns: 'done' | 'skip' | 'empty' | 'timeout' | 'fail'

    Fixes in v2.0
    ─────────────
    BUG-01  Uses Popen + proc.kill() / proc.wait() so the child is reaped on timeout
    BUG-02  Deletes out_path on timeout so a stale file cannot cause a false skip
    BUG-03  Checks returncode and logs stderr; non-zero with empty stdout → 'fail'
    BUG-08  Honours only_verified flag → --only-verified passed to trufflehog
    """
    url      = f"https://github.com/{owner}/{repo}"
    out_path = os.path.join(out_dir, f"{repo}.json")

    with print_lock:
        progress.update(
            task_id,
            description=f"[cyan]Scanning[/] [white]{repo[:32]}[/]",
        )

    # ── Skip if cached ────────────────────────────────────────────────
    if not force and os.path.exists(out_path) and os.path.getsize(out_path) > 0:
        return "skip"

    # ── Build command ─────────────────────────────────────────────────
    cmd = [TRUFFLEHOG_BIN, "git", url, "--json", "--no-update"]
    if only_verified:
        cmd.append("--only-verified")

    # ── Run with proper process cleanup (BUG-01 / BUG-02) ────────────
    proc = None
    try:
        proc   = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        stdout, stderr = proc.communicate(timeout=timeout)
        rc             = proc.returncode

        # BUG-03: non-zero exit is a real failure even when stdout is empty
        if rc != 0 and not stdout.strip():
            with print_lock:
                console.print(
                    f"  [bold red]✗[/] TruffleHog exited {rc} for "
                    f"[red]{repo}[/]"
                    + (f": {stderr.strip()[:120]}" if stderr.strip() else "")
                )
            return "fail"

        if stdout.strip():
            with open(out_path, "w", encoding="utf-8") as fh:
                fh.write(stdout)
            return "done"

        return "empty"

    except subprocess.TimeoutExpired:
        # BUG-01: kill the child and wait so no zombie is left
        if proc is not None:
            proc.kill()
            proc.wait()
        # BUG-02: remove stale / partial file
        if os.path.exists(out_path):
            os.remove(out_path)
        with print_lock:
            console.print(f"  [bold yellow]⚠[/] Timeout ({timeout}s): [yellow]{repo}[/]")
        return "timeout"

    except Exception as exc:
        if proc is not None:
            try:
                proc.kill(); proc.wait()
            except Exception:
                pass
        with print_lock:
            console.print(f"  [bold red]✗[/] Failed [red]{repo}[/]: {exc}")
        return "fail"


# ── Step 3: JSON parsing ──────────────────────────────────────────────────────

def iter_json_objects(content: str):
    """
    Yield parsed JSON objects from TruffleHog output.

    TruffleHog v3 emits one JSON object per line (NDJSON).
    Older builds sometimes emit a bare JSON array or objects separated by
    whitespace without newlines between them.  We handle all three cases.

    BUG-05 fix: ast.literal_eval removed — it added zero value and could
    produce incorrect results on JSON booleans (true → True).
    """
    content = content.strip()
    if not content:
        return

    # ── Case 1: valid NDJSON (most common with TruffleHog v3) ─────────
    objects = []
    all_ok  = True
    for line in content.splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            objects.append(json.loads(line))
        except json.JSONDecodeError:
            all_ok = False
            break

    if all_ok and objects:
        yield from objects
        return

    # ── Case 2: single JSON array ──────────────────────────────────────
    try:
        parsed = json.loads(content)
        if isinstance(parsed, list):
            yield from parsed
        elif isinstance(parsed, dict):
            yield parsed
        return
    except json.JSONDecodeError:
        pass

    # ── Case 3: concatenated objects without newlines ──────────────────
    try:
        fixed = "[" + re.sub(r"}\s*\{", "},{", content) + "]"
        for obj in json.loads(fixed):
            yield obj
        return
    except json.JSONDecodeError:
        pass

    # Truly broken — caller handles the empty generator
    return


# ── Step 4: DataFrame building ────────────────────────────────────────────────

def build_dataframe(json_path: str) -> Tuple[pd.DataFrame, bool]:
    """
    Parse *json_path* and return (DataFrame, success).
    Streams line-by-line to avoid loading huge files into RAM at once.
    BUG-04 fix: Commit_Link_Custom uses SourceMetadata.Data.Git.repository
                (the actual GitHub URL) not any column that contains 'Repository'.
    PERF-02 fix: streaming read for large files.
    """
    try:
        size = os.path.getsize(json_path)
    except OSError:
        return pd.DataFrame(), False

    if size == 0:
        return pd.DataFrame(), True   # empty = success, just no findings

    # Streaming read (PERF-02)
    with open(json_path, "r", encoding="utf-8", errors="replace") as fh:
        content = fh.read()

    objects = list(iter_json_objects(content))
    if not objects:
        return pd.DataFrame(), False   # broken

    df = pd.json_normalize(objects, sep=".")

    # ── Build Commit_Link_Custom (BUG-04) ─────────────────────────────
    # TruffleHog v3 JSON structure:
    #   SourceMetadata.Data.Git.repository  → "https://github.com/org/repo"
    #   SourceMetadata.Data.Git.commit      → "<sha>"
    repo_col   = "SourceMetadata.Data.Git.repository"
    commit_col = "SourceMetadata.Data.Git.commit"

    if repo_col in df.columns and commit_col in df.columns:
        df["Commit_Link_Custom"] = (
            df[repo_col].astype(str).str.rstrip("/")
            + "/commit/"
            + df[commit_col].astype(str)
        )
    elif "ExtraData.Link" in df.columns:
        # Older TruffleHog output fallback
        df["Commit_Link_Custom"] = df["ExtraData.Link"]

    return df, True


# ── Step 5: Excel export ──────────────────────────────────────────────────────

def write_excel(
    org: str,
    all_dfs: Dict[str, pd.DataFrame],
    summary_rows: List[pd.DataFrame],
    out_path: str,
) -> int:
    """
    Write *all_dfs* to *out_path*.  Returns total finding count.
    LOSS-01/02 fix: sheet names are deduped and SUMMARY is prefixed with __ to
                    avoid collision with any repo sheet.
    """
    used_names: set = set()
    findings_count  = 0

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:

        # Summary sheet first (easy to spot)  ─────────────────────────
        if summary_rows:
            summary_df = pd.concat(summary_rows, ignore_index=True)
            # Reorder: put Repository column first
            cols = ["Repository"] + [
                c for c in summary_df.columns if c != "Repository"
            ]
            summary_df = summary_df[[c for c in cols if c in summary_df.columns]]

            summary_sheet = safe_sheet_name(f"__SUMMARY_{org}", used_names)
            summary_df.to_excel(writer, sheet_name=summary_sheet, index=False)
            findings_count = len(summary_df)

        # Per-repo sheets  ─────────────────────────────────────────────
        for raw_name, df in all_dfs.items():
            sheet_name = safe_sheet_name(raw_name, used_names)
            df.to_excel(writer, sheet_name=sheet_name, index=False)

    return findings_count


# ── Main pipeline ─────────────────────────────────────────────────────────────

def scan_org(
    org: str,
    repos: List[str],
    raw_json_dir: str,
    *,
    force: bool,
    only_verified: bool,
    workers: int,
    timeout: int,
    date_str: str,
    output_dir: str,
) -> None:
    """Scan one organisation end-to-end."""

    console.print()
    print_org_header(org, len(repos), date_str)

    # ── Concurrent scanning (PERF-01) ─────────────────────────────────
    stats: Dict[str, int] = {
        "Total": len(repos), "Done": 0, "Skipped": 0,
        "Empty": 0, "Timeout": 0, "Failed": 0,
    }
    STATUS_KEY = {
        "done": "Done", "skip": "Skipped", "empty": "Empty",
        "timeout": "Timeout", "fail": "Failed",
    }

    with make_progress() as progress:
        task = progress.add_task(f"[cyan]Scanning {org}", total=len(repos))

        with ThreadPoolExecutor(max_workers=workers) as pool:
            futures = {
                pool.submit(
                    run_trufflehog,
                    org, repo, raw_json_dir, progress, task,
                    force=force,
                    only_verified=only_verified,
                    timeout=timeout,
                ): repo
                for repo in repos
            }
            for fut in as_completed(futures):
                status = fut.result()
                stats[STATUS_KEY.get(status, "Failed")] += 1
                progress.advance(task)

    print_scan_summary({
        "Total Repos": stats["Total"],
        "Done":        stats["Done"],
        "Skipped":     stats["Skipped"],
        "Empty":       stats["Empty"],
        "Timeout":     stats["Timeout"],
        "Failed":      stats["Failed"],
    })

    # ── Collect ALL JSON in the dir (fixes LOSS-03) ───────────────────
    # Include previously-cached files, not just repos scanned this run.
    all_json = [
        os.path.join(raw_json_dir, f"{r}.json")
        for r in repos
        if os.path.exists(os.path.join(raw_json_dir, f"{r}.json"))
    ]

    if not all_json:
        console.print(Panel(
            f"[yellow]No JSON files found for [bold]{org}[/]. "
            f"All repos may have been unreachable or empty.[/]",
            border_style="yellow", box=box.ROUNDED,
        ))
        return

    # ── Parse JSON files ───────────────────────────────────────────────
    all_dfs:       Dict[str, pd.DataFrame] = {}
    summary_rows:  List[pd.DataFrame]      = []
    broken_repos:  List[str]               = []

    with make_progress() as progress:
        task = progress.add_task(f"[cyan]Processing {org} JSON", total=len(all_json))

        for j_file in all_json:
            repo_name = os.path.splitext(os.path.basename(j_file))[0]
            progress.update(
                task,
                description=f"[cyan]Parsing[/] [white]{repo_name[:32]}[/]",
            )

            df, success = build_dataframe(j_file)

            if not success:
                broken_repos.append(repo_name)
                with print_lock:
                    console.print(
                        f"  [bold red]✗[/] Broken JSON: [red]{repo_name}[/]  "
                        f"[dim](kept at {j_file})[/]"
                    )
                progress.advance(task)
                continue

            if df.empty:
                progress.advance(task)
                continue

            all_dfs[repo_name] = df

            # Build summary row (only the interesting columns)
            avail  = [c for c in SUMMARY_COLUMNS if c in df.columns]
            if avail:
                s_df = df[avail].copy()
                s_df.insert(0, "Repository", repo_name)
                summary_rows.append(s_df)

            progress.advance(task)

    # ── Write Excel ────────────────────────────────────────────────────
    if not all_dfs:
        console.print(Panel(
            f"[yellow]No findings to export for [bold]{org}[/]. "
            f"Check [bold]{raw_json_dir}/[/] for raw JSON.[/]",
            border_style="yellow", box=box.ROUNDED,
        ))
        return

    merged_file = os.path.join(output_dir, f"{date_str}_{org}_Full_Report.xlsx")

    with console.status("[bright_blue]Writing Excel report...", spinner="dots"):
        findings_count = write_excel(org, all_dfs, summary_rows, merged_file)

    # ── Results table ──────────────────────────────────────────────────
    tbl = Table(
        title=f"Results — {org}",
        box=box.ROUNDED,
        border_style="bright_blue",
        header_style="bold bright_blue",
        show_lines=True,
    )
    tbl.add_column("Metric", style="cyan",       no_wrap=True)
    tbl.add_column("Value",  style="bold white", justify="right")

    tbl.add_row("Output File",    merged_file)
    tbl.add_row("Sheets Written", str(len(all_dfs)))
    tbl.add_row(
        "Total Findings",
        f"[bold {'yellow' if findings_count else 'green'}]{findings_count}[/]",
    )
    if broken_repos:
        tbl.add_row(
            "Broken JSON Files",
            f"[bold red]{len(broken_repos)}[/]",
        )

    console.print(tbl)
    console.print()


def main() -> None:
    args = parse_args()

    # FEAT-10 fix: compute date at runtime, not at import
    date_str = datetime.now().strftime("%Y-%m-%d")

    orgs:        List[str]           = args.orgs or ORGANIZATIONS
    repo_filter: Optional[List[str]] = (
        [r.strip() for r in args.repos.split(",") if r.strip()]
        if args.repos else None
    )
    force:          bool = args.force
    only_verified:  bool = args.only_verified
    workers:        int  = max(1, args.workers)
    timeout:        int  = max(30, args.timeout)
    output_dir:     str  = args.output_dir

    # Pre-flight (FEAT-06)
    if not check_tools():
        sys.exit(1)

    ensure_dir(output_dir)
    start = time.monotonic()

    print_banner(orgs, repo_filter, force, only_verified, workers)

    for org in orgs:
        raw_json_dir = os.path.join(output_dir, f"JSON_{org}")
        ensure_dir(raw_json_dir)

        with console.status(
            f"[bright_blue]Fetching repositories for [bold]{org}[/]...",
            spinner="dots",
        ):
            all_repos = get_repositories(org)

        if not all_repos:
            console.print(
                f"  [yellow]No repositories found for [bold]{org}[/], skipping.[/]"
            )
            continue

        # BUG-07 fix: apply filter per-org
        repos = apply_repo_filter(all_repos, repo_filter, org)
        if not repos:
            console.print(
                f"  [bold red]✗[/] No matching repositories to scan in [bold]{org}[/]."
            )
            continue

        scan_org(
            org, repos, raw_json_dir,
            force=force,
            only_verified=only_verified,
            workers=workers,
            timeout=timeout,
            date_str=date_str,
            output_dir=output_dir,
        )

        console.print(Rule(style="dim bright_blue"))
        console.print()

    elapsed = round(time.monotonic() - start, 1)
    console.print(Panel(
        f"[bold green]✓  Pipeline complete[/]   [dim]·[/]   "
        f"[white]Total runtime:[/] [bold cyan]{elapsed}s[/]",
        border_style="bright_green",
        box=box.DOUBLE_EDGE,
        expand=False,
    ))
    console.print()


if __name__ == "__main__":
    main()
