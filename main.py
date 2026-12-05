"""Main CLI entrypoint and orchestrator for PIB Daily UPSC Automation."""

import argparse
import json
import sys
import os
import subprocess
import time
from datetime import datetime, date, timedelta
from pathlib import Path

# Reconfigure stdout for Windows terminal Unicode compatibility
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

from config import OUTPUT_DIR
from pib_scraper import PIBScraper
from upsc_classifier import UPSCClassifier
from doc_builder import DocumentBuilder
from run_status import RunStatus, NoReleasesError, IncompleteRunError


def resolve_eod_date(now: datetime = None) -> date:
    """Resolve the target bulletin date for an end-of-day (11 PM) run.

    If invoked before noon (e.g. a delayed cron or woken PC catching up after midnight),
    targets yesterday's full day rather than today's partial morning releases.
    """
    current = now or datetime.now()
    if current.hour < 12:
        return current.date() - timedelta(days=1)
    return current.date()


def resolve_eod_run_type(now: datetime = None) -> str:
    """Classify an --eod invocation as 'eod' only during night/catch-up hours (>=22 or <12).

    Afternoon runs (12:00-21:59, e.g. manual cron-job.org TEST RUN clicks) are tagged
    'midday' so they never block the real 11:00 PM EOD bulletin via --skip-if-done.
    """
    current = now or datetime.now()
    if current.hour >= 22 or current.hour < 12:
        return "eod"
    return "midday"


def is_eod_completed(target: date) -> bool:
    """Return True if an EOD run for target date has already completed with valid artifacts."""
    manifest = OUTPUT_DIR / f"PIB_UPSC_Daily_{target.isoformat()}_status.json"
    if not manifest.is_file():
        return False
    try:
        data = json.loads(manifest.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return False
    if data.get("status") != "complete" or data.get("run_type") != "eod":
        return False
    if data.get("effective_date") != target.isoformat():
        return False
    files = data.get("files", {})
    for key in ("docx", "xlsx", "email_html"):
        raw = files.get(key)
        if not raw:
            return False
        candidate = Path(raw)
        if not candidate.is_file():
            candidate = OUTPUT_DIR / Path(raw).name
        if not candidate.is_file() or candidate.stat().st_size == 0:
            return False
    return True


def run_pipeline(target_date: date = None, open_files: bool = False, run_type: str = "manual"):
    target = target_date or date.today()
    manifest = OUTPUT_DIR / f"PIB_UPSC_Daily_{target.isoformat()}_status.json"
    with RunStatus(manifest, target) as status:
        return _run_pipeline(target, open_files, status, is_today_run=(target_date is None), run_type=run_type)


def _run_pipeline(target_date, open_files, status, is_today_run: bool = False, run_type: str = "manual"):
    """Executes the complete scrape -> classify -> document build pipeline."""
    target = target_date if target_date else date.today()
    date_code = target.strftime("%Y-%m-%d")
    
    print("\n" + "=" * 60)
    print(f"  PIB UPSC AUTOMATION ENGINE: {date_code}")
    print("=" * 60)

    # 1. Scrape
    scraper = PIBScraper()
    releases, formatted_date = scraper.fetch_releases(target_date=target)
    
    # Smart Fallback: if running for current date without an explicit date and no releases are published yet
    # (common when running between midnight and morning due to delayed runner queues),
    # automatically fallback to yesterday's complete daily bulletin.
    if not releases and is_today_run and target == date.today():
        yesterday = target - timedelta(days=1)
        print(f"[!] No PIB releases published for today ({formatted_date}) yet.")
        print(f"[*] Activating Fallback -> Compiling yesterday's complete bulletin ({yesterday.strftime('%d %B %Y')})...")
        target = yesterday
        date_code = target.strftime("%Y-%m-%d")
        status.path = OUTPUT_DIR / f"PIB_UPSC_Daily_{date_code}_status.json"
        status.update(requested_date=date_code, effective_date=date_code)
        releases, formatted_date = scraper.fetch_releases(target_date=target)

    if not releases:
        raise NoReleasesError(f"No PIB releases published for {formatted_date}; no reports generated.")

    # 2. Read source articles before final relevance selection.
    releases = scraper.enrich_releases(releases)
    missing = [r.get("prid") for r in releases if r.get("article_fetch_status") != "ok"]
    status.update(total_releases=len(releases), failed_article_ids=missing)
    if missing:
        raise IncompleteRunError(f"Article extraction failed for {len(missing)} PIB releases; withholding full bulletin.")
    classifier = UPSCClassifier()
    enriched = classifier.process_all(releases)
    
    relevant_count = sum(1 for r in enriched if r.get("is_relevant"))
    print(f"[+] Total Releases: {len(enriched)} | UPSC Relevant: {relevant_count} | Routine Filtered: {len(enriched) - relevant_count}")
    # Mention all scraped PIB articles with their hyperlinked URLs separately
    relevant_items = [r for r in enriched if r.get("is_relevant")]
    routine_items = [r for r in enriched if not r.get("is_relevant")]

    print("\n" + "=" * 70)
    print(f"  SCRAPED PIB ARTICLES & HYPERLINKS ({len(enriched)} Total Releases)")
    print("=" * 70)

    if relevant_items:
        print(f"\n--- UPSC RELEVANT ARTICLES ({len(relevant_items)}) ---")
        for idx, item in enumerate(relevant_items, 1):
            paper = item.get("paper", "UPSC")
            print(f"\n[{idx}] [{paper}] {item.get('headline')}")
            print(f"    Ministry: {item.get('ministry')}")
            if item.get("relevance_reason"):
                print(f"    Topic:    {item.get('relevance_reason')}")
            print(f"    PIB URL:  {item.get('url')}")

    if routine_items:
        print(f"\n--- OTHER SCRAPED PIB RELEASES ({len(routine_items)}) ---")
        for idx, item in enumerate(routine_items, 1):
            print(f"\n[{idx}] [Routine] {item.get('headline')}")
            print(f"    Ministry: {item.get('ministry')}")
            print(f"    PIB URL:  {item.get('url')}")
    print("\n" + "=" * 70 + "\n")

    # 3. Generate Documents & HTML Email Briefing
    excel_filename = f"PIB_UPSC_Daily_{date_code}.xlsx"
    docx_filename = f"PIB_UPSC_Daily_{date_code}.docx"
    email_html_filename = f"PIB_UPSC_Daily_{date_code}_email.html"
    
    excel_path = str(OUTPUT_DIR / excel_filename)
    docx_path = str(OUTPUT_DIR / docx_filename)
    email_html_path = str(OUTPUT_DIR / email_html_filename)

    excel_path = DocumentBuilder.generate_excel(enriched, excel_path, formatted_date)
    docx_path = DocumentBuilder.generate_docx(enriched, docx_path, formatted_date)

    from send_email import generate_email_html
    email_html_content = generate_email_html(enriched, date_code)
    with open(email_html_path, "w", encoding="utf-8") as f:
        f.write(email_html_content)

    files = {"xlsx": excel_path, "docx": docx_path, "email_html": email_html_path}
    if not all(Path(path).is_file() and Path(path).stat().st_size > 0 for path in files.values()):
        raise IncompleteRunError("Required output artifacts were not generated.")
    status.update(status="complete", files=files, run_type=run_type)

    print(f"[✓] Generated Excel: {excel_path}")
    print(f"[✓] Generated Word:       {docx_path}")
    print(f"[✓] Generated HTML Brief: {email_html_path}")
    print("=" * 60 + "\n")

    if open_files and sys.platform == "win32":
        try:
            os.startfile(docx_path)
        except Exception:
            pass

    return excel_path, docx_path, date_code, email_html_path, enriched


def install_windows_task(run_time: str = "23:00"):
    """Registers a daily task in Windows Task Scheduler using schtasks.exe."""
    task_name = "PIB_UPSC_Daily_Automation"
    python_exe = sys.executable
    script_path = str(Path(__file__).resolve())
    
    command = f'"{python_exe}" "{script_path}" --eod --skip-if-done --email'
    schtasks_cmd = [
        "schtasks", "/Create",
        "/SC", "DAILY",
        "/TN", task_name,
        "/TR", command,
        "/ST", run_time,
        "/F"  # force overwrite
    ]

    print(f"Creating Windows Scheduled Task: '{task_name}' at {run_time} daily...")
    res = subprocess.run(schtasks_cmd, capture_output=True, text=True)
    if res.returncode == 0:
        # Configure battery and wake settings using PowerShell
        ps_config = (
            f'$t = Get-ScheduledTask -TaskName "{task_name}"; '
            '$s = $t.Settings; '
            '$s.DisallowStartIfOnBatteries = $false; '
            '$s.StopIfGoingOnBatteries = $false; '
            '$s.StartWhenAvailable = $true; '
            '$s.WakeToRun = $true; '
            f'Set-ScheduledTask -TaskName "{task_name}" -Settings $s'
        )
        subprocess.run(["powershell", "-Command", ps_config], capture_output=True)
        print(f"[✓] Task successfully created! It will run automatically every day at {run_time}.")
        print("[✓] Configured: Runs on battery, wakes from sleep, and catches up if PC was off.")
    else:
        print(f"[!] Error creating scheduled task: {res.stderr}")


def run_scheduler_loop(run_time: str = "23:00"):
    """Simple in-process daemon that sleeps until target time every day."""
    print(f"[*] Starting local scheduler daemon. Job will run every day at {run_time} (24-hr format).")
    print("[*] Press Ctrl+C to stop.")
    
    while True:
        now = datetime.now()
        current_time_str = now.strftime("%H:%M")
        if current_time_str == run_time:
            print(f"[*] Scheduled time ({run_time}) reached. Triggering pipeline...")
            run_pipeline(target_date=date.today())
            print("[*] Sleeping for 65 seconds to prevent re-triggering...")
            time.sleep(65)
        time.sleep(20)


def main():
    parser = argparse.ArgumentParser(description="PIB UPSC Daily Headline Automation")
    parser.add_argument("--today", action="store_true", help="Run extraction for today")
    parser.add_argument("--eod", action="store_true", help="Target end-of-day bulletin (today if >=12:00, yesterday if <12:00)")
    parser.add_argument("--skip-if-done", action="store_true", help="Skip cleanly if EOD run for target date already completed")
    parser.add_argument("--date", type=str, help="Run extraction for specific date (YYYY-MM-DD)")
    parser.add_argument("--open", action="store_true", help="Automatically open generated DOCX on completion")
    parser.add_argument("--install-task", type=str, nargs="?", const="23:00", help="Install Windows Scheduled Task (default 23:00)")
    parser.add_argument("--daemon", type=str, nargs="?", const="23:00", help="Run local scheduler loop at time HH:MM (default 23:00)")
    parser.add_argument("--email", action="store_true", help="Dispatch generated files via email")
    parser.add_argument("--to", type=str, help="Comma-separated recipient email address(es)")

    args = parser.parse_args()

    if args.install_task:
        install_windows_task(args.install_task)
        return

    if args.daemon:
        run_scheduler_loop(args.daemon)
        return

    target = None
    run_type = "manual"
    if args.date:
        try:
            target = datetime.strptime(args.date, "%Y-%m-%d").date()
        except ValueError:
            print("[!] Invalid date format. Use YYYY-MM-DD (e.g. 2026-10-04).")
            sys.exit(2)
    elif args.eod:
        target = resolve_eod_date()
        run_type = resolve_eod_run_type()

    if args.skip_if_done and target and is_eod_completed(target):
        print(f"[✓] EOD bulletin for {target.isoformat()} is already complete. Skipping duplicate run.")
        github_output = os.environ.get("GITHUB_OUTPUT")
        if github_output:
            with open(github_output, "a", encoding="utf-8") as gh_out:
                gh_out.write("skipped=true\n")
                gh_out.write(f"date_code={target.isoformat()}\n")
        return

    try:
        res = run_pipeline(target_date=target, open_files=args.open, run_type=run_type)
    except RuntimeError as exc:
        print(f"[!] {exc}")
        sys.exit(1)
    excel_path, docx_path, result_date_code, email_html_path, enriched = res

    # Export generated file paths to GitHub Actions output if running in a runner
    github_output = os.environ.get("GITHUB_OUTPUT")
    if github_output and docx_path and excel_path:
        try:
            with open(github_output, "a", encoding="utf-8") as gh_out:
                gh_out.write("skipped=false\n")
                gh_out.write("status=complete\n")
                gh_out.write(f"manifest={OUTPUT_DIR / ('PIB_UPSC_Daily_' + result_date_code + '_status.json')}\n")
                gh_out.write(f"docx={docx_path}\n")
                gh_out.write(f"xlsx={excel_path}\n")
                gh_out.write(f"date_code={result_date_code}\n")
                gh_out.write(f"email_html={email_html_path}\n")
        except OSError as exc:
            raise RuntimeError("Could not publish current-run artifact paths to GitHub Actions.") from exc

    if (args.email or args.to) and (excel_path or docx_path):
        from send_email import send_daily_brief_email
        target_str = result_date_code if result_date_code else (target.strftime("%Y-%m-%d") if target else None)
        if not send_daily_brief_email(target_date=target_str, to_override=args.to, releases=enriched):
            sys.exit(1)


if __name__ == "__main__":
    main()
