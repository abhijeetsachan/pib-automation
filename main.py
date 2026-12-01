"""Main CLI entrypoint and orchestrator for PIB Daily UPSC Automation."""

import argparse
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


def run_pipeline(target_date: date = None, open_files: bool = False):
    target = target_date or date.today()
    manifest = OUTPUT_DIR / f"PIB_UPSC_Daily_{target.isoformat()}_status.json"
    with RunStatus(manifest, target) as status:
        return _run_pipeline(target, open_files, status, is_today_run=(target_date is None))


def _run_pipeline(target_date, open_files, status, is_today_run: bool = False):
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
    status.update(status="complete", files=files)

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
    
    command = f'"{python_exe}" "{script_path}" --today --email'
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
    if args.date:
        try:
            target = datetime.strptime(args.date, "%Y-%m-%d").date()
        except ValueError:
            print("[!] Invalid date format. Use YYYY-MM-DD (e.g. 2026-10-04).")
            sys.exit(2)

    try:
        res = run_pipeline(target_date=target, open_files=args.open)
    except RuntimeError as exc:
        print(f"[!] {exc}")
        sys.exit(1)
    excel_path, docx_path, result_date_code, email_html_path, enriched = res

    # Export generated file paths to GitHub Actions output if running in a runner
    github_output = os.environ.get("GITHUB_OUTPUT")
    if github_output and docx_path and excel_path:
        try:
            with open(github_output, "a", encoding="utf-8") as gh_out:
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
