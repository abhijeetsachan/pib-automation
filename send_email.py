import os
import sys
import smtplib
import socket
from pathlib import Path
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from datetime import date, datetime, timedelta
from run_status import completed_files

# Ensure safe console output encoding on Windows
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

# Force IPv4 socket resolution to prevent dropped connections on Azure/GitHub Actions runners
_orig_getaddrinfo = socket.getaddrinfo
def _getaddrinfo_ipv4(host, port, family=0, type=0, proto=0, flags=0):
    res = _orig_getaddrinfo(host, port, socket.AF_INET, type, proto, flags)
    return res if res else _orig_getaddrinfo(host, port, family, type, proto, flags)
socket.getaddrinfo = _getaddrinfo_ipv4

# Ensure paths
BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "output"


def load_env_file():
    """Loads environment variables from .env file if it exists."""
    env_file = BASE_DIR / ".env"
    if env_file.exists():
        with open(env_file, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith("#") and "=" in line:
                    key, val = line.split("=", 1)
                    key = key.strip()
                    val = val.strip().strip("'\"")
                    if key not in os.environ:
                        os.environ[key] = val

def generate_email_html(releases: list, date_str: str) -> str:
    """Generates a rich, styled HTML email body listing scraped PIB articles with separate hyperlinked URLs."""
    relevant = [r for r in releases if r.get("is_relevant")]
    routine = [r for r in releases if not r.get("is_relevant")]

    paper_order = ["GS-1", "GS-2", "GS-3", "GS-4"]
    badge_colors = {
        "GS-1": ("#FEF3C7", "#92400E"),
        "GS-2": ("#DBEAFE", "#1E40AF"),
        "GS-3": ("#DCFCE7", "#166534"),
        "GS-4": ("#F3E8FF", "#6B21A8"),
    }

    relevant_html = ""
    if relevant:
        grouped = {p: [] for p in paper_order}
        for r in relevant:
            p = r.get("paper", "GS-3")
            if p not in grouped:
                grouped[p] = []
            grouped[p].append(r)

        for p in paper_order:
            items = grouped.get(p, [])
            if not items:
                continue
            bg_c, text_c = badge_colors.get(p, ("#E2E8F0", "#1E293B"))
            relevant_html += f"""
            <div style="margin-top: 18px; margin-bottom: 8px;">
              <span style="background-color: {bg_c}; color: {text_c}; font-weight: bold; font-size: 13px; padding: 4px 10px; border-radius: 4px; display: inline-block;">
                {p} Articles ({len(items)})
              </span>
            </div>
            """
            for idx, item in enumerate(items, 1):
                headline = str(item.get("headline", "")).replace("<", "&lt;").replace(">", "&gt;")
                ministry = str(item.get("ministry", "")).replace("<", "&lt;").replace(">", "&gt;")
                url = item.get("url", "")
                reason = str(item.get("relevance_reason", "")).replace("<", "&lt;").replace(">", "&gt;")
                tags = ", ".join(item.get("tags", []))

                relevant_html += f"""
                <div style="background-color: #FFFFFF; border: 1px solid #E2E8F0; border-left: 4px solid #2563EB; border-radius: 6px; padding: 12px 16px; margin-bottom: 12px;">
                  <div style="font-size: 14.5px; font-weight: bold; color: #0F172A; line-height: 1.4;">
                    {idx}. <a href="{url}" target="_blank" style="color: #1E3A8A; text-decoration: none;">{headline}</a>
                  </div>
                  <div style="font-size: 12px; color: #64748B; margin-top: 4px;">
                    <b>Ministry:</b> {ministry} {f'| <b>Keywords:</b> {tags}' if tags else ''}
                  </div>
                  {f'<div style="font-size: 12px; color: #1E40AF; margin-top: 3px; font-weight: 500;"><b>UPSC Alignment:</b> {reason}</div>' if reason else ''}
                  <div style="font-size: 12px; margin-top: 6px; padding-top: 6px; border-top: 1px dashed #E2E8F0; word-break: break-all;">
                    🔗 <b>Official PIB URL:</b> <a href="{url}" target="_blank" style="color: #0284C7; text-decoration: underline;">{url}</a>
                  </div>
                </div>
                """
    else:
        relevant_html = """
        <div style="background-color: #F8FAFC; border: 1px dashed #CBD5E1; border-radius: 6px; padding: 14px; text-align: center; color: #64748B; font-size: 13px; margin: 15px 0;">
          No releases published so far today match core UPSC CSE criteria. All routine releases are logged below.
        </div>
        """

    routine_html = ""
    if routine:
        routine_items_html = ""
        for idx, item in enumerate(routine, 1):
            headline = str(item.get("headline", "")).replace("<", "&lt;").replace(">", "&gt;")
            ministry = str(item.get("ministry", "")).replace("<", "&lt;").replace(">", "&gt;")
            url = item.get("url", "")
            routine_items_html += f"""
            <li style="margin-bottom: 10px; font-size: 13px; line-height: 1.4;">
              <a href="{url}" target="_blank" style="color: #0F172A; text-decoration: none; font-weight: 600;">{headline}</a><br/>
              <span style="color: #64748B; font-size: 12px;">Ministry: {ministry}</span><br/>
              <span style="font-size: 12px;">🔗 PIB URL: <a href="{url}" target="_blank" style="color: #0284C7; text-decoration: underline;">{url}</a></span>
            </li>
            """
        routine_html = f"""
        <div style="margin-top: 25px; background-color: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px; padding: 14px 18px;">
          <h4 style="margin: 0 0 10px 0; color: #475569; font-size: 14px;">
            📋 Other Scraped PIB Releases (Routine / Non-UPSC) ({len(routine)})
          </h4>
          <ol style="margin: 0; padding-left: 20px; color: #334155;">
            {routine_items_html}
          </ol>
        </div>
        """

    return f"""<!DOCTYPE html>
<html>
  <head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
  </head>
  <body style="font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; color: #1E293B; line-height: 1.5; margin: 0; padding: 12px; background-color: #F1F5F9;">
    <div style="max-width: 680px; margin: 0 auto; background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 10px; overflow: hidden; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.05);">
      
      <!-- Banner -->
      <div style="background: linear-gradient(135deg, #0F172A 0%, #1E3A8A 100%); color: #FFFFFF; padding: 20px 24px;">
        <h2 style="margin: 0; font-size: 20px; font-weight: 700; color: #FFFFFF;">🇮🇳 PIB Daily UPSC Intelligence</h2>
        <p style="margin: 4px 0 0 0; font-size: 13px; color: #93C5FD;">Date: {date_str} | Civil Services Examination (GS 1-4)</p>
      </div>

      <!-- Main Body -->
      <div style="padding: 20px 24px;">
        <p style="margin: 0 0 12px 0; font-size: 14px;">Hello,</p>
        <p style="margin: 0 0 16px 0; font-size: 14px; color: #334155;">
          Your automated PIB briefing for <b>{date_str}</b> has been compiled. Below are the scraped articles with their official hyperlinked URLs, categorized for UPSC CSE preparation.
        </p>

        <!-- Stats Box -->
        <div style="background-color: #EFF6FF; border-left: 4px solid #2563EB; border-radius: 4px; padding: 10px 14px; margin-bottom: 20px; font-size: 13px; color: #1E40AF;">
          <b>Daily Summary:</b> {len(releases)} Total Releases Scraped | <b>{len(relevant)} UPSC Relevant</b> | {len(routine)} Filtered Routine Notices
        </div>

        <!-- Relevant Articles Section -->
        <h3 style="margin: 16px 0 8px 0; font-size: 16px; color: #1E3A8A; border-bottom: 2px solid #DBEAFE; padding-bottom: 6px;">
          📚 UPSC Relevant PIB Articles
        </h3>
        {relevant_html}

        <!-- Other Scraped Releases Section -->
        {routine_html}

        <!-- Attachments Reminder -->
        <div style="background-color: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px; padding: 12px 16px; margin-top: 24px;">
          <p style="margin: 0; font-weight: bold; font-size: 13px; color: #1E40AF;">Attached Documents:</p>
          <ul style="margin: 6px 0 0 0; padding-left: 20px; font-size: 12.5px; color: #475569;">
            <li><b>Word Brief (.docx)</b>: Full formatted executive summaries with syllabus mapping.</li>
            <li><b>Excel Tracker (.xlsx)</b>: Color-coded tracker sheet with audit logs and direct links.</li>
          </ul>
        </div>

        <p style="color: #94A3B8; font-size: 12px; margin-top: 20px; text-align: center;">
          Automated dispatch from PIB UPSC GitHub Automation runner by Abhijeet
        </p>
      </div>
    </div>
  </body>
</html>"""


def generate_dprcg_email_html(articles: list, display_date: str, total_releases: int = 0) -> str:
    """Generates an authoritative, beautifully formatted HTML email body for DPRCG daily current affairs."""
    articles_html = ""
    for idx, art in enumerate(articles, 1):
        title = str(art.get("title", f"Topic {idx}")).replace("<", "&lt;").replace(">", "&gt;")
        why_in_news = str(art.get("why_in_news", "")).replace("<", "&lt;").replace(">", "&gt;")
        why_bullets = art.get("why_in_news_bullets", [])
        sections = art.get("sections", [])
        syllabus = art.get("syllabus_topics", [])
        urls = art.get("urls", [])
        source_url = urls[0] if urls else ""

        # Key Points bullets
        key_points_html = ""
        for sec in sections:
            sec_heading = sec.get("heading", "Key Points")
            items = sec.get("items", [])
            item_lis = ""
            for itm in items:
                lbl = itm.get("label", "")
                txt = itm.get("text", "")
                if lbl and txt:
                    item_lis += f"<li style='margin-bottom: 6px;'><b>{lbl}:</b> {txt}</li>"
                elif txt:
                    item_lis += f"<li style='margin-bottom: 6px;'>{txt}</li>"
            if item_lis:
                key_points_html += f"""
                <div style='margin-top: 8px;'>
                  <span style='font-size: 13px; font-weight: bold; color: #1E3A8A;'>{sec_heading}</span>
                  <ul style='margin: 4px 0 8px 0; padding-left: 20px; font-size: 13px; color: #334155;'>
                    {item_lis}
                  </ul>
                </div>
                """

        why_html = ""
        if why_in_news:
            why_html = f"<p style='margin: 6px 0; font-size: 13.5px; color: #1E293B;'>{why_in_news}</p>"
        if why_bullets:
            why_lis = "".join(f"<li style='margin-bottom: 4px;'>{b}</li>" for b in why_bullets)
            why_html += f"<ul style='margin: 4px 0 8px 0; padding-left: 20px; font-size: 13px; color: #475569;'>{why_lis}</ul>"

        read_more_html = ""
        if syllabus:
            syl_str = " | ".join(syllabus)
            read_more_html = f"""
            <div style='background-color: #F1F5F9; border-radius: 4px; padding: 6px 10px; margin-top: 8px; font-size: 12px; color: #475569;'>
              <b>📖 Read More (CGPSC Syllabus):</b> {syl_str}
            </div>
            """

        source_link_html = ""
        if source_url:
            source_link_html = f"""
            <div style='font-size: 12px; margin-top: 8px; padding-top: 6px; border-top: 1px dashed #E2E8F0; word-break: break-all;'>
              🔗 <b>Official DPRCG Source:</b> <a href='{source_url}' target='_blank' style='color: #0284C7; text-decoration: underline;'>{source_url}</a>
            </div>
            """

        articles_html += f"""
        <div style="background-color: #FFFFFF; border: 1px solid #E2E8F0; border-left: 4px solid #059669; border-radius: 6px; padding: 14px 18px; margin-bottom: 16px;">
          <div style="font-size: 15.5px; font-weight: bold; color: #064E3B; line-height: 1.4;">
            {idx}. {title}
          </div>
          <div style="margin-top: 8px;">
            <span style="font-size: 12.5px; font-weight: bold; color: #047857; text-transform: uppercase; letter-spacing: 0.5px;">Why in News?</span>
            {why_html}
          </div>
          {key_points_html}
          {read_more_html}
          {source_link_html}
        </div>
        """

    return f"""<!DOCTYPE html>
<html>
  <head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
  </head>
  <body style="font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; color: #1E293B; line-height: 1.5; margin: 0; padding: 12px; background-color: #F1F5F9;">
    <div style="max-width: 720px; margin: 0 auto; background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 10px; overflow: hidden; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.05);">
      
      <!-- Banner -->
      <div style="background: linear-gradient(135deg, #064E3B 0%, #047857 50%, #059669 100%); color: #FFFFFF; padding: 22px 24px;">
        <h2 style="margin: 0; font-size: 21px; font-weight: 700; color: #FFFFFF;">🇮🇳 DPRCG Chhattisgarh Daily Current Affairs</h2>
        <p style="margin: 4px 0 0 0; font-size: 13.5px; color: #A7F3D0;">Date: {display_date} | CGPSC State Civil Services Examination</p>
      </div>

      <!-- Main Body -->
      <div style="padding: 20px 24px;">
        <p style="margin: 0 0 12px 0; font-size: 14px;">Hello,</p>
        <p style="margin: 0 0 16px 0; font-size: 14px; color: #334155;">
          Your automated DPRCG Chhattisgarh current affairs briefing for <b>{display_date}</b> has been synthesized using Google Gemini 3.8 Flash. Below is the structured briefing ready for revision.
        </p>

        <!-- Stats Box -->
        <div style="background-color: #ECFDF5; border-left: 4px solid #059669; border-radius: 4px; padding: 10px 14px; margin-bottom: 20px; font-size: 13px; color: #065F46;">
          <b>Daily Overview:</b> {total_releases} DPRCG Releases Scraped | <b>{len(articles)} High-Yield CGPSC Topics Synthesized</b>
        </div>

        <!-- Articles -->
        <h3 style="margin: 16px 0 12px 0; font-size: 16px; color: #064E3B; border-bottom: 2px solid #A7F3D0; padding-bottom: 6px;">
          📖 Synthesized CGPSC Current Affairs Bulletin
        </h3>
        {articles_html}

        <!-- Attachments Reminder -->
        <div style="background-color: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px; padding: 14px 18px; margin-top: 24px;">
          <p style="margin: 0; font-weight: bold; font-size: 13.5px; color: #065F46;">📎 Attached Daily Output Files:</p>
          <ul style="margin: 8px 0 0 0; padding-left: 20px; font-size: 13px; color: #475569;">
            <li><b>Master Word Report (.docx)</b>: Full formatted reference current affairs document with syllabus topics.</li>
            <li><b>Excel Index Tracker (.xlsx)</b>: Complete audit log with releases, ministries, and hyperlinks.</li>
            <li><b>Master Plain Text (.txt)</b>: Consolidated text bulletin for quick reading.</li>
          </ul>
        </div>

        <p style="color: #94A3B8; font-size: 12px; margin-top: 22px; text-align: center;">
          Automated dispatch from DPRCG Current Affairs Engine • Government of Chhattisgarh
        </p>
      </div>
    </div>
  </body>
</html>"""


def send_dprcg_daily_email(target_date: str = None, to_override: str = None,
                           synthesized_articles: list = None, processed_releases: list = None) -> bool:
    """
    Sends DPRCG generated Word (.docx), Excel (.xlsx), and Text (.txt) files
    plus a rich HTML bulletin to one or multiple recipients.
    """
    load_env_file()
    mail_user = os.environ.get("MAIL_USERNAME", "").strip()
    mail_pass = os.environ.get("MAIL_PASSWORD", "").strip()
    mail_to = (to_override or os.environ.get("MAIL_TO") or mail_user).strip()

    if not mail_user or not mail_pass:
        print("[!] Email credentials (MAIL_USERNAME / MAIL_PASSWORD) not configured in .env.")
        return False

    # Determine date
    dt = date.today()
    if target_date:
        for fmt in ("%Y-%m-%d", "%d-%m-%Y"):
            try:
                dt = datetime.strptime(target_date, fmt).date()
                break
            except ValueError:
                pass

    date_str = dt.strftime("%Y-%m-%d")
    display_date = dt.strftime("%d-%m-%Y")

    # Locate DPRCG files
    dprcg_base = BASE_DIR / "output" / "dprcg"
    dprcg_dir = dprcg_base / date_str
    if not dprcg_dir.exists():
        candidates = sorted([d for d in dprcg_base.iterdir() if d.is_dir()], reverse=True) if dprcg_base.exists() else []
        if candidates:
            dprcg_dir = candidates[0]
            date_str = dprcg_dir.name
            try:
                dt = datetime.strptime(date_str, "%Y-%m-%d").date()
                display_date = dt.strftime("%d-%m-%Y")
            except ValueError:
                display_date = date_str

    docx_file = dprcg_dir / f"{display_date}.docx"
    xlsx_file = dprcg_dir / f"DPRCG_CGPSC_Daily_{date_str}.xlsx"
    txt_file = dprcg_dir / f"{display_date}.txt"

    # Message creation
    msg = MIMEMultipart()
    msg["From"] = f"DPRCG CGPSC Automation <{mail_user}>"
    msg["To"] = mail_to
    msg["Subject"] = f"🇮🇳 DPRCG Chhattisgarh Current Affairs Daily Bulletin - {display_date}"

    # Generate HTML body
    total_rel = len(processed_releases) if processed_releases else 0
    articles = synthesized_articles or []
    html_content = generate_dprcg_email_html(articles, display_date, total_rel)
    msg.attach(MIMEText(html_content, "html"))

    # Attach all available files
    attachments = [f for f in (docx_file, xlsx_file, txt_file) if f.is_file() and f.stat().st_size > 0]
    for filepath in attachments:
        try:
            with open(filepath, "rb") as f:
                part = MIMEBase("application", "octet-stream")
                part.set_payload(f.read())
                encoders.encode_base64(part)
                part.add_header("Content-Disposition", f'attachment; filename="{filepath.name}"')
                msg.attach(part)
                print(f"[+] Attached: {filepath.name}")
        except OSError as exc:
            print(f"[!] Warning: Could not attach {filepath.name}: {exc}")

    # Dispatch via Gmail SMTP
    ports_to_try = [
        (587, False),  # Port 587 with STARTTLS
        (465, True)    # Port 465 with direct SSL
    ]

    sent = False
    clean_pass = mail_pass.replace(" ", "")
    recipients = [r.strip() for r in mail_to.split(",") if r.strip()]

    for port, use_ssl in ports_to_try:
        try:
            print(f"[*] Connecting to smtp.gmail.com on port {port} to dispatch DPRCG email to {mail_to}...")
            if use_ssl:
                server = smtplib.SMTP_SSL("smtp.gmail.com", port, timeout=25)
            else:
                server = smtplib.SMTP("smtp.gmail.com", port, timeout=25)
                server.ehlo()
                server.starttls()
                server.ehlo()

            server.login(mail_user, clean_pass)
            server.send_message(msg, to_addrs=recipients)
            server.quit()
            print(f"[OK] DPRCG Daily Email delivered to {len(recipients)} recipient(s): {', '.join(recipients)} via port {port}!")
            sent = True
            break
        except Exception as err:
            print(f"[!] Attempt on port {port} failed: {err}")

    return sent


def send_daily_brief_email(target_date: str = None, to_override: str = None, releases: list = None):
    """
    Sends today's generated Word (.docx) and Excel (.xlsx) files to one or multiple recipients.
    Recipients can be comma-separated: 'user1@gmail.com, user2@gmail.com'.
    """
    load_env_file()

    mail_user = os.environ.get("MAIL_USERNAME", "").strip()
    mail_pass = os.environ.get("MAIL_PASSWORD", "").strip()
    mail_to = (to_override or os.environ.get("MAIL_TO") or mail_user).strip()

    if not mail_user or not mail_pass:
        print("[!] Email credentials (MAIL_USERNAME / MAIL_PASSWORD) not configured.")
        print("    Configure them in your .env file or environment variables.")
        return False

    date_str = target_date if target_date else date.today().strftime("%Y-%m-%d")
    
    # Only use exact artifacts from one completed run. Archived files and
    # numbered lock fallbacks must never be combined through glob discovery.
    manifest = OUTPUT_DIR / f"PIB_UPSC_Daily_{date_str}_status.json"
    files = completed_files(manifest, date_str)
    docx_file, xlsx_file = files["docx"], files["xlsx"]

    # Create message
    msg = MIMEMultipart()
    msg["From"] = f"PIB UPSC Automation <{mail_user}>"
    msg["To"] = mail_to
    msg["Subject"] = f"🇮🇳 PIB UPSC Daily Compilation - {date_str}"

    # Keep the message body and attachments from the same completed run.
    # The releases argument remains accepted for existing callers.
    html_file = files["email_html"]
    html_body = html_file.read_text(encoding="utf-8")
    if not html_body.strip():
        raise RuntimeError("Current run's email briefing is empty; dispatch cancelled.")
    msg.attach(MIMEText(html_body, "html"))

    # Attach files
    for filepath in [docx_file, xlsx_file]:
        try:
            with open(filepath, "rb") as f:
                part = MIMEBase("application", "octet-stream")
                part.set_payload(f.read())
                encoders.encode_base64(part)
                part.add_header("Content-Disposition", f'attachment; filename="{filepath.name}"')
                msg.attach(part)
                print(f"[+] Attached: {filepath.name}")
        except OSError as exc:
            raise RuntimeError(f"Cannot attach required report {filepath.name}; email cancelled.") from exc

    # Dispatch via Gmail SMTP (Port 587 STARTTLS is universally allowed on cloud runners)
    ports_to_try = [
        (587, False),  # Port 587 with STARTTLS (Primary for cloud VMs)
        (465, True)    # Port 465 with direct SSL (Fallback)
    ]
    
    sent_successfully = False
    last_error = None

    for port, use_ssl in ports_to_try:
        try:
            print(f"[*] Connecting to smtp.gmail.com on port {port} (SSL={use_ssl}) to send to {mail_to}...")
            if use_ssl:
                server = smtplib.SMTP_SSL("smtp.gmail.com", port, timeout=25)
            else:
                server = smtplib.SMTP("smtp.gmail.com", port, timeout=25)
                server.ehlo()
                server.starttls()
                server.ehlo()

            # Clean password of any spaces
            clean_pass = mail_pass.replace(" ", "")
            server.login(mail_user, clean_pass)
            recipients = [r.strip() for r in mail_to.split(",") if r.strip()]
            server.send_message(msg, to_addrs=recipients)
            server.quit()
            print(f"[OK] Email successfully delivered to {len(recipients)} recipient(s): {', '.join(recipients)} via port {port}!")
            sent_successfully = True
            break
        except Exception as err:
            last_error = err
            print(f"[!] Attempt on port {port} failed: {err}")

    if not sent_successfully:
        print(f"[X] Could not send email via any port. Last error: {last_error}")
        sys.exit(1)

    return True


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="PIB / DPRCG Daily Email Dispatcher")
    parser.add_argument("--date", type=str, help="Target date YYYY-MM-DD or DD-MM-YYYY")
    parser.add_argument("--to", type=str, help="Recipient email address(es), comma-separated")
    parser.add_argument("--dprcg", action="store_true", help="Send DPRCG daily briefing instead of PIB")
    args = parser.parse_args()

    if args.dprcg:
        send_dprcg_daily_email(target_date=args.date, to_override=args.to)
    else:
        send_daily_brief_email(target_date=args.date, to_override=args.to)
