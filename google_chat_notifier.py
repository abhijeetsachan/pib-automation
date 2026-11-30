"""
Google Chat Space Notifier for DPRCG Chhattisgarh Current Affairs
-----------------------------------------------------------------
Formats and dispatches high-yield DPRCG daily current affairs bulletins
and synthesized topics to a Google Chat Space via Incoming Webhook.
"""

import os
import sys
import json
import logging
from pathlib import Path
from typing import Dict, List, Optional
import requests

logger = logging.getLogger(__name__)
if not logger.handlers:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")

BASE_DIR = Path(__file__).resolve().parent

def load_env_file():
    """Loads environment variables from .env if present."""
    env_file = BASE_DIR / ".env"
    if env_file.exists():
        with open(env_file, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith("#") and "=" in line:
                    k, v = line.split("=", 1)
                    os.environ.setdefault(k.strip(), v.strip().strip("'\""))

load_env_file()


def chunk_text(text: str, max_chars: int = 3800) -> List[str]:
    """Splits long text into paragraph-preserving chunks for Google Chat (limit ~4000 chars)."""
    paragraphs = text.split("\n\n")
    chunks = []
    current = ""
    for para in paragraphs:
        if len(current) + len(para) + 2 > max_chars:
            if current:
                chunks.append(current.strip())
            current = para
        else:
            current = f"{current}\n\n{para}" if current else para
    if current.strip():
        chunks.append(current.strip())
    return chunks


def build_dprcg_card(display_date: str,
                     topics: List[Dict],
                     total_releases: int,
                     docx_filename: Optional[str] = None,
                     excel_filename: Optional[str] = None,
                     drive_folder_url: Optional[str] = None) -> Dict:
    """
    Constructs a rich Google Chat Card (CardsV2 format) summarizing
    the DPRCG CGPSC daily current affairs bulletin.
    """
    widgets = [
        {
            "decoratedText": {
                "topLabel": "Date & State",
                "text": f"<b>{display_date}</b> • Chhattisgarh State Current Affairs",
                "startIcon": {"knownIcon": "BOOKMARK"}
            }
        },
        {
            "decoratedText": {
                "topLabel": "Coverage & Yield",
                "text": f"<b>{len(topics)}</b> CGPSC Topics Synthesized from <b>{total_releases}</b> Official DPRCG Releases",
                "startIcon": {"knownIcon": "DESCRIPTION"}
            }
        },
        {"divider": {}}
    ]

    # Add each synthesized topic with paper badge and source link
    for idx, topic_info in enumerate(topics, start=1):
        title = topic_info.get("title") or topic_info.get("topic") or f"Topic {idx}"
        paper = topic_info.get("paper") or "CGPSC"
        why_in_news = topic_info.get("why_in_news") or ""
        url = topic_info.get("url") or (topic_info.get("urls", [None])[0] if topic_info.get("urls") else None)

        snippet = why_in_news[:220] + ("..." if len(why_in_news) > 220 else "") if why_in_news else ""

        text_content = f"<b>[{paper}] {title}</b>"
        if snippet:
            text_content += f"<br><font color=\"#555555\"><i>{snippet}</i></font>"

        item_widget = {
            "decoratedText": {
                "topLabel": f"Topic #{idx} • {paper}",
                "text": text_content,
                "wrapText": True
            }
        }
        if url:
            item_widget["decoratedText"]["button"] = {
                "text": "Source",
                "onClick": {"openLink": {"url": url}}
            }
        widgets.append(item_widget)

    # Artifact references section
    file_info = []
    if docx_filename:
        file_info.append(f"📄 Word Report: <code>{docx_filename}</code>")
    if excel_filename:
        file_info.append(f"📊 Excel Index: <code>{excel_filename}</code>")

    if file_info:
        widgets.append({"divider": {}})
        widgets.append({
            "decoratedText": {
                "topLabel": "Generated Artifacts",
                "text": "<br>".join(file_info),
                "startIcon": {"knownIcon": "TICKET"}
            }
        })

    # Optional Google Drive / Cloud Link Button
    if drive_folder_url:
        widgets.append({
            "buttonList": {
                "buttons": [
                    {
                        "text": "Open in Google Drive",
                        "onClick": {"openLink": {"url": drive_folder_url}}
                    }
                ]
            }
        })

    card = {
        "cardsV2": [
            {
                "cardId": f"dprcg-bulletin-{display_date}",
                "card": {
                    "header": {
                        "title": "DPRCG Chhattisgarh Daily Bulletin",
                        "subtitle": f"CGPSC Civil Services Daily Synthesis • {display_date}",
                        "imageUrl": "https://upload.wikimedia.org/wikipedia/commons/thumb/c/cd/Emblem_of_Chhattisgarh.svg/120px-Emblem_of_Chhattisgarh.svg.png",
                        "imageType": "CIRCLE"
                    },
                    "sections": [
                        {
                            "header": "High-Yield Current Affairs Summary",
                            "widgets": widgets
                        }
                    ]
                }
            }
        ]
    }
    return card


def send_dprcg_to_google_chat(webhook_url: Optional[str] = None,
                              target_date: Optional[str] = None,
                              docx_path: Optional[str] = None,
                              txt_path: Optional[str] = None,
                              excel_path: Optional[str] = None,
                              topics: Optional[List[Dict]] = None,
                              total_releases: int = 0,
                              post_full_text: bool = True) -> bool:
    """
    Sends DPRCG daily briefing card and optional full text bulletin to Google Chat Space.
    
    Args:
        webhook_url: Google Chat Incoming Webhook URL (defaults to GOOGLE_CHAT_WEBHOOK_URL env var).
        target_date: Display date string (e.g. '17-11-2026').
        docx_path: Absolute path to generated Word report.
        txt_path: Absolute path to generated plain text bulletin.
        excel_path: Absolute path to generated Excel report.
        topics: List of synthesized article summaries.
        total_releases: Total count of releases processed.
        post_full_text: If True and txt_path exists, posts the readable bulletin content in chat.

    Returns:
        bool: True if dispatched successfully, False otherwise.
    """
    url = webhook_url or os.environ.get("GOOGLE_CHAT_WEBHOOK_URL", "").strip()
    if not url:
        logger.error("[Google Chat] Missing GOOGLE_CHAT_WEBHOOK_URL in environment or .env file.")
        print("[!] Error: No Google Chat Webhook URL found. Set GOOGLE_CHAT_WEBHOOK_URL in .env.")
        return False

    display_date = target_date or "Today"
    docx_name = Path(docx_path).name if docx_path else None
    excel_name = Path(excel_path).name if excel_path else None
    drive_url = os.environ.get("GOOGLE_DRIVE_FOLDER_URL", "").strip() or None

    # Step 1: Send High-Yield Overview Card
    card_payload = build_dprcg_card(
        display_date=display_date,
        topics=topics or [],
        total_releases=total_releases,
        docx_filename=docx_name,
        excel_filename=excel_name,
        drive_folder_url=drive_url
    )

    try:
        logger.info("[Google Chat] Posting daily briefing card for %s...", display_date)
        resp = requests.post(url, json=card_payload, timeout=20)
        if resp.status_code not in (200, 201):
            logger.error("[Google Chat] Card webhook returned status %d: %s", resp.status_code, resp.text)
            return False
        logger.info("[Google Chat] Daily briefing card posted successfully!")
    except Exception as exc:
        logger.error("[Google Chat] Failed to post briefing card: %s", exc)
        return False

    # Step 2: Post Full Text Bulletin Content (readable directly in Google Chat)
    if post_full_text and txt_path and Path(txt_path).is_file():
        try:
            content = Path(txt_path).read_text(encoding="utf-8")
            chunks = chunk_text(content)
            logger.info("[Google Chat] Posting %d text sections of full bulletin...", len(chunks))
            for i, chunk in enumerate(chunks, start=1):
                msg_payload = {"text": f"📋 *[Bulletin Part {i}/{len(chunks)}] - {display_date}*\n\n{chunk}"}
                requests.post(url, json=msg_payload, timeout=20)
            logger.info("[Google Chat] Full text bulletin posted successfully.")
        except Exception as exc:
            logger.warning("[Google Chat] Could not post full text bulletin: %s", exc)

    return True


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="Forward DPRCG output files and summary to Google Chat.")
    parser.add_argument("--date", type=str, help="Target date in YYYY-MM-DD or DD-MM-YYYY format.")
    parser.add_argument("--webhook", type=str, help="Google Chat webhook URL override.")
    parser.add_argument("--no-full-text", action="store_true", help="Skip posting full text bulletin chunks.")
    args = parser.parse_args()

    date_str = args.date or "Today"
    base_out = BASE_DIR / "output" / "dprcg"

    # Auto-discover latest files if date not specified
    matched_dir = None
    if args.date:
        for candidate in (base_out / args.date, base_out / args.date.replace("-", "")):
            if candidate.is_dir():
                matched_dir = candidate
                break
    if not matched_dir and base_out.exists():
        subdirs = sorted([d for d in base_out.iterdir() if d.is_dir()], reverse=True)
        if subdirs:
            matched_dir = subdirs[0]
            date_str = matched_dir.name

    docx_f, txt_f, xlsx_f = None, None, None
    if matched_dir:
        docxs = list(matched_dir.glob("*.docx"))
        txts = list(matched_dir.glob("*.txt"))
        xlsxs = list(matched_dir.glob("*.xlsx"))
        docx_f = str(docxs[0]) if docxs else None
        txt_f = str(txts[0]) if txts else None
        xlsx_f = str(xlsxs[0]) if xlsxs else None

    success = send_dprcg_to_google_chat(
        webhook_url=args.webhook,
        target_date=date_str,
        docx_path=docx_f,
        txt_path=txt_f,
        excel_path=xlsx_f,
        topics=[],
        total_releases=0,
        post_full_text=not args.no_full_text
    )
    sys.exit(0 if success else 1)
