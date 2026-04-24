#!/usr/bin/env python3
"""
Email Prioritization Script

Connects to Microsoft Outlook, reads unread emails, and uses Claude AI to:
  - Categorize each email as URGENT / REQUIRES_RESPONSE / USEFUL_INFO
  - Draft a response for urgent and actionable emails
  - Produce a daily action summary

Runs daily at a configurable time (default 08:00). Also supports --run-now flag.

Requirements: Windows + Microsoft Outlook installed (uses COM via pywin32).
"""

import os
import sys
import json
import time
import logging
import datetime
import webbrowser
import argparse
from pathlib import Path
from dataclasses import dataclass, field

import schedule
from dotenv import load_dotenv
import anthropic

try:
    import win32com.client
    OUTLOOK_AVAILABLE = True
except ImportError:
    OUTLOOK_AVAILABLE = False

load_dotenv()

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[
        logging.FileHandler("email_prioritizer.log"),
        logging.StreamHandler(sys.stdout),
    ],
)
logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Data model
# ---------------------------------------------------------------------------

@dataclass
class Email:
    subject: str
    sender: str
    sender_email: str
    received_time: datetime.datetime
    body: str
    entry_id: str = ""
    category: str = ""            # URGENT | REQUIRES_RESPONSE | USEFUL_INFO
    drafted_response: str = ""
    summary: str = ""
    action_items: list = field(default_factory=list)


# ---------------------------------------------------------------------------
# Outlook connector
# ---------------------------------------------------------------------------

class OutlookConnector:
    """Reads unread emails from the default Outlook inbox via COM (Windows only)."""

    def __init__(self):
        if not OUTLOOK_AVAILABLE:
            raise RuntimeError(
                "pywin32 is not installed or not running on Windows.\n"
                "Install with:  pip install pywin32"
            )
        self._outlook = None
        self._inbox = None

    def _connect(self):
        logger.info("Connecting to Outlook…")
        self._outlook = win32com.client.Dispatch("Outlook.Application")
        ns = self._outlook.GetNamespace("MAPI")
        self._inbox = ns.GetDefaultFolder(6)  # 6 = olFolderInbox
        logger.info("Connected to Outlook.")

    def get_unread_emails(self, max_emails: int = 50) -> list[Email]:
        if not self._inbox:
            self._connect()

        items = self._inbox.Items
        items.Sort("[ReceivedTime]", True)   # newest first

        emails: list[Email] = []
        for msg in items:
            if len(emails) >= max_emails:
                break
            try:
                if not msg.UnRead:
                    continue
                body = str(msg.Body or "")
                if len(body) > 3000:
                    body = body[:3000] + "\n[… truncated …]"
                emails.append(Email(
                    subject=str(msg.Subject or "(No Subject)"),
                    sender=str(msg.SenderName or "Unknown"),
                    sender_email=str(msg.SenderEmailAddress or ""),
                    received_time=msg.ReceivedTime,
                    body=body,
                    entry_id=str(msg.EntryID),
                ))
            except Exception as exc:
                logger.warning("Skipping message: %s", exc)

        logger.info("Found %d unread email(s).", len(emails))
        return emails


# ---------------------------------------------------------------------------
# AI analyser
# ---------------------------------------------------------------------------

class EmailAnalyzer:
    """Uses Claude to categorise emails and draft responses."""

    _PRIORITY = {"URGENT": 0, "REQUIRES_RESPONSE": 1, "USEFUL_INFO": 2}

    def __init__(self, api_key: str):
        self._client = anthropic.Anthropic(api_key=api_key)
        self._model = "claude-sonnet-4-6"

    def _analyze_single(self, email: Email) -> Email:
        prompt = f"""Analyse the email below and return ONLY valid JSON — no markdown fences.

From: {email.sender} <{email.sender_email}>
Subject: {email.subject}
Received: {email.received_time}

{email.body}

Classify it into exactly ONE category:
- URGENT           → immediate action required (hard deadline today, critical issue, emergency)
- REQUIRES_RESPONSE → a reply is needed but not today-critical (question, meeting invite, task)
- USEFUL_INFO       → read-only / informational (newsletter, notification, FYI)

Return this JSON structure (all keys required):
{{
  "category": "URGENT" | "REQUIRES_RESPONSE" | "USEFUL_INFO",
  "summary": "2-3 sentence summary of key points",
  "action_items": ["concise action 1", "concise action 2"],
  "drafted_response": "Full professional draft reply if URGENT or REQUIRES_RESPONSE, else empty string"
}}"""

        try:
            msg = self._client.messages.create(
                model=self._model,
                max_tokens=1024,
                messages=[{"role": "user", "content": prompt}],
            )
            raw = msg.content[0].text.strip()
            # Strip accidental markdown fences
            if raw.startswith("```"):
                raw = raw.split("```")[1]
                if raw.startswith("json"):
                    raw = raw[4:]
            data = json.loads(raw)
            email.category = data.get("category", "USEFUL_INFO")
            email.summary = data.get("summary", "")
            email.action_items = data.get("action_items", [])
            email.drafted_response = data.get("drafted_response", "")
        except json.JSONDecodeError as exc:
            logger.error("JSON parse error for '%s': %s", email.subject, exc)
            email.category = "USEFUL_INFO"
            email.summary = "Analysis could not be completed."
        except Exception as exc:
            logger.error("Analysis error for '%s': %s", email.subject, exc)
            email.category = "USEFUL_INFO"
            email.summary = f"Analysis failed: {exc}"
        return email

    def analyze_all(self, emails: list[Email]) -> list[Email]:
        results = []
        for i, email in enumerate(emails, 1):
            logger.info("Analysing %d/%d: %s", i, len(emails), email.subject[:60])
            results.append(self._analyze_single(email))
        results.sort(key=lambda e: self._PRIORITY.get(e.category, 9))
        return results

    def daily_action_plan(self, emails: list[Email]) -> str:
        if not emails:
            return "No unread emails to process today."

        lines = []
        for e in emails:
            lines.append(
                f"[{e.category}] {e.sender} — {e.subject}\n"
                f"  Summary: {e.summary}\n"
                f"  Actions: {', '.join(e.action_items) if e.action_items else 'none'}"
            )

        prompt = f"""Today is {datetime.date.today().strftime('%A, %-d %B %Y')}.

Below is a list of analysed emails. Write a concise, practical daily action plan with three sections:

1. Critical actions  (from URGENT emails — do these first)
2. Responses needed  (from REQUIRES_RESPONSE emails)
3. Good to know      (key points from USEFUL_INFO emails)

Finish with a one-sentence overall workload assessment.

Emails:
{chr(10).join(lines)}"""

        try:
            msg = self._client.messages.create(
                model=self._model,
                max_tokens=800,
                messages=[{"role": "user", "content": prompt}],
            )
            return msg.content[0].text.strip()
        except Exception as exc:
            logger.error("Daily plan generation failed: %s", exc)
            return "Could not generate daily action plan."


# ---------------------------------------------------------------------------
# Report generator
# ---------------------------------------------------------------------------

class ReportGenerator:

    _COLOURS = {
        "URGENT": "#e53935",
        "REQUIRES_RESPONSE": "#fb8c00",
        "USEFUL_INFO": "#1e88e5",
    }
    _ICONS = {
        "URGENT": "&#128680;",           # 🚨
        "REQUIRES_RESPONSE": "&#128236;", # 📬
        "USEFUL_INFO": "&#128203;",       # 📋
    }

    # ------------------------------------------------------------------
    # HTML
    # ------------------------------------------------------------------

    def save_html(self, emails: list[Email], action_plan: str, path: Path):
        date_str = datetime.date.today().strftime("%A, %-d %B %Y")
        urgent = [e for e in emails if e.category == "URGENT"]
        needs_reply = [e for e in emails if e.category == "REQUIRES_RESPONSE"]
        info = [e for e in emails if e.category == "USEFUL_INFO"]

        sections_html = ""
        for label, group in [
            ("Urgent", urgent),
            ("Requires Response", needs_reply),
            ("Useful Info", info),
        ]:
            if not group:
                continue
            cat_key = group[0].category
            colour = self._COLOURS[cat_key]
            icon = self._ICONS[cat_key]
            cards = "\n".join(self._email_card(e) for e in group)
            sections_html += f"""
        <section>
          <h2 style="color:{colour};">{icon} {label} ({len(group)})</h2>
          {cards}
        </section>"""

        action_plan_html = action_plan.replace("\n", "<br>")

        html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Email Priorities &ndash; {date_str}</title>
<style>
  *{{box-sizing:border-box;margin:0;padding:0}}
  body{{font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif;
        background:#f4f6f8;color:#222}}
  .wrap{{max-width:860px;margin:0 auto;padding:20px}}
  header{{background:#16213e;color:#fff;padding:22px 20px;border-radius:8px;margin-bottom:20px}}
  header h1{{font-size:1.5rem;margin-bottom:4px}}
  .date{{opacity:.65;font-size:.9rem}}
  .stats{{display:flex;gap:12px;margin-top:12px;flex-wrap:wrap}}
  .stat{{background:rgba(255,255,255,.15);padding:5px 14px;border-radius:20px;font-size:.82rem}}
  .plan{{background:#fff;border-radius:8px;padding:18px 20px;margin-bottom:22px;
         box-shadow:0 2px 6px rgba(0,0,0,.08)}}
  .plan h2{{margin-bottom:10px;color:#16213e}}
  .plan-body{{line-height:1.75;color:#444;font-size:.93rem}}
  section{{margin-bottom:22px}}
  section h2{{margin-bottom:10px;font-size:1.1rem}}
  .card{{background:#fff;border-radius:8px;padding:16px 18px;margin-bottom:10px;
         box-shadow:0 2px 6px rgba(0,0,0,.07)}}
  .card-header{{display:flex;justify-content:space-between;align-items:center;margin-bottom:6px}}
  .badge{{padding:3px 10px;border-radius:12px;color:#fff;font-size:.73rem;font-weight:700}}
  .ts{{font-size:.78rem;color:#aaa}}
  .subject{{font-size:1rem;font-weight:600;margin-bottom:4px;color:#16213e}}
  .from{{font-size:.82rem;color:#777;margin-bottom:8px}}
  .summary{{background:#f8f9fa;padding:9px 12px;border-radius:6px;
            font-size:.88rem;line-height:1.55;margin-bottom:8px}}
  ul.actions{{margin:0 0 8px 20px;font-size:.88rem;color:#555}}
  ul.actions li{{margin-bottom:3px}}
  .draft{{border:1px solid #e0e0e0;border-radius:6px;overflow:hidden;margin-top:8px}}
  .draft-title{{background:#f0f0f0;padding:7px 12px;font-size:.8rem;color:#666;font-weight:600}}
  .draft-body{{padding:12px;font-size:.87rem;line-height:1.6;color:#333;background:#fafafa}}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <h1>Email Priorities</h1>
    <div class="date">{date_str}</div>
    <div class="stats">
      <span class="stat">&#128680; Urgent: {len(urgent)}</span>
      <span class="stat">&#128236; Need reply: {len(needs_reply)}</span>
      <span class="stat">&#128203; Info: {len(info)}</span>
      <span class="stat">Total: {len(emails)}</span>
    </div>
  </header>

  <div class="plan">
    <h2>&#128197; Daily Action Plan</h2>
    <div class="plan-body">{action_plan_html}</div>
  </div>

  {sections_html}
</div>
</body>
</html>"""

        path.write_text(html, encoding="utf-8")
        logger.info("HTML report saved: %s", path)

    def _email_card(self, email: Email) -> str:
        colour = self._COLOURS.get(email.category, "#999")
        badge_label = email.category.replace("_", " ")
        try:
            ts = email.received_time.strftime("%-d %b %Y  %H:%M")
        except Exception:
            ts = str(email.received_time)

        actions_html = ""
        if email.action_items:
            items = "".join(f"<li>{item}</li>" for item in email.action_items)
            actions_html = f'<ul class="actions">{items}</ul>'

        draft_html = ""
        if email.drafted_response:
            body = (email.drafted_response
                    .replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                    .replace("\n", "<br>"))
            draft_html = (
                '<div class="draft">'
                '<div class="draft-title">Draft response</div>'
                f'<div class="draft-body">{body}</div>'
                "</div>"
            )

        subject = email.subject.replace("<", "&lt;").replace(">", "&gt;")
        sender = email.sender.replace("<", "&lt;").replace(">", "&gt;")
        sender_email = email.sender_email.replace("<", "&lt;").replace(">", "&gt;")
        summary = email.summary.replace("<", "&lt;").replace(">", "&gt;")

        return f"""<div class="card" style="border-left:4px solid {colour}">
  <div class="card-header">
    <span class="badge" style="background:{colour}">{badge_label}</span>
    <span class="ts">{ts}</span>
  </div>
  <div class="subject">{subject}</div>
  <div class="from">From: <strong>{sender}</strong> &lt;{sender_email}&gt;</div>
  <div class="summary">{summary}</div>
  {actions_html}
  {draft_html}
</div>"""

    # ------------------------------------------------------------------
    # Console
    # ------------------------------------------------------------------

    def print_console(self, emails: list[Email], action_plan: str):
        width = 64
        date_str = datetime.date.today().strftime("%A, %-d %B %Y")
        print("\n" + "=" * width)
        print(f"  EMAIL PRIORITIES  —  {date_str}")
        print("=" * width)

        buckets = [
            ("URGENT",            "🚨 URGENT"),
            ("REQUIRES_RESPONSE", "📬 REQUIRES RESPONSE"),
            ("USEFUL_INFO",       "📋 USEFUL INFO"),
        ]
        for cat, label in buckets:
            group = [e for e in emails if e.category == cat]
            if not group:
                continue
            print(f"\n{label} ({len(group)})")
            print("-" * 40)
            for e in group:
                print(f"  From:    {e.sender}")
                print(f"  Subject: {e.subject}")
                print(f"  Summary: {e.summary}")
                if e.action_items:
                    print(f"  Actions: {'; '.join(e.action_items)}")
                print()

        print("=" * width)
        print("  DAILY ACTION PLAN")
        print("=" * width)
        print(action_plan)
        print("=" * width + "\n")


# ---------------------------------------------------------------------------
# Orchestrator
# ---------------------------------------------------------------------------

class EmailPrioritizer:

    def __init__(self):
        api_key = os.getenv("ANTHROPIC_API_KEY", "")
        if not api_key:
            raise ValueError("ANTHROPIC_API_KEY is not set in environment / .env file.")

        self._run_time = os.getenv("RUN_TIME", "08:00")
        self._max_emails = int(os.getenv("MAX_EMAILS", "50"))
        self._output_dir = Path(os.getenv("OUTPUT_DIR", "reports"))
        self._open_browser = os.getenv("OPEN_REPORT", "true").lower() == "true"
        self._output_dir.mkdir(exist_ok=True)

        self._connector = OutlookConnector()
        self._analyzer = EmailAnalyzer(api_key)
        self._reporter = ReportGenerator()

    def run(self):
        logger.info("Starting email prioritisation run…")
        t0 = time.time()

        emails = self._connector.get_unread_emails(self._max_emails)
        if not emails:
            print("\nNo unread emails found — nothing to do.")
            return

        emails = self._analyzer.analyze_all(emails)
        plan = self._analyzer.daily_action_plan(emails)

        self._reporter.print_console(emails, plan)

        date_str = datetime.date.today().strftime("%Y-%m-%d")
        report_path = self._output_dir / f"email_priorities_{date_str}.html"
        self._reporter.save_html(emails, plan, report_path)

        if self._open_browser:
            webbrowser.open(report_path.as_uri())

        logger.info("Done in %.1fs — processed %d email(s).", time.time() - t0, len(emails))

    def run_on_schedule(self):
        logger.info("Scheduling daily run at %s…", self._run_time)
        schedule.every().day.at(self._run_time).do(self.run)
        print(f"Scheduled to run every day at {self._run_time}.  Press Ctrl+C to stop.")
        while True:
            schedule.run_pending()
            time.sleep(30)


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Outlook email prioritiser powered by Claude AI"
    )
    parser.add_argument(
        "--run-now",
        action="store_true",
        help="Process emails immediately instead of waiting for the scheduled time",
    )
    args = parser.parse_args()

    prioritizer = EmailPrioritizer()
    if args.run_now:
        prioritizer.run()
    else:
        prioritizer.run_on_schedule()


if __name__ == "__main__":
    main()
