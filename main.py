import win32com.client
import ollama
import datetime
import re
import os
import sys
import requests
import logging
from docx import Document
from docx.shared import Pt
from dotenv import load_dotenv

# --- INITIALIZATION ---
load_dotenv()
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Configuration from .env
TELEGRAM_TOKEN = os.getenv("TELEGRAM_TOKEN")
TELEGRAM_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID")
OUTPUT_DIR = os.getenv("OUTPUT_DIR") or os.path.join(BASE_DIR, "reports")
TEMPLATE_PATH = os.path.join(BASE_DIR, "templates", "pmo_standard.txt")  # Edit this file to change the summary
MODEL_NAME = "gemma3:4b"
OLLAMA_URL = "http://127.0.0.1:11434"  # Fixed to this machine so email text can't go to a remote server
LOOKBACK_DAYS = 7        # Emails to summarise
NO_REPLY_DAYS = 7        # A sent email is "waiting" after this many days with no reply
FOLLOW_UP_MAX_DAYS = 30  # Stop chasing sent emails older than this

# Automatic responses, which don't count as a reply
AUTO_REPLY_CLASSES = ("REPORT.", "IPM.Note.Rules.OofTemplate", "IPM.Note.Rules.ExternalOofTemplate")

# Logging Setup
logging.basicConfig(
    filename='pipeline.log',
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

def clean_body(text):
    """Strip signatures and email thread history."""
    patterns = [r"From:", r"-----Original Message-----", r"________________________________", r"On.*wrote:"]
    for pattern in patterns:
        text = re.split(pattern, text, flags=re.IGNORECASE)[0]
    return text.strip()

def items_since(folder, date_field, cutoff):
    """Yield (time, item) from a folder, newest first, back to the cutoff.

    Compares dates in Python. Outlook reads the dates in a filter string by the
    Windows regional settings, so a month-first date fails on a day-first PC.
    """
    items = folder.Items
    items.Sort(f"[{date_field}]", True)
    for msg in items:
        try:
            # pywin32 labels Outlook's local time as UTC, so drop the label
            when = getattr(msg, date_field).replace(tzinfo=None)
        except Exception:
            continue  # Some items, such as delivery reports, have no such date
        if when < cutoff:
            break
        yield when, msg

def with_subfolders(folder):
    yield folder
    for sub in folder.Folders:
        yield from with_subfolders(sub)

def conversation_key(msg):
    return msg.ConversationID or msg.ConversationTopic

def describe(msg, ref, kind, target):
    return {
        "id": ref,
        "type": kind,
        "entry_id": msg.EntryID,
        "target": target,
        "subject": msg.Subject or "(no subject)",
        "body": clean_body(msg.Body or "")
    }

def find_waiting(sent, last_reply, now):
    """Return the sent emails that still need a reply.

    Only the latest email sent in each conversation counts, and only a reply
    that arrived after it. Meeting invites and responses are ignored.
    """
    waiting = []
    seen = set()
    for when, msg in sent:  # Newest first
        if not msg.MessageClass.startswith("IPM.Note"):
            continue
        key = conversation_key(msg)
        if key in seen:
            continue
        seen.add(key)
        if when > now - datetime.timedelta(days=NO_REPLY_DAYS):
            continue
        if key in last_reply and last_reply[key] >= when:
            continue
        waiting.append({
            "id": f"W{len(waiting)+1}",
            "entry_id": msg.EntryID,
            "target": msg.To,
            "subject": msg.Subject or "(no subject)",
            "sent": when,
            "days": (now - when).days
        })
    return waiting

def open_outlook():
    logging.info("Accessing Outlook MAPI...")
    try:
        return win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    except Exception as e:
        raise RuntimeError(
            "Classic Outlook could not be opened. Check that it is installed and set up on this PC. "
            f"The new Outlook will not work. ({e})"
        ) from e

def get_pmo_data(now=None):
    """Return (emails to summarise, sent emails still waiting for a reply)."""
    outlook = open_outlook()
    inbox = outlook.GetDefaultFolder(6)
    sent_folder = outlook.GetDefaultFolder(5)

    now = now or datetime.datetime.now()
    summary_cutoff = now - datetime.timedelta(days=LOOKBACK_DAYS)
    follow_up_cutoff = now - datetime.timedelta(days=FOLLOW_UP_MAX_DAYS)

    # Latest reply in each conversation, including mail filed under the Inbox
    last_reply = {}
    for folder in with_subfolders(inbox):
        for when, msg in items_since(folder, "ReceivedTime", follow_up_cutoff):
            if msg.MessageClass.startswith(AUTO_REPLY_CLASSES):
                continue
            key = conversation_key(msg)
            last_reply[key] = max(when, last_reply.get(key, when))

    sent = list(items_since(sent_folder, "SentOn", follow_up_cutoff))
    waiting = find_waiting(sent, last_reply, now)

    email_data = []
    skipped = 0

    for i, (when, msg) in enumerate(sent):
        if when < summary_cutoff:
            break
        try:
            email_data.append(describe(msg, f"S{i+1}", "SENT", msg.To))
        except Exception:
            skipped += 1

    for i, (_, msg) in enumerate(items_since(inbox, "ReceivedTime", summary_cutoff)):
        try:
            email_data.append(describe(msg, f"I{i+1}", "INBOX", msg.SenderName))
        except Exception:
            skipped += 1

    if skipped:
        logging.warning(f"{skipped} emails could not be read and are missing from the summary.")

    return email_data, waiting

def generate_summary(data):
    """Sends context to Gemma 3 with PMO instructions."""
    logging.info(f"Querying {MODEL_NAME}...")
    
    context_list = []
    for e in data:
        context_list.append(f"SOURCE [{e['id']}] {e['type']}\nFrom/To: {e['target']}\nSubj: {e['subject']}\nBody: {e['body'][:800]}")
    
    context_str = "\n---\n".join(context_list)

    with open(TEMPLATE_PATH, encoding="utf-8") as f:
        prompt = f"{f.read().strip()}\n\nDATA:\n{context_str}"

    # trust_env=False also stops a proxy setting from carrying the text elsewhere
    client = ollama.Client(host=OLLAMA_URL, trust_env=False)
    response = client.chat(model=MODEL_NAME, messages=[
        {'role': 'system', 'content': 'You are a silent, formal PM reporting tool.'},
        {'role': 'user', 'content': prompt}
    ])
    return response['message']['content']

def save_report(summary, data, waiting):
    """Saves to Word with a detailed EntryID Audit Table."""
    if not os.path.exists(OUTPUT_DIR):
        os.makedirs(OUTPUT_DIR)
        
    doc = Document()
    doc.add_heading(f'PM Intelligence Report: {datetime.date.today()}', 0)

    doc.add_heading(f'Waiting for a reply ({NO_REPLY_DAYS} days or more)', level=1)
    for w in waiting:
        sent_date = f"{w['sent'].day} {w['sent']:%b %Y}"
        doc.add_paragraph(
            f"[{w['id']}] {w['subject']}. To: {w['target']}. Sent {sent_date}, {w['days']} days ago.",
            style='List Bullet'
        )
    if not waiting:
        doc.add_paragraph("Nothing is waiting.")

    doc.add_heading('AI summary', level=1)
    doc.add_paragraph(summary)
    
    doc.add_page_break()
    doc.add_heading('Audit Trail: EntryID Reference', level=1)
    table = doc.add_table(rows=1, cols=3)
    table.style = 'Table Grid'
    
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'Ref'
    hdr_cells[1].text = 'Subject'
    hdr_cells[2].text = 'MAPI EntryID'

    for e in waiting + data:
        row = table.add_row().cells
        row[0].text = e['id']
        row[1].text = e['subject'][:50]
        # EntryIDs are long; use small font
        run = row[2].paragraphs[0].add_run(e['entry_id'])
        run.font.size = Pt(7)

    path = os.path.join(OUTPUT_DIR, f"Summary_{datetime.date.today()}.docx")
    doc.save(path)
    logging.info(f"Report saved to {path}")
    return path

def notify_telegram(email_count, waiting_count):
    """Say that the report is ready. Sends counts only, never email content."""
    if not (TELEGRAM_TOKEN and TELEGRAM_CHAT_ID):
        logging.info("Telegram is not set up. Skipping notification.")
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendMessage"
    text = (
        f"Daily report ready. {email_count} emails summarised, "
        f"{waiting_count} waiting for a reply. Open the Word report on your computer."
    )
    try:
        r = requests.post(url, data={"chat_id": TELEGRAM_CHAT_ID, "text": text}, timeout=10)
        r.raise_for_status()
        logging.info("Telegram notification successful.")
    except requests.RequestException as e:
        # Never log the error itself: its text contains the URL, which holds the bot token
        status = e.response.status_code if e.response is not None else "no response"
        logging.error(f"Telegram failed: {type(e).__name__} ({status})")

def main():
    """Run the daily report. Returns 0, or 1 if it failed."""
    try:
        if datetime.datetime.today().weekday() >= 5:
            logging.info("Weekend detected. Skipping execution.")
            print("It's the weekend, so no report was made.")
            return 0

        email_data, waiting = get_pmo_data()
        if not email_data and not waiting:
            logging.info("No emails found in lookback period.")
            print("No emails to report on.")
            return 0

        summary = generate_summary(email_data) if email_data else f"No emails in the last {LOOKBACK_DAYS} days."
        path = save_report(summary, email_data, waiting)
        notify_telegram(len(email_data), len(waiting))
        print(f"Report saved to {path}")
        return 0

    except Exception as e:
        logging.critical(f"Pipeline crashed: {e}")
        print(f"No report was made. {e}")
        return 1

if __name__ == "__main__":
    sys.exit(main())
