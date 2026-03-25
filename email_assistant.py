"""
Authentic Canine Email Assistant
Reads unread Outlook emails via the desktop Outlook app (win32com),
classifies them, drafts replies using Google Gemini (free tier),
and saves drafts back to Outlook.
"""

import os
import sys
import json
import re
import logging
from datetime import datetime

import requests
from dotenv import load_dotenv

load_dotenv()

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
GEMINI_MODEL = "gemini-2.0-flash"
GEMINI_URL = (
    f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_MODEL}"
    f":generateContent"
)
LOG_FILE = "email_log.txt"

# ---------------------------------------------------------------------------
# Business context for AI prompt
# ---------------------------------------------------------------------------

BUSINESS_CONTEXT = """
You are the email assistant for Authentic Canine, a dog training and walking
business in Victoria, BC (authenticcanine.ca).

ABOUT THE BUSINESS:
- Owner-operated dog training and walking service in the Westshore & Greater
  Victoria, BC area.
- Services offered:
  * Private Training (one-on-one sessions)
  * Day Training — Puppy Program
  * Day Training — Teen Program
  * Day Training — Back to Basics
  * Dog Walks (group)
  * Solo Dog Walks (one-on-one)
  * Group Classes
- Training methods: Reward-based, humane, and evidence-based ONLY.
  NO aversive tools (no prong collars, shock collars, choke chains, etc.).
- Booking link: authenticcanine.as.me
- Email: hello@authenticcanine.ca

REPLY RULES:
- Tone: warm, professional, and approachable. Friendly but not overly casual.
- For scheduling/booking requests: direct them to the online booking link
  (authenticcanine.as.me) and mention they can also reply to this email with
  questions.
- For pricing inquiries: do NOT confirm or quote specific prices. Instead,
  kindly direct them to the website (authenticcanine.ca) for current pricing
  or suggest a quick call/email exchange to discuss options.
- For service questions: give a helpful, brief overview of the relevant
  service(s) and encourage them to book a free consultation or visit the
  website for full details.
- For general inquiries: respond helpfully and warmly, directing to the
  appropriate resource.
- Always sign off as "The Authentic Canine Team" or similar.
- Keep replies concise — aim for 4-8 sentences.
- Do NOT make up information about pricing, availability, or schedules.
"""

CATEGORIES = [
    "scheduling_booking",
    "pricing_inquiry",
    "service_question",
    "general_inquiry",
]

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------

logger = logging.getLogger("email_assistant")
logger.setLevel(logging.INFO)
handler = logging.StreamHandler(sys.stdout)
handler.setFormatter(logging.Formatter("%(asctime)s  %(message)s", "%H:%M:%S"))
logger.addHandler(handler)


def log_to_file(entry: str):
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(f"[{datetime.now().isoformat()}]  {entry}\n")


# ---------------------------------------------------------------------------
# Outlook via win32com (local desktop app)
# ---------------------------------------------------------------------------


def get_outlook():
    """Connect to the local Outlook desktop application."""
    import win32com.client

    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        # Test the connection by accessing the namespace
        outlook.GetNamespace("MAPI")
        return outlook
    except Exception as e:
        raise RuntimeError(
            f"Could not connect to Outlook desktop app: {e}\n"
            "Make sure Outlook is installed and has been opened at least once."
        )


def fetch_unread_emails(outlook, max_results: int = 25) -> list:
    """Fetch unread emails from the Outlook Inbox."""
    namespace = outlook.GetNamespace("MAPI")
    inbox = namespace.GetDefaultFolder(6)  # 6 = olFolderInbox
    messages = inbox.Items
    messages.Sort("[ReceivedTime]", True)  # newest first

    unread = []
    for msg in messages:
        if len(unread) >= max_results:
            break
        try:
            if msg.UnRead:
                unread.append(msg)
        except AttributeError:
            continue
    return unread


def create_draft_reply(mail_item, reply_body: str):
    """Create a draft reply to a mail item. Saves to Drafts, does NOT send."""
    reply = mail_item.Reply()
    reply.Body = reply_body
    reply.Save()  # Saves to Drafts folder


# ---------------------------------------------------------------------------
# AI classification and reply generation (Google Gemini)
# ---------------------------------------------------------------------------


def classify_and_draft(subject: str, body_text: str, sender: str) -> tuple[str, str]:
    """Classify the email and generate a draft reply using Gemini."""
    prompt = f"""{BUSINESS_CONTEXT}

Classify this email into exactly ONE of these categories:
- scheduling_booking
- pricing_inquiry
- service_question
- general_inquiry

Then draft a reply following the business rules above.

EMAIL FROM: {sender}
SUBJECT: {subject}
BODY:
{body_text[:3000]}

Respond in this exact JSON format (no markdown fences):
{{
  "category": "<category>",
  "draft_reply": "<your draft reply text>"
}}"""

    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {"maxOutputTokens": 1024},
    }

    resp = requests.post(
        GEMINI_URL,
        params={"key": GEMINI_API_KEY},
        json=payload,
        timeout=30,
    )
    resp.raise_for_status()

    result = resp.json()
    raw = result["candidates"][0]["content"]["parts"][0]["text"].strip()

    # Strip markdown code fences if present
    if raw.startswith("```"):
        lines = raw.split("\n")
        lines = [l for l in lines if not l.strip().startswith("```")]
        raw = "\n".join(lines)

    try:
        data = json.loads(raw)
    except json.JSONDecodeError:
        logger.warning("Could not parse AI response as JSON, using raw text.")
        return "general_inquiry", raw

    category = data.get("category", "general_inquiry")
    if category not in CATEGORIES:
        category = "general_inquiry"

    return category, data.get("draft_reply", raw)


# ---------------------------------------------------------------------------
# HTML stripping (for dry-run sample display)
# ---------------------------------------------------------------------------


def strip_html(html: str) -> str:
    """Very basic HTML tag stripper."""
    text = re.sub(r"<style[^>]*>.*?</style>", "", html, flags=re.DOTALL)
    text = re.sub(r"<script[^>]*>.*?</script>", "", text, flags=re.DOTALL)
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"<[^>]+>", "", text)
    text = re.sub(r"&nbsp;", " ", text)
    text = re.sub(r"&amp;", "&", text)
    text = re.sub(r"&lt;", "<", text)
    text = re.sub(r"&gt;", ">", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main():
    dry_run = "--dry-run" in sys.argv

    if dry_run:
        logger.info("DRY-RUN MODE — drafts will print to terminal only.")
    else:
        logger.info("LIVE MODE — drafts will be saved to Outlook Drafts folder.")

    # Validate env vars
    if not GEMINI_API_KEY:
        logger.error("Missing GEMINI_API_KEY in .env file.")
        logger.error("Copy .env.template to .env and add your Gemini API key.")
        sys.exit(1)

    # Get emails
    outlook = None
    emails = []

    if not dry_run:
        try:
            logger.info("Connecting to Outlook desktop app...")
            outlook = get_outlook()
            logger.info("Connected to Outlook.")
        except RuntimeError as e:
            logger.error(str(e))
            sys.exit(1)

        try:
            logger.info("Fetching unread emails...")
            emails = fetch_unread_emails(outlook)
            logger.info(f"Found {len(emails)} unread email(s).")
        except Exception as e:
            logger.error(f"Failed to fetch emails: {e}")
            sys.exit(1)
    else:
        # Sample emails for dry-run demonstration
        emails = [
            {
                "subject": "How much do private training sessions cost?",
                "sender": "Jane Doe <jane@example.com>",
                "body": (
                    "Hi there! I have a 6-month-old golden retriever and I'm "
                    "interested in private training sessions. Could you let me "
                    "know what the pricing looks like? Thanks!"
                ),
            },
            {
                "subject": "Can I book a dog walk for next Tuesday?",
                "sender": "Bob Smith <bob@example.com>",
                "body": (
                    "Hey! I need someone to walk my dog next Tuesday around "
                    "noon. Is that possible? He's a friendly 3-year-old lab."
                ),
            },
            {
                "subject": "What training methods do you use?",
                "sender": "Alice Lee <alice@example.com>",
                "body": (
                    "Hi, I'm looking into trainers for my rescue dog. She's "
                    "reactive on leash and I want to make sure whoever I work "
                    "with uses positive methods only. Can you tell me about "
                    "your approach?"
                ),
            },
        ]
        logger.info(f"Using {len(emails)} sample email(s) for dry-run.")

    if not emails:
        logger.info("No unread emails to process. Done!")
        return

    processed = 0
    for email in emails:
        # Extract fields — different structure for live vs dry-run
        if dry_run:
            subject = email["subject"]
            sender = email["sender"]
            body_text = email["body"]
        else:
            try:
                subject = email.Subject or "(no subject)"
                sender_name = email.SenderName or "Unknown"
                sender_addr = email.SenderEmailAddress or "unknown"
                sender = f"{sender_name} <{sender_addr}>"
                body_text = email.Body or ""
            except AttributeError:
                logger.warning("  Skipping non-email item.")
                continue

        logger.info(f'Processing: "{subject}" from {sender}')

        try:
            category, draft_reply = classify_and_draft(subject, body_text, sender)
        except requests.HTTPError as e:
            logger.error(f"  Gemini API error: {e}")
            log_to_file(f"ERROR | {subject} | Gemini API error: {e}")
            continue
        except Exception as e:
            logger.error(f"  Unexpected error generating reply: {e}")
            log_to_file(f"ERROR | {subject} | {e}")
            continue

        logger.info(f"  Category: {category}")

        if dry_run:
            print("\n" + "=" * 60)
            print(f"  TO: {sender}")
            print(f"  RE: {subject}")
            print(f"  CATEGORY: {category}")
            print("-" * 60)
            print(draft_reply)
            print("=" * 60 + "\n")
        else:
            try:
                create_draft_reply(email, draft_reply)
                logger.info("  Draft saved to Outlook Drafts.")
            except Exception as e:
                logger.error(f"  Failed to save draft: {e}")
                log_to_file(f"ERROR | {subject} | Failed to save draft: {e}")
                continue

        log_to_file(
            f"{'DRY-RUN' if dry_run else 'PROCESSED'} | "
            f"{category} | {sender} | {subject}"
        )
        processed += 1

    logger.info(f"Done! Processed {processed}/{len(emails)} email(s).")


if __name__ == "__main__":
    main()
