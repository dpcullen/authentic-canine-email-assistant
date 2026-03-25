"""
Authentic Canine Email Assistant
Reads unread Outlook emails via Microsoft Graph API,
classifies them, drafts replies using Claude, and saves drafts to Outlook.
"""

import os
import sys
import json
import logging
from datetime import datetime

import msal
import requests
import anthropic
from dotenv import load_dotenv

load_dotenv()

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

MS_CLIENT_ID = os.getenv("MS_CLIENT_ID")
MS_CLIENT_SECRET = os.getenv("MS_CLIENT_SECRET")
MS_TENANT_ID = os.getenv("MS_TENANT_ID")
ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY")

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
SCOPES = ["https://graph.microsoft.com/.default"]
TOKEN_CACHE_FILE = "token_cache.json"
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
# Microsoft Graph auth (client-credentials flow)
# ---------------------------------------------------------------------------


def _load_token_cache() -> msal.SerializableTokenCache:
    cache = msal.SerializableTokenCache()
    if os.path.exists(TOKEN_CACHE_FILE):
        with open(TOKEN_CACHE_FILE, "r") as f:
            cache.deserialize(f.read())
    return cache


def _save_token_cache(cache: msal.SerializableTokenCache):
    if cache.has_state_changed:
        with open(TOKEN_CACHE_FILE, "w") as f:
            f.write(cache.serialize())


def get_graph_token() -> str:
    """Acquire an access token for Microsoft Graph using client credentials."""
    cache = _load_token_cache()
    app = msal.ConfidentialClientApplication(
        MS_CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{MS_TENANT_ID}",
        client_credential=MS_CLIENT_SECRET,
        token_cache=cache,
    )

    result = app.acquire_token_silent(SCOPES, account=None)
    if not result:
        result = app.acquire_token_for_client(scopes=SCOPES)

    _save_token_cache(cache)

    if "access_token" in result:
        return result["access_token"]

    error = result.get("error_description", result.get("error", "Unknown error"))
    raise RuntimeError(f"Could not get Graph token: {error}")


# ---------------------------------------------------------------------------
# Microsoft Graph helpers
# ---------------------------------------------------------------------------

# For client-credentials flow you must specify the user mailbox explicitly.
# Set this to the email address whose inbox you want to read, e.g.
# hello@authenticcanine.ca
MAILBOX_USER = os.getenv("MAILBOX_USER", "hello@authenticcanine.ca")


def _headers(token: str) -> dict:
    return {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}


def fetch_unread_emails(token: str, max_results: int = 25) -> list[dict]:
    """Fetch unread emails from the inbox."""
    url = (
        f"{GRAPH_BASE}/users/{MAILBOX_USER}/mailFolders/inbox/messages"
        f"?$filter=isRead eq false&$top={max_results}"
        f"&$select=id,subject,from,body,receivedDateTime"
        f"&$orderby=receivedDateTime desc"
    )
    resp = requests.get(url, headers=_headers(token), timeout=30)
    resp.raise_for_status()
    return resp.json().get("value", [])


def create_draft_reply(token: str, message_id: str, reply_body: str) -> dict:
    """Create a draft reply to a specific message (does NOT send)."""
    # Step 1: create a reply draft
    url = f"{GRAPH_BASE}/users/{MAILBOX_USER}/messages/{message_id}/createReply"
    resp = requests.post(url, headers=_headers(token), timeout=30)
    resp.raise_for_status()
    draft = resp.json()

    # Step 2: update the draft body with our AI-generated content
    draft_id = draft["id"]
    update_url = f"{GRAPH_BASE}/users/{MAILBOX_USER}/messages/{draft_id}"
    payload = {
        "body": {
            "contentType": "HTML",
            "content": reply_body.replace("\n", "<br>"),
        }
    }
    resp = requests.patch(update_url, headers=_headers(token), json=payload, timeout=30)
    resp.raise_for_status()
    return resp.json()


# ---------------------------------------------------------------------------
# AI classification and reply generation (Anthropic Claude)
# ---------------------------------------------------------------------------


def classify_and_draft(subject: str, body_text: str, sender: str) -> tuple[str, str]:
    """Classify the email and generate a draft reply using Claude."""
    client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)

    prompt = f"""Classify this email into exactly ONE of these categories:
- scheduling_booking
- pricing_inquiry
- service_question
- general_inquiry

Then draft a reply following the business rules.

EMAIL FROM: {sender}
SUBJECT: {subject}
BODY:
{body_text[:3000]}

Respond in this exact JSON format (no markdown fences):
{{
  "category": "<category>",
  "draft_reply": "<your draft reply text>"
}}"""

    message = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=1024,
        system=BUSINESS_CONTEXT,
        messages=[{"role": "user", "content": prompt}],
    )

    raw = message.content[0].text.strip()

    # Strip markdown code fences if present
    if raw.startswith("```"):
        lines = raw.split("\n")
        # Remove first and last lines (the fences)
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
# Extract plain text from HTML email body
# ---------------------------------------------------------------------------


def strip_html(html: str) -> str:
    """Very basic HTML tag stripper (no extra dependencies)."""
    import re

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
    missing = []
    for var in ["MS_CLIENT_ID", "MS_CLIENT_SECRET", "MS_TENANT_ID", "ANTHROPIC_API_KEY"]:
        if not os.getenv(var):
            missing.append(var)
    if missing:
        logger.error(f"Missing environment variables: {', '.join(missing)}")
        logger.error("Copy .env.template to .env and fill in your keys.")
        sys.exit(1)

    # Authenticate with Graph (skip in dry-run if creds are placeholders)
    token = None
    emails = []

    if not dry_run:
        try:
            logger.info("Authenticating with Microsoft Graph...")
            token = get_graph_token()
            logger.info("Authenticated successfully.")
        except Exception as e:
            logger.error(f"Graph authentication failed: {e}")
            sys.exit(1)

        try:
            logger.info("Fetching unread emails...")
            emails = fetch_unread_emails(token)
            logger.info(f"Found {len(emails)} unread email(s).")
        except requests.HTTPError as e:
            logger.error(f"Failed to fetch emails: {e}")
            sys.exit(1)
    else:
        # In dry-run mode, use a sample email for demonstration
        emails = [
            {
                "id": "dry-run-sample-1",
                "subject": "How much do private training sessions cost?",
                "from": {"emailAddress": {"address": "jane@example.com", "name": "Jane Doe"}},
                "body": {
                    "contentType": "Text",
                    "content": (
                        "Hi there! I have a 6-month-old golden retriever and I'm "
                        "interested in private training sessions. Could you let me "
                        "know what the pricing looks like? Thanks!"
                    ),
                },
                "receivedDateTime": datetime.now().isoformat(),
            },
            {
                "id": "dry-run-sample-2",
                "subject": "Can I book a dog walk for next Tuesday?",
                "from": {"emailAddress": {"address": "bob@example.com", "name": "Bob Smith"}},
                "body": {
                    "contentType": "Text",
                    "content": (
                        "Hey! I need someone to walk my dog next Tuesday around "
                        "noon. Is that possible? He's a friendly 3-year-old lab."
                    ),
                },
                "receivedDateTime": datetime.now().isoformat(),
            },
        ]
        logger.info(f"Using {len(emails)} sample email(s) for dry-run.")

    if not emails:
        logger.info("No unread emails to process. Done!")
        return

    processed = 0
    for email in emails:
        subject = email.get("subject", "(no subject)")
        sender_info = email.get("from", {}).get("emailAddress", {})
        sender_name = sender_info.get("name", "Unknown")
        sender_addr = sender_info.get("address", "unknown@unknown.com")
        received = email.get("receivedDateTime", "")

        body_data = email.get("body", {})
        body_raw = body_data.get("content", "")
        if body_data.get("contentType", "").lower() == "html":
            body_text = strip_html(body_raw)
        else:
            body_text = body_raw

        logger.info(f"Processing: \"{subject}\" from {sender_name} <{sender_addr}>")

        try:
            category, draft_reply = classify_and_draft(subject, body_text, sender_addr)
        except anthropic.APIError as e:
            logger.error(f"  Anthropic API error: {e}")
            log_to_file(f"ERROR | {subject} | Anthropic API error: {e}")
            continue
        except Exception as e:
            logger.error(f"  Unexpected error generating reply: {e}")
            log_to_file(f"ERROR | {subject} | {e}")
            continue

        logger.info(f"  Category: {category}")

        if dry_run:
            print("\n" + "=" * 60)
            print(f"  TO: {sender_name} <{sender_addr}>")
            print(f"  RE: {subject}")
            print(f"  CATEGORY: {category}")
            print("-" * 60)
            print(draft_reply)
            print("=" * 60 + "\n")
        else:
            try:
                create_draft_reply(token, email["id"], draft_reply)
                logger.info("  Draft saved to Outlook.")
            except requests.HTTPError as e:
                logger.error(f"  Failed to save draft: {e}")
                log_to_file(f"ERROR | {subject} | Failed to save draft: {e}")
                continue

        log_to_file(
            f"{'DRY-RUN' if dry_run else 'PROCESSED'} | "
            f"{category} | {sender_addr} | {subject}"
        )
        processed += 1

    logger.info(f"Done! Processed {processed}/{len(emails)} email(s).")


if __name__ == "__main__":
    main()
