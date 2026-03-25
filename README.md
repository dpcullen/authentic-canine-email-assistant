# Authentic Canine — Email Assistant

Reads unread emails from Outlook desktop, classifies them by type (scheduling, pricing, service question, general), and drafts warm, on-brand replies using Google Gemini AI. Drafts are saved to the Outlook Drafts folder for review — **nothing is ever sent automatically**.

**Cost: $0.** Uses the Gemini free tier and your existing Outlook desktop app. No Azure setup required.

---

## Setup Instructions (Step by Step)

### 1. Install Python

- Download Python from [python.org](https://www.python.org/downloads/) (version 3.10 or newer).
- During installation, **check the box** that says "Add Python to PATH".

### 2. Download This Project

- Download or clone this repository to your computer.
- Open **Command Prompt** or **PowerShell**.
- Navigate to the project folder:
  ```
  cd path\to\authentic-canine-email-assistant
  ```

### 3. Install Dependencies

Run this command in the project folder:

```
pip install -r requirements.txt
```

### 4. Get a Google Gemini API Key (Free)

1. Go to [aistudio.google.com/apikey](https://aistudio.google.com/apikey).
2. Sign in with your Google account.
3. Click **Create API Key**.
4. Copy the key.

That's it — the free tier gives you 15 requests per minute, which is more than enough.

### 5. Create Your .env File

1. In the project folder, find the file called `.env.template`.
2. Make a copy of it and rename the copy to `.env` (just `.env`, no other name).
3. Open `.env` in Notepad and replace the placeholder with your key:

```
GEMINI_API_KEY=paste-your-key-here
```

4. Save and close.

### 6. Make Sure Outlook Is Set Up

- The Outlook desktop app must be installed and signed into your email account.
- It does **not** need to be open when you run the script — but it must have been opened and set up at least once.

---

## How to Run

### Test Mode (No Outlook Needed)

This uses fake sample emails so you can see how it works:

```
python email_assistant.py --dry-run
```

You'll see classified emails and draft replies printed in your terminal. Great for verifying everything is working before going live.

### Live Mode

```
python email_assistant.py
```

This will:
1. Connect to your Outlook desktop app.
2. Find your unread emails.
3. Classify each one and generate a draft reply using AI.
4. Save each draft to your **Drafts** folder in Outlook.
5. Log everything to `email_log.txt`.

**Important**: Drafts are never sent automatically. Open Outlook, review each draft, edit if needed, and click Send yourself.

---

## What It Does With Each Email

| Email Type | What the Draft Says |
|---|---|
| **Scheduling / booking** | Directs them to the booking link (authenticcanine.as.me) |
| **Pricing inquiry** | Warmly redirects to the website or suggests a call — never quotes prices |
| **Service question** | Brief overview of the relevant service, encourages booking a consultation |
| **General / other** | Helpful reply directing to the right resource |

All replies match Authentic Canine's brand: warm, professional, reward-based training values.

---

## Log File

Every run is logged to `email_log.txt` in the project folder. Each line shows the timestamp, category, sender, and subject.

---

## Troubleshooting

| Problem | Fix |
|---|---|
| `Missing GEMINI_API_KEY` | Make sure your `.env` file exists and has your key. |
| `Could not connect to Outlook` | Make sure Outlook desktop is installed and has been opened at least once. |
| `429 Too Many Requests` | You've hit the free tier rate limit. Wait a minute and try again. |
| `Gemini API error` | Check that your API key is valid at [aistudio.google.com](https://aistudio.google.com/). |

---

## Requirements

- **Windows** (Outlook desktop app is Windows-only)
- **Python 3.10+**
- **Outlook desktop app** (installed and signed in)
- **Google account** (for free Gemini API key)
