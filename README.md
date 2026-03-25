# Authentic Canine — Email Assistant

Reads unread emails from Outlook, classifies them by type (scheduling, pricing, service question, general), and drafts warm, on-brand replies using AI. Drafts are saved to the Outlook Drafts folder for review — **nothing is ever sent automatically**.

---

## Setup Instructions (Step by Step)

### 1. Install Python

- Download Python from [python.org](https://www.python.org/downloads/) (version 3.10 or newer).
- During installation, **check the box** that says "Add Python to PATH".

### 2. Download This Project

- Download or clone this repository to your computer.
- Open a terminal (Command Prompt or PowerShell on Windows, Terminal on Mac).
- Navigate to the project folder:
  ```
  cd path/to/authentic-canine-email-assistant
  ```

### 3. Install Dependencies

Run this command in the project folder:

```
pip install -r requirements.txt
```

### 4. Set Up Microsoft Graph API (Azure)

This lets the script read emails and save drafts in Outlook.

1. Go to [Azure Portal](https://portal.azure.com/) and sign in with your Microsoft account.
2. Search for **"App registrations"** and click **New registration**.
3. Name it something like `Authentic Canine Email Assistant`.
4. For "Supported account types", choose **"Accounts in this organizational directory only"** (single tenant).
5. Click **Register**.
6. On the app's overview page, copy the **Application (client) ID** and **Directory (tenant) ID**.
7. Go to **Certificates & secrets** → **New client secret** → give it a description → click **Add** → copy the **Value** (you won't see it again!).
8. Go to **API permissions** → **Add a permission** → **Microsoft Graph** → **Application permissions** → add:
   - `Mail.Read`
   - `Mail.ReadWrite`
9. Click **Grant admin consent** (you need admin rights for this).

### 5. Get an Anthropic API Key

1. Go to [console.anthropic.com](https://console.anthropic.com/).
2. Sign up or log in.
3. Go to **API Keys** and create a new key.
4. Copy the key.

> **Cost**: Claude Sonnet is very affordable. Processing 50 emails costs roughly $0.10–$0.30 USD.

### 6. Create Your .env File

1. In the project folder, copy `.env.template` and rename the copy to `.env`.
2. Open `.env` in a text editor and fill in your keys:

```
MS_CLIENT_ID=paste-your-client-id
MS_CLIENT_SECRET=paste-your-client-secret
MS_TENANT_ID=paste-your-tenant-id
ANTHROPIC_API_KEY=paste-your-anthropic-key
```

3. Save the file.

### 7. Set the Mailbox Address (Optional)

By default the script reads from `hello@authenticcanine.ca`. To change it, add this line to your `.env` file:

```
MAILBOX_USER=your-email@example.com
```

---

## How to Run

### Dry-Run Mode (Test Without Touching Outlook)

This uses sample emails so you can see how it works without connecting to Outlook:

```
python email_assistant.py --dry-run
```

You'll see the classified emails and draft replies printed in your terminal.

### Live Mode (Reads Real Emails, Saves Drafts)

```
python email_assistant.py
```

This will:
1. Connect to Outlook via Microsoft Graph.
2. Fetch your unread emails.
3. Classify each one and generate a draft reply.
4. Save each draft to your Outlook Drafts folder.
5. Log everything to `email_log.txt`.

**Important**: Drafts are never sent automatically. You must open Outlook, review each draft, and click Send yourself.

---

## Log File

Every run is logged to `email_log.txt` in the project folder. Each line shows the timestamp, category, sender, and subject of processed emails.

---

## Troubleshooting

| Problem | Fix |
|---|---|
| `Missing environment variables` | Make sure your `.env` file exists and has all 4 keys filled in. |
| `Graph authentication failed` | Double-check your Client ID, Secret, and Tenant ID. Make sure admin consent is granted. |
| `403 Forbidden` from Graph | Your app may be missing `Mail.Read` or `Mail.ReadWrite` permissions, or admin consent hasn't been granted. |
| `Anthropic API error` | Check that your Anthropic API key is valid and you have credit on your account. |
