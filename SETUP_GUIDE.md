# Multi-Insurer Garage App — Auto-Fill System
## Setup Guide

---

## How It Works

```
CUSTOMER fills JotForm (just their business info — no insurer selection)
        ↓
JotForm sends data → your server (app.py)
        ↓
Submission appears instantly in your Dashboard (http://localhost:5000)
        ↓
YOU open the submission, tick which insurers you want, click "Fill & Email PDFs"
        ↓
Claude AI reads each insurer's PDF fields and maps the customer's answers
        ↓
One email → tudeep@modealerins.com
  with one filled PDF per insurer attached
```

**Key point:** The customer never sees or touches insurer selection. That is entirely your decision inside the dashboard.

---

## File Structure

```
amwins_autofill/
├── app.py                  ← Main server (run this)
├── insurers.json           ← Registry of all insurer PDFs
├── pdfs/
│   ├── amwins_template.pdf      ← Already included
│   ├── markel_template.pdf      ← You add these via dashboard
│   └── ... (up to 10 total)
├── static/
│   └── index.html          ← Dashboard UI
├── submissions.db          ← Created automatically on first run
├── autofill.log            ← Created automatically on first run
├── .env                    ← Your secret keys (create from .env.example)
├── .env.example
├── requirements.txt
└── SETUP_GUIDE.md
```

---

## Step 1 — Install Requirements

```bash
cd amwins_autofill
pip install -r requirements.txt
```

---

## Step 2 — Configure Your Keys

Copy `.env.example` → `.env` and fill in:

| Variable | What it is | Where to get it |
|---|---|---|
| `ANTHROPIC_API_KEY` | Claude AI key | [console.anthropic.com/keys](https://console.anthropic.com/keys) |
| `SMTP_USER` | Gmail that sends the email | Your Gmail address |
| `SMTP_PASSWORD` | Gmail App Password | [myaccount.google.com → Security → App Passwords](https://myaccount.google.com/apppasswords) |
| `RECIPIENT_EMAIL` | Who gets the filled PDFs | `tudeep@modealerins.com` (pre-filled) |

**Gmail App Password steps:**
1. Go to [myaccount.google.com](https://myaccount.google.com) → Security
2. Enable 2-Step Verification (required)
3. Search "App Passwords" → Generate one for "Mail"
4. Paste the 16-character code as `SMTP_PASSWORD` in `.env`

---

## Step 3 — Run the Server

```bash
python app.py
```

Open your browser to **http://localhost:5000** — you'll see the dashboard.

---

## Step 4 — Expose to the Internet (so JotForm can reach you)

Install and run [ngrok](https://ngrok.com/download):

```bash
ngrok http 5000
```

You'll get a URL like `https://abc123.ngrok.io`. Copy it.

---

## Step 5 — Connect JotForm Webhook

1. Open your JotForm: [jotform.com/build/260696751359066](https://www.jotform.com/build/260696751359066)
2. Click **Settings** (top menu) → **Integrations** (sidebar)
3. Search **WebHooks** → Add
4. Enter: `https://YOUR_NGROK_URL/webhook/jotform`
5. Click **Complete Integration**

Now every form submission will appear in your dashboard automatically — no insurer selection needed on the form at all.

---

## Step 6 — Add Your Insurer PDFs (via Dashboard)

1. Open the dashboard → click **"Add Insurer PDF"** (left sidebar)
2. Type the insurer's name (e.g. "Markel")
3. Drag and drop (or click to select) the insurer's blank PDF application
4. Click **Upload & Register**

The PDF is saved and immediately available in your Submissions tab. Repeat for each insurer (up to 10).

---

## Daily Workflow

1. Customer submits your JotForm → their card appears instantly in **Submissions**
2. Click the card → the side panel opens showing all their info
3. Tick whichever insurer(s) you want for this customer
4. Click **⚡ Fill & Email PDFs**
5. Watch the live progress — green = done
6. Check your inbox for the filled PDF(s)

---

## Testing (No Real JotForm Submission Needed)

```bash
curl -X POST http://localhost:5000/test \
  -H "Content-Type: application/json" \
  -d '{
    "businessName": "ABC Auto LLC",
    "mailingAddress": "123 Main St, Dallas TX 75001",
    "yearsInBusiness": "7",
    "fein": "12-3456789"
  }'
```

This creates a test submission. Open the dashboard, click it, select Amwins, and click Fill & Email to verify everything works.

---

## Troubleshooting

| Problem | Fix |
|---|---|
| Submission not appearing in dashboard | Check ngrok is running; verify webhook URL in JotForm |
| "No insurer PDFs are active" | Go to Add Insurer PDF and upload at least one PDF |
| Email not arriving | Verify Gmail App Password; check `autofill.log` |
| Claude API error | Check `ANTHROPIC_API_KEY` in `.env` |
| Fields not filling correctly | Open `autofill.log` to see Claude's mapping output |

---

## Hosting Permanently (Optional)

Deploy to any of these for a permanent HTTPS URL — no ngrok needed:

| Platform | Free tier | Link |
|---|---|---|
| Railway | Yes | [railway.app](https://railway.app) |
| Render | Yes | [render.com](https://render.com) |
| Heroku | Paid | [heroku.com](https://heroku.com) |

Upload all files, set your environment variables in their dashboard settings.
