# 🚗 Insurance Auto-Fill System

AI-powered multi-source dashboard that automatically fills insurance company PDFs from any form submission and emails them — built for independent insurance agents.

---

## ✨ Features

- **Multi-source intake** — auto-polls JotForm, Google Forms, and Agency Zoom every 5 minutes; also accepts direct file uploads (PDF, Excel, Word, CSV, scanned images)
- **AI field mapping** — GPT-4o reads any submission and intelligently maps answers to every fillable field across up to 10 insurer PDF templates simultaneously
- **Per-insurer AI prompts** — each PDF template has its own editable prompt (defaults, formatting rules, market-specific logic) baked in to every fill
- **One-click fill** — select which insurers to submit to, click Fill, watch live progress dots turn green
- **Instant downloads + email** — filled PDFs saved to disk with clickable download links in the dashboard; all attachments also emailed automatically
- **Up to 10 insurer PDFs** — Amwins pre-loaded; add Markel, Progressive, Nationwide, Travelers, etc. via drag-and-drop
- **Source-filtered views** — submissions list filterable by source with count badges per channel
- **Fully self-hosted** — runs locally or deploys to Render/Railway in minutes; no subscription fees beyond API usage

---

## 🚀 Quick Start

```bash
# 1. Clone
git clone https://github.com/YOUR_USERNAME/amwins-autofill.git
cd amwins-autofill

# 2. Install dependencies
pip install -r requirements.txt

# 3. Configure
cp .env.example .env
# Edit .env — add OpenAI key, JotForm API key, Gmail app password

# 4. Run
python app.py

# 5. Open
open http://localhost:5000
```

---

## ⚙️ Configuration (`.env`)

| Variable | Required | Description |
|---|---|---|
| `OPENAI_API_KEY` | ✅ | GPT-4o powers all field mapping |
| `OPENAI_MODEL` | — | Default: `gpt-4o` |
| `JOTFORM_API_KEY` | for JotForm | From jotform.com/myaccount/api |
| `AZ_API_KEY` | for Agency Zoom | From AZ → Settings → Integrations |
| `AZ_API_SECRET` | for Agency Zoom | Same location |
| `GOOGLE_CREDENTIALS_FILE` | for Google Forms | Path to service account JSON |
| `SMTP_USER` | ✅ | Gmail address for sending emails |
| `SMTP_PASSWORD` | ✅ | Gmail App Password (16 chars) |
| `RECIPIENT_EMAIL` | ✅ | Where filled PDFs are emailed |
| `POLL_INTERVAL` | — | Auto-poll interval in seconds (default: 300) |
| `PORT` | — | HTTP port (default: 5000) |

---

## 📁 Project Structure

```
amwins-autofill/
├── app.py                  # Flask server — all routes + source connectors
├── static/
│   └── index.html          # Single-page dashboard
├── pdfs/
│   └── amwins_template.pdf # Amwins Garage Application template
├── insurers.json           # Insurer PDF registry (name, path, AI prompt, enabled)
├── forms.json              # Form/source registry (JotForm IDs, Google Sheet IDs)
├── filled/                 # Filled PDFs saved here (auto-created)
├── intake/                 # Uploaded applicant files (auto-created)
├── requirements.txt
├── .env.example
└── SETUP_GUIDE.md
```

---

## 🔌 Adding a New Insurer PDF

1. Go to **Insurer PDFs → Add Insurer PDF** in the dashboard
2. Enter the insurer name and upload the fillable PDF
3. Optionally write an AI Prompt — e.g.:
   > *"Always mark state as TX. Garage keepers limit defaults to $100,000. FEIN must include dash: XX-XXXXXXX."*
4. Hit **Save** — the system scans the PDF for all fillable fields and is ready immediately

---

## 🌐 Deploy to Render (free)

1. Push this repo to GitHub
2. Go to [render.com](https://render.com) → New → Web Service → connect your repo
3. Render auto-detects `render.yaml` — just add your env variables in the Render dashboard
4. Click **Deploy**

> **Note:** Render's free tier uses ephemeral storage — filled PDFs won't persist between deploys. For production use, upgrade to a paid tier with a persistent disk, or swap the DB/file storage for PostgreSQL + S3.

---

## 📋 Data Sources

| Source | How it works |
|---|---|
| **JotForm** | REST API pull — add form ID in dashboard, auto-polled every 5 min |
| **Google Forms** | Via linked Google Sheet — add Sheet ID + service account credentials |
| **Agency Zoom** | AZ REST API — add API key to `.env`, contacts auto-imported |
| **File Upload** | Drag-and-drop PDF/Excel/Word/CSV/image → GPT-4o extracts all fields |

---

## 🛠 Tech Stack

- **Backend:** Python / Flask
- **PDF:** pypdf (field extraction + filling)
- **AI:** OpenAI GPT-4o (field mapping + document extraction)
- **Database:** SQLite
- **Frontend:** Vanilla JS single-page app (no build step)
- **Email:** SMTP / Gmail

---

*Built for independent insurance agents — tudeep@modealerins.com*
