# Andela NDA Portal — Deployment Guide

## What this is

A self-hosted web app that lets anyone at Andela upload an NDA and receive:
- An AI-powered triage classification (GREEN / YELLOW / RED)
- Specific redline recommendations with proposed replacement language
- A downloadable Word document (.docx) ready to send to the counterparty
- Automatic Zendesk ticket creation for RED-classified NDAs

---

## Deploy to Render (recommended — free, shareable link in ~5 minutes)

### Step 1: Push to GitHub

1. Create a new GitHub repository (private recommended)
2. Upload all files from this folder to the repo

### Step 2: Create a Render account

Go to [render.com](https://render.com) and sign up (free)

### Step 3: Create a new Web Service

1. In Render dashboard → New → Web Service
2. Connect your GitHub repo
3. Render will auto-detect the `render.yaml` config

### Step 4: Set Environment Variables

In Render → your service → Environment, add:

| Variable | Value |
|----------|-------|
| `ANTHROPIC_API_KEY` | Your key from console.anthropic.com |
| `ZENDESK_SUBDOMAIN` | Your subdomain (e.g. `andela`) |
| `ZENDESK_EMAIL` | Your Zendesk admin email |
| `ZENDESK_API_TOKEN` | From Zendesk Admin → API → Add Token |
| `ZENDESK_LEGAL_EMAIL` | e.g. `legal@andela.com` |

### Step 5: Deploy

Click Deploy. Render will build and start the app. Your shareable URL will be:
`https://andela-nda-portal.onrender.com`

Share this link with your team. No login required.

---

## Run locally (for testing)

```bash
# Install dependencies
pip install -r requirements.txt

# Copy and fill in your credentials
cp .env.example .env
# Edit .env with your actual keys

# Start the server
uvicorn app:app --reload --port 8000

# Open in browser
open http://localhost:8000
```

---

## Zendesk Setup

1. Go to Zendesk Admin Center → Apps & Integrations → APIs → Zendesk API
2. Enable Token Access
3. Click "Add API Token"
4. Copy the token and add it to your environment variables

The app will automatically:
- Create a HIGH priority ticket when an NDA is classified RED
- Attach the redlined Word document
- Tag the ticket: `nda`, `red-classification`, `legal-review`, `andela-nda-portal`

---

## Adding Andela's NDA Playbook

To customize the AI's positions beyond market defaults, edit the `TRIAGE_SYSTEM_PROMPT`
in `app.py` and add Andela-specific positions under "ANDELA'S STANDARD NDA POSITIONS".

Examples you might add:
- "Preferred governing law is New York"
- "Maximum acceptable term is 3 years"
- "Andela requires notice within 24 hours of any compelled disclosure"

---

## File handling & privacy

- Uploaded files are stored in the server's temp directory during processing only
- Input files are deleted immediately after text extraction
- Redlined output files persist until the server restarts (ephemeral on Render free tier)
- No NDA content is logged or stored permanently
