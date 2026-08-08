# 🧭 Second Opinion

Upload your CV variants (PDF, DOCX, or TXT), paste a job description, and get back: which
CV variant fits best, a fit score, what matches, what's missing, what's flagged (language/
visa/experience requirements), and a verdict. If the fit looks good, it'll prompt you to
draft a tailored cover letter — powered by Google's Gemini API.

Every analysis you save gets logged to a new **"JD Scans"** tab in your existing
`Job_Application_Tracker` Google Sheet, so an Insights page can show your most common
skill gaps and blockers, and how your fit scores trend over time — all built up
automatically from normal use, no bulk data entry needed.

**Live demo:** _add your Streamlit Cloud link here once deployed_

## Setup

This reuses the **same Google Sheets service account** you already set up for your
Job Application Tracker — no need to create a new one. You just need one new thing:
a free Gemini API key.

### 1. Get a Gemini API key (free, no credit card)
1. Go to [aistudio.google.com](https://aistudio.google.com) and sign in.
2. Click **Get API key → Create API key**.
3. Copy the key (starts with `AIzaSy...`).

### 2. Reuse your existing Google service account
Your `job-tracker-bot@...` service account (from the Job Application Tracker project)
already has Editor access to your `Job_Application_Tracker` sheet — this app writes to
a new tab in that same sheet, so no additional sharing step is needed.

### 3. Fill in secrets.toml
Copy `.streamlit/secrets.toml.example` to `.streamlit/secrets.toml` and fill in:
- The same `[gcp_service_account]` values from your job tracker's `secrets.toml`
- Your new Gemini API key under `[gemini]`

The app will automatically create the "JD Scans" tab the first time it runs, if it
doesn't already exist.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy to Streamlit Community Cloud (free)

Same as before: push to a public GitHub repo, deploy on share.streamlit.io, and paste
your `secrets.toml` content into that app's Settings → Secrets.

## A note on the AI model
This uses Gemini's **free tier**, which means Google may use your prompts/responses to
improve their products — worth knowing since you're sending JDs and CV text through it.
For this use case (job postings are already public, and you send your CV to companies
routinely anyway) that's a reasonable tradeoff, but it's your call.

If Google changes which model is free-tier eligible, update `model` under `[gemini]`
in your secrets — check [aistudio.google.com](https://aistudio.google.com) for the
current recommended free model name if the app starts erroring with "model not found."

## What's next (v2 ideas)
- **CV variant recommender** — once you have your 3 CV variants ready, have the app
  suggest which one best matches a given JD
- **Connect to your actual application outcomes** — join this sheet against your Job
  Applications tab by company/role, to see whether certain skills/flags correlate with
  getting interviews vs. rejections
- **Synonym-aware matching** — group related terms ("JIRA" / "Atlassian Jira") so gaps
  aren't just missed due to wording differences
- **Personalized learning roadmap** — for your top recurring gaps, suggest a course or
  resource to close each one
