# HLG Business Solutions – AI CV Screening Tool

An automated CV screening workflow built with **Google Forms, Google Sheets, Google Drive, and Google Apps Script** using the **Google Gemini API (free tier)**. It extracts text from uploaded PDF/DOCX resumes, evaluates candidates against editable job descriptions stored in the Sheet, flags duplicates and file errors, and lets HR approve every candidate email before it is sent.

## Links
- **Google Form:** `<paste-your-published-form-link>`
- **Google Sheet (View-only):** `<paste-your-view-only-sheet-link>`
- **Demo Video (3–5 min):** `<paste-your-video-link>`

---

## Features
- **Automatic CV intake:** Google Form collects Name, Email, Position, and CV upload (PDF/DOCX) into Drive and `Form Responses 1`.
- **PDF & DOCX parsing:** Uses Drive API v3 to temporarily convert files to Google Docs, extracts plain text, and always trashes the temporary file.
- **AI Screening (recommend only):** Sends CV text + the matching row from the editable `Job Descriptions` tab to Gemini and writes back Phone, Years of Experience, Key Skills, Score (0–100), Category (`Highly Suitable` / `Suitable` / `Not Suitable`), Strengths, Missing Requirements, and a 2–3 line Reason.
- **HR Approval & Idempotent Emails:** Every new row starts as `Pending`. No email is sent until HR chooses `Shortlist`, `Reject`, or `Request Info`. Sent timestamp is recorded in `Email Sent At`, and the script blocks any duplicate send for the same row.
- **Sorting, Duplicate & Error Handling:** Auto-sorts by Position (A–Z) then highest Score; flags duplicate submissions (same email + same position) referencing the original submission timestamp; logs clear row-level errors for blank/corrupted files or API failures without stopping other submissions.
- **Security:** API key is stored in **Apps Script → Script Properties** (`GEMINI_API_KEY`) and sent via the `x-goog-api-key` header — never stored in code or the Sheet.

---

## Setup Steps
1. Create a **Google Form** with 4 required fields: Full Name, Email Address, Position Applied For (`CRM Executive`, `Junior Accountant`), and File Upload (allow **PDF** and **Document**).
2. Link the Form to a new **Google Sheet** (`Form Responses 1`) and **Publish** the Form.
3. Open **Extensions → Apps Script**, paste `Code.gs`, and save.
4. Under **Services (+)**, add **Drive API (v3)**.
5. Under **Project Settings → Script Properties**, add:
   - `GEMINI_API_KEY` = your Google AI Studio API key
   - `GEMINI_MODEL` *(optional)* = `gemini-3.5-flash-lite`
6. Run `setupSheet()` once to create columns F–R, `HR Decision` dropdown validation, and the `Job Descriptions` tab.
7. Under **Triggers**, add two installable triggers (from spreadsheet):
   - `handleFormSubmit` → **On form submit**
   - `handleDecisionEdit` → **On edit**

---

## AI Model Used
- **Model:** `gemini-3.5-flash-lite` via Google AI Studio **Gemini API (free tier)**
- **Output format:** Structured JSON (`responseMimeType: "application/json"`, `temperature: 0.1`) with code-level validation/clamping for numeric score (0–100) and allowed category values.

---

## Known Limits
- **Google account required for uploads:** Google Forms file-upload questions require applicants to be signed into a Google account.
- **Free-tier rate limits:** High simultaneous submission bursts can hit Gemini free-tier requests-per-minute (RPM) quotas.
- **Scanned/image-only PDFs:** Text extraction relies on Google Drive OCR; low-resolution or handwritten scans may fail and be flagged for manual review.
- **Single-email lock per row:** After an HR decision email is sent, the row is locked to prevent accidental re-sends (no intentional follow-up stage email yet
