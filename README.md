# HR Evaluation Portal — Demo

A lightweight **employee performance evaluation system** for job confirmation, built on **Google Workspace**:
a static web portal (GitHub Pages) + **Google Apps Script** API + **Google Sheets** as the database.

**▶ Live demo:** https://nadimhr.github.io/hr-evaluation-portal-demo/
*(All names, IDs and emails are fictional. Open "Try the demo" on the page for sample IDs.)*

Developed by **Md Nadim Hossain**.

---

## What it does

| Step | Feature |
|---|---|
| 1 | Supervisor searches an employee by ID; **eligibility rules** (category, minimum tenure, HR exception list) decide whether the form unlocks |
| 2 | Employee details and **tenure** are filled in automatically from HR records |
| 3 | **Education record** is pre-filled; the supervisor confirms it or updates it — every change is kept in an audit history |
| 3B | **Role-specific fields** appear automatically (e.g. driving licence category, issue and expiry dates for drivers) |
| 4 | A 5-point **rating scale** must be acknowledged before rating starts (bilingual: English + Bengali) |
| 5 | **Evaluation criteria load by designation** from a criteria database |
| 6 | Remarks with a clear recommendation, plus an optional exceptional-contribution field with PDF upload |
| 7 | **Only the assigned supervisor** can evaluate — their ID is checked against the employee record |
| 8 | **One-time password (OTP)** to the supervisor's official email |
| 9 | Confirmation checkbox, **duplicate submissions blocked**, data saved to Sheets, **PDF report generated and emailed** instantly |

Extras: confirmation-eligibility check (minimum education, valid driving licence), a next-step pointer that guides the user through the form, and all rules editable in a **Settings** tab — no code changes needed.

## Architecture

```
Browser (index.html on GitHub Pages)
        │  fetch POST {action: ...}
        ▼
Google Apps Script Web App (Code.gs)
        │  read / write
        ▼
Google Sheets: Employee Data · Supervisor Directory · Criteria Database ·
               Evaluation Data · Education History · Licence History · Settings
        │
        ├─ Google Drive: PDF reports and supporting documents
        └─ Gmail: OTP and evaluation copy
```

## Set it up yourself

1. Create a Google Sheet and an Apps Script project (Extensions → Apps Script, or a standalone project).
2. Paste `Code.gs`. If the project is standalone, set `SPREADSHEET_ID` to your sheet's ID.
3. Run `setupDemo()` once — it builds every tab and loads demo data (approve the permissions prompt).
4. **Deploy → New deployment → Web app** · Execute as: *Me* · Who has access: *Anyone*. Copy the `/exec` URL.
5. Put that URL in `API_URL` inside `index.html` and publish the page (e.g. GitHub Pages).
6. Optional: run `installDailyReset()` to clear demo submissions every night.

Set `Demo_Mode` to `No` in the Settings tab for real use: the OTP is then emailed to the supervisor and the PDF copy goes to the supervisor's official email.

## Settings (Settings tab)

| Key | Example | Purpose |
|---|---|---|
| Organization_Name | Demo Company Ltd. | Shown on the PDF report |
| Effective_Date | 01-12-2026 | Tenure is calculated as of this date |
| Min_Tenure_Months | 10 | Minimum service before evaluation |
| Eligible_Categories | Probation | Employee categories that can be evaluated |
| Eligibility_Exception_IDs | 10016 | HR-approved exceptions |
| Min_Education_Default | HSC | Minimum education for confirmation |
| Driver_Valid_Licence_Required | Yes | Drivers need a valid licence |
| Demo_Mode | Yes | OTP on screen, PDF to owner |

## Tech

HTML · CSS · vanilla JavaScript · Google Apps Script · Google Sheets · Google Drive · Gmail · GitHub Pages
