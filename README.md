# Schnell IoT – All Projects SLC Status

Fetches project-wise SLC panel status from ThingsBoard (`schnelliot.in`), exports a multi-sheet Excel workbook (`Schnell_IoT_all_Project_Status.xlsx`), generates an HTML email dashboard (`Schnell_IoT_Email_Dashboard.html`), and sends the daily report via SMTP.

## Automatic Daily Email Setup (GitHub Actions)

The workflow in `.github/workflows/daily_status_email.yml` runs automatically every day at **8:00 AM IST** (`02:30 UTC`) and can also be triggered manually via **Actions -> Daily SLC Status Email -> Run workflow**.

Add the following **Repository Secrets** in GitHub (`Settings -> Secrets and variables -> Actions -> New repository secret`):

| Secret Name | Required | Example / Notes |
| --- | --- | --- |
| `SMTP_HOST` | Yes | `smtp.gmail.com` or `smtp.office365.com` |
| `SMTP_PORT` | Optional | `587` (STARTTLS, default) or `465` (SSL) |
| `SMTP_USER` | Yes | Sender SMTP username / email |
| `SMTP_PASSWORD` | Yes | Gmail App Password or SMTP password |
| `EMAIL_FROM` | Optional | Sender address (defaults to `SMTP_USER`) |
| `EMAIL_TO` | Yes | Comma-separated recipient emails |
| `EMAIL_CC` | Optional | Comma-separated CC emails |
| `THINGSBOARD_USER` | Optional | Overrides default ThingsBoard username |
| `THINGSBOARD_PASSWORD` | Optional | Overrides default ThingsBoard password |

## Local Usage

```bash
pip install -r requirements.txt
python fetch_project_status.py
```

Generate only the HTML dashboard from an existing Excel workbook:

```bash
python fetch_project_status.py --from-excel
```
