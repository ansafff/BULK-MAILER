# 📧 Bulk Mailer
A lightweight, self-hosted bulk email tool built with Flask. Sign in with your ownGmail or Microsoft 365 account, upload an Excel list, and send personalized emails —with a live progress bar, retry logic, and an unsubscribe suppression list.

# Features
📊 Excel (.xlsx) recipient lists — pick name/email columns and first data row

✏️ {name} personalization in subject and body, optional HTML part

👀 Email-style live preview (From / To / Subject) with light/dark theme

🚫 Suppression (unsubscribe) list, persisted across restarts

🧪 "Send test to me" before the real send

⏹ Stop button, progress bar, and failure log

🔁 Auto-reconnect + one retry when the SMTP connection drops

⏱ Jittered delay (human-like pacing) + provider daily-limit guard(Gmail ~500/day, Microsoft 365 ~10k/day)

📎 Attachments (keep under ~18 MB total)

🔐 Session-only credentials — password is never written to disk


# Setup:

pip install -r requirements.txt

python app.py

open http://127.0.0.1:5000

Gmail: enable 2-Step Verification, then create an App Password at
myaccount.google.com/apppasswords
and sign in with that 16-character password.

Microsoft 365: sign in with your normal password (app password if MFA is enforced).

# Excel format: 

 A (Name)           |              	B (Email)
 
 ansafff            |             	ansafff@example.com
 
Set the column numbers and first data row in the UI. Invalid and duplicate
rows are skipped automatically.

Safety notes
Addresses on the suppression list are never emailed.
Respect anti-spam law (CAN-SPAM, GDPR, etc.) — mail only people who consented.
Provider daily limits are enforced as a guard; split large lists into batches.

# Disclaimer
For lawful, consent-based mailing only. You are responsible for how you use it.
