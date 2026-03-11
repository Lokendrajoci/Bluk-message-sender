# Bulk Mail Sender

A Flask-based web application for sending personalized bulk emails using a Word document template and Excel recipient list with live progress tracking.

## Features

- **Web-based UI** — No command-line needed
- **Template Support** — `.docx`, `.html`, `.txt` templates with dynamic placeholders
- **Excel/CSV Recipients** — Load recipients from `.xlsx` or `.csv` files
- **Personalization** — Fill placeholders (e.g., `{name}`, `{email}`, `{roll_no}`) from Excel columns
- **HTML Emails** — Word documents automatically convert to HTML for rich formatting
- **Live Progress** — Real-time status bar showing 0% to 100% as emails send
- **Status Tracking** — See which email is currently being sent and error messages
- **Gmail Integration** — Uses Gmail's SMTP server with app-specific passwords

## Requirements

- Python 3.11+
- Flask
- openpyxl (Excel support)
- mammoth (Word to HTML conversion)

## Installation

### Local Setup

1. **Clone or download the project:**
   ```bash
   cd bulk-message-sender
   ```

2. **Create virtual environment:**
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

3. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

4. **Run the app:**
   ```bash
   python main.py
   ```

5. **Open browser:**
   ```
   http://127.0.0.1:5000
   ```

## How to Use

### Step 1: Prepare Your Template
Create a Word document (`.docx`) with your email body. Use placeholders that match your Excel column headers:

**Example template:**
```
Dear {name},

Your roll number is {roll_no}.
Your password is {password}.
Login email: {email}

Thanks,
Admin
```

### Step 2: Prepare Recipients File
Create an Excel file (`.xlsx`) with at least an `email` column. Additional columns will be used to fill template placeholders:

| email | name | roll_no | password |
|-------|------|---------|----------|
| alice@example.com | Alice | 1001 | pass123 |
| bob@example.com | Bob | 1002 | pass456 |

### Step 3: Get Gmail App Password
1. Go to [Google Account Security](https://myaccount.google.com/security)
2. Enable 2-Factor Authentication (if not already enabled)
3. Go to [App Passwords](https://myaccount.google.com/apppasswords)
4. Select "Mail" and "Windows Computer"
5. Copy the generated 16-character password

### Step 4: Use the Web App
1. Open the app (local or deployed)
2. Enter your Gmail address
3. Enter your app password
4. Enter email subject
5. Upload your `.docx` template
6. Upload your `.xlsx` recipients file
7. Click **"Send Emails"**
8. Watch the progress bar as emails are sent

## File Structure

```
bulk-message-sender/
├── main.py                 # Flask app and email sending logic
├── requirements.txt        # Python dependencies
├── Procfile               # Railway deployment config
├── .gitignore             # Git ignore rules
├── README.md              # This file
└── web_templates/
    └── index.html         # Web UI
```

## Deployment to Railway

1. **Initialize Git:**
   ```bash
   git init
   git add .
   git commit -m "Initial commit"
   ```

2. **Push to GitHub:**
   - Create a repo on [github.com](https://github.com/new)
   - Push your code

3. **Deploy:**
   - Go to [railway.app](https://railway.app)
   - Click "New Project" → "Deploy from GitHub repo"
   - Select your repo
   - Railway auto-detects `Procfile` and deploys

Your app will get a live URL like: `https://bulk-mail-sender-production.up.railway.app`

## Supported File Formats

**Template Files:**
- `.docx` (Word document) — Auto-converts to HTML
- `.html` / `.htm` — HTML emails
- `.txt` / `.md` — Plain text

**Recipients Files:**
- `.xlsx` (Excel) — Recommended
- `.csv` (Comma-separated values)

## Troubleshooting

### "App password is required"
- Make sure you generated a Gmail app password (not your regular password)
- Use the 16-character password without spaces

### "No recipients found"
- Check that your Excel/CSV has an `email` column
- Ensure column headers match your template placeholders exactly

### Emails not sending
- Check Gmail 2FA is enabled
- Verify app password is correct
- Check spam/sent folders
- Look at error messages in the status panel

### Template placeholders not filling
- Ensure placeholder names in `.docx` exactly match Excel column headers
- Use `{column_name}` format (curly braces required)
- Excel headers are case-sensitive

## Technical Details

- **Backend:** Flask + Python 3.11
- **Email:** Gmail SMTP (smtp.gmail.com:465)
- **Conversion:** mammoth library converts `.docx` to HTML
- **Threading:** Background jobs for non-blocking email sends
- **Progress:** Live polling with 700ms updates

## Security Notes

- App passwords are created per-use in the UI; never stored
- Files are processed in-memory; not saved to disk
- `.gitignore` excludes uploaded files and `.env`
- Production mode disables Flask debug mode

## License

MIT License

## Support

For issues or questions, check the "How to Use" section in the web app UI or review this README.
