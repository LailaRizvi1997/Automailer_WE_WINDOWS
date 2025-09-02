## WebsEdge Intro Automailer (Windows-ready)

### Prerequisites
- Python 3.10+ (3.12 recommended). Ensure "Add Python to PATH" during installation.
- A modern browser (Edge/Chrome) for Outlook login.

### Setup
```bash
cd C:\Users\<you>\Documents\WebsEdge_Intro_Automailer_WINDOWS
python -m venv myenv
myenv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
```

Place `google_credentials.json` next to `email_automation.py`. Share your Google Sheet with the service account email inside that file.

### Run
```bash
python email_automation.py
```
- Select the campaign and salesperson when prompted.
- Paste your Google Sheet URL.
- Your default browser will prompt Outlook login (MSAL). Token is cached in your user profile so you won’t need to log in every time.

### Notes
- `.txt` templates support Windows encodings and bullet points.
- Drafts are created in Outlook via Microsoft Graph and the "Sent" checkbox (column N) is marked in the sheet.

### Git hygiene
- `.gitignore` excludes `myenv/` and `google_credentials.json`. Do not commit secrets.
