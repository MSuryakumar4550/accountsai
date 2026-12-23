# AccountsAI – cloud deployment starter

This version uses the Gemini API (not OpenAI). It is designed for deployment to Streamlit Community Cloud.

## Important privacy warning
Gemini API unpaid/free-tier submissions may be used to improve Google products and may be reviewed by humans. Do not upload real confidential accounts on the unpaid tier. Use anonymized/sample pages for testing. For sensitive business records, use a billing-enabled API project after confirming the applicable Paid Services terms, or choose a privately hosted model.

## 1. Create a GitHub repository
Create a new repository named `accountsai` and upload:
- `app.py`
- `requirements.txt`
- `.gitignore`
Do not upload your API key or `.streamlit/secrets.toml`.

## 2. Create a Gemini API key
Use Google AI Studio: https://aistudio.google.com/apikey

For initial testing, use only a sample or anonymized notebook page. Check the current Gemini API terms and quota before use.

## 3. Deploy
1. Go to https://share.streamlit.io/
2. Sign in with GitHub and authorize Streamlit.
3. Choose **Create app**.
4. Select your `accountsai` repository, branch `main`, and file `app.py`.
5. In **Advanced settings → Secrets**, add:
   ```toml
   GEMINI_API_KEY = "PASTE_YOUR_KEY_HERE"
   ```
6. Deploy.

## 4. Restrict access for multiple users
Use Streamlit Community Cloud's private-app sharing/access controls and invite only the intended users. Do not make the app public if it handles business records. Each visitor gets a separate app session; this prototype does not save users' uploads or extracted records to a shared database.

## Current limitations
- This is a prototype, not an audited accounting system.
- It does not provide persistent user accounts, database history, or per-user document storage.
- Verify every extracted amount manually.
- Streamlit Community Cloud may sleep when idle; first load after inactivity can take longer.
