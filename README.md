# Pehla Kadam Support Studio

## Included files
- `app.py` — Streamlit app
- `support_messages_200.csv` — included 200-message dataset (loads automatically)
- `requirements.txt` — Python dependencies
- `.env` — create this locally; never commit or share it
- `.gitignore` — excludes secrets and local Python files from Git

## What the app does
1. Loads `support_messages_200.csv` automatically; no CSV upload is needed.
2. Classifies all messages into the eight policy intents.
3. Selects up to 10 messages, prioritising one from each intent present.
4. Drafts policy-aligned replies for those selected messages.
5. Exports an Excel file with exactly `message_id`, `intent`, and `draft_reply`; only selected rows have a draft reply.

The Excel file can be imported into Google Sheets. The app does not connect to your Google account.

## Set up your API key privately
Create a file named `.env` in the same folder as `app.py` and add:

```env
OPENAI_API_KEY=your_actual_openai_api_key
OPENAI_MODEL=gpt-5.4-mini
```

The app reads the key on the server and does not display it in the Streamlit page. Do not paste the key into `app.py`, screenshots, chat messages, or GitHub. Keep `.env` private.

## Run locally

```bash
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

## Deploy
Add `OPENAI_API_KEY` to your hosting platform's Secrets settings (for Streamlit Community Cloud, use the app's Secrets settings). Keep `support_messages_200.csv` in the same folder as `app.py`. Do not upload `.env` to GitHub.
