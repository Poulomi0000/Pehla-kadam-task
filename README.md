# Pehla Kadam Support Studio

You can download the zip file and in the .env file replace the Open AI key with your own Open AI Api key

## Included files
- `app.py` — Streamlit app
- `support_messages_200.csv` — included 200-message dataset (loads automatically)
- `requirements.txt` — Python dependencies
- `.env` — create this locally; never commit or share it and to re-run this paste your own Open AI key.
- `.gitignore` — excludes secrets and local Python files from Git

## What the app does
1. Loads `support_messages_200.csv` automatically; no CSV upload is needed. Anyone can upload any other csv file and rerun the workflow
2. Classifies all messages into the eight policy intents and you can download the same.
3. Selects up to 10 messages, prioritising one from each intent present.
4. Drafts policy-aligned replies for those selected messages.
5. Exports an Excel file with exactly `message_id`, `intent`, and `draft_reply`; only selected rows have a draft reply.
6. The workflow first needs to tag the messages with intents after that the generate reply will work.

The Excel file can be imported into Google Sheets. The app does not connect to your Google account.

## Set up your API key privately
Create a file named `.env` in the same folder as `app.py` and add:

```env
OPENAI_API_KEY=your_actual_openai_api_key
OPENAI_MODEL=gpt-5.4-mini
```

The app reads the key on the server and does not display it in the Streamlit page. Do not paste the key into `app.py`, screenshots, chat messages, or GitHub. Keep `.env` private.

## Run locally
python -m pip install -r requirements.txt
python -m streamlit run app.py

```bash
python -m pip install -r requirements.txt
python -m streamlit run app.py
```


