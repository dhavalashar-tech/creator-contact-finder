# Creator Contact Finder

Fills blank Email and Phone cells in the `Unique Creators` sheet of a creator workbook, using the
public channel descriptions returned by the YouTube Data API v3.

- Never overwrites an existing value and never guesses one.
- Only Indian 10-digit mobiles are accepted.
- Each added value shows its source.
- The API key is typed into the app each time. It is not stored here.

## Run locally

    pip install -r requirements.txt
    streamlit run creator_contact_finder.py

Do not commit creator workbooks or API keys. `.gitignore` excludes `.xlsx` and `.csv` files.
