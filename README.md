# Creator Contact Finder

Fills blank Email and Phone cells in the `Unique Creators` sheet of a creator workbook, using the
public text returned by the YouTube Data API v3:

1. the channel description (green cells)
2. the latest 50 video descriptions, for creators still missing something (purple cells)

You can choose channel descriptions only, video descriptions only, or both.

- Never overwrites an existing value and never guesses one.
- Only Indian 10-digit mobiles are accepted.
- A contact from videos is filled only if it repeats in at least 3 videos. Rarer ones go in the note.
- Each added value shows its source.
- The API key is typed into the app each time. It is not stored here.

## Run locally

    pip install -r requirements.txt
    streamlit run creator_contact_finder.py

Do not commit creator workbooks or API keys. `.gitignore` excludes `.xlsx` and `.csv` files.
