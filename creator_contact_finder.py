"""Creator Contact Finder
Fills blank Email / Phone cells in the 'Unique Creators' sheet from the public
channel descriptions returned by the official YouTube Data API v3.

Run:  pip install -r requirements.txt
      streamlit run creator_contact_finder.py

It never overwrites a value that is already there, and never guesses one.
"""
import io
import re
import unicodedata
from urllib.parse import unquote

import openpyxl
import requests

API = "https://www.googleapis.com/youtube/v3/channels"
SHEET = "Unique Creators"
UCID = "YT Channel ID (UCID)"
NEW_COLS = ["Email Source", "Phone Source", "Lookup Note"]

EMAIL = re.compile(r"[A-Za-z0-9][A-Za-z0-9._%+-]*@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}")
AT = re.compile(r"\s*[\[({]\s*at\s*[\])}]\s*", re.I)
DOT = re.compile(r"\s*[\[({]\s*dot\s*[\])}]\s*", re.I)
WA = re.compile(r"(?:wa\.me/|whatsapp\.com/send/?\?phone=)\+?(\d{10,13})", re.I)
PHONE = re.compile(r"(?<![\w/=@.-])(?:\+?91[\s-]?|0)?([6-9](?:[\s-]?\d){9})(?![\w@])")


class ApiError(Exception):
    pass


def emails_in(text):
    """Emails written in the text, in order, without repeats."""
    t = unicodedata.normalize("NFKC", text or "")
    t = DOT.sub(".", AT.sub("@", t))
    return list(dict.fromkeys(m.lower().rstrip(".") for m in EMAIL.findall(t)))


def mobiles_in(text):
    """Indian 10-digit mobiles written in the text, in order, without repeats."""
    t = unicodedata.normalize("NFKC", text or "")
    found = [n[-10:] for n in WA.findall(t) if len(n) == 10 or (len(n) == 12 and n.startswith("91"))]
    t = re.sub(r"https?://\S+", " ", t)
    found += [re.sub(r"\D", "", m) for m in PHONE.findall(t)]
    return list(dict.fromkeys(n for n in found if re.fullmatch(r"[6-9]\d{9}", n)))


def lookup_key(ucid, link, handle):
    """How YouTube can find this channel: ('id'|'forHandle'|'forUsername', value) or None."""
    if ucid and re.fullmatch(r"UC[\w-]{22}", str(ucid).strip()):
        return "id", str(ucid).strip()
    link = unquote(str(link or ""))
    m = re.search(r"/channel/(UC[\w-]{22})", link)
    if m:
        return "id", m.group(1)
    m = re.search(r"youtube\.com/@([^/?#\s]+)", link, re.I)
    if m:
        return "forHandle", "@" + m.group(1)
    m = re.search(r"/user/([^/?#\s]+)", link, re.I)
    if m:
        return "forUsername", m.group(1)
    m = re.fullmatch(r"@([^\s/()]+)", str(handle or "").strip())
    if m:
        return "forHandle", "@" + m.group(1)
    return None


def call_api(key, **params):
    try:
        r = requests.get(API, params={"part": "snippet", "key": key, **params}, timeout=30)
    except requests.RequestException as e:
        # Never show the raw error: it contains the URL, and the URL contains the key.
        raise ApiError(f"Could not reach YouTube ({type(e).__name__}).") from None
    if r.status_code != 200:
        try:
            msg = r.json()["error"]["message"]
        except Exception:
            msg = r.text[:200]
        raise ApiError(f"YouTube said ({r.status_code}): {msg}")
    return r.json().get("items", [])


def load_rows(ws):
    head = {c.value: c.column for c in ws[1] if c.value}
    missing = [c for c in (UCID, "YT Link", "Channel / Handle", "Email", "Phone") if c not in head]
    if missing:
        raise ValueError("Missing columns: " + ", ".join(missing))
    for name in NEW_COLS:
        if name not in head:
            col = ws.max_column + 1
            ws.cell(1, col, name)
            head[name] = col
    return head


def run(ws, key, progress=lambda done, total: None):
    """Fill blanks in ws. Returns a summary dict."""
    head = load_rows(ws)
    get = lambda r, c: ws.cell(r, head[c]).value
    ids, single, no_key = {}, {}, 0
    for r in range(2, ws.max_row + 1):
        if get(r, "Email") and get(r, "Phone"):
            continue
        if str(get(r, "Lookup Note") or "").startswith("Checked"):
            continue  # done in an earlier run
        k = lookup_key(get(r, UCID), get(r, "YT Link"), get(r, "Channel / Handle"))
        if not k:
            no_key += 1
        elif k[0] == "id":
            ids.setdefault(k[1], []).append(r)
        else:
            single.setdefault(k, []).append(r)

    out = {"emails": 0, "phones": 0, "checked": 0, "not_found": 0, "no_key": no_key, "error": None}

    def fill(rows, item):
        desc = item["snippet"].get("description", "") if item else ""
        mails, phones = emails_in(desc), mobiles_in(desc)
        src = f"YouTube description ({item['id']})" if item else ""
        for r in rows:
            out["checked"] += 1
            if not item:
                out["not_found"] += 1
                ws.cell(r, head["Lookup Note"], "Checked - channel not found on YouTube")
                continue
            note = []
            if not get(r, "Email") and mails:
                ws.cell(r, head["Email"], mails[0])
                ws.cell(r, head["Email Source"], src)
                out["emails"] += 1
                if mails[1:]:
                    note.append("other emails: " + ", ".join(mails[1:]))
            if not get(r, "Phone") and phones:
                c = ws.cell(r, head["Phone"], phones[0])
                c.number_format = "@"
                ws.cell(r, head["Phone Source"], src)
                out["phones"] += 1
                if phones[1:]:
                    note.append("other mobiles: " + ", ".join(phones[1:]))
            ws.cell(r, head["Lookup Note"], "; ".join(["Checked"] + note))

    batches = [list(ids)[i:i + 50] for i in range(0, len(ids), 50)]
    total, done = len(batches) + len(single), 0
    try:
        for b in batches:
            got = {i["id"]: i for i in call_api(key, id=",".join(b), maxResults=50)}
            for u in b:
                fill(ids[u], got.get(u))
            done += 1
            progress(done, total)
        for (param, value), rows in single.items():
            items = call_api(key, **{param: value})
            fill(rows, items[0] if items else None)
            done += 1
            progress(done, total)
    except ApiError as e:
        out["error"] = str(e)  # keep everything found so far
    return out


def main():
    import streamlit as st

    st.set_page_config(page_title="Creator Contact Finder", page_icon="📇")
    st.title("Creator Contact Finder")
    st.write("Fills blank emails and mobile numbers from public YouTube channel descriptions.")
    key = st.text_input("YouTube Data API key", type="password")
    up = st.file_uploader("Creator Master (.xlsx)", type="xlsx")
    if st.button("Find contacts", type="primary", disabled=not (key and up)):
        wb = openpyxl.load_workbook(up)
        if SHEET not in wb.sheetnames:
            st.error(f"No sheet called '{SHEET}' in this file.")
            return
        bar = st.progress(0.0)
        try:
            res = run(wb[SHEET], key.strip(), lambda d, t: bar.progress(d / max(t, 1), f"{d} of {t} requests"))
        except ValueError as e:
            st.error(str(e))
            return
        buf = io.BytesIO()
        wb.save(buf)
        st.session_state["result"] = (res, buf.getvalue())
    if "result" in st.session_state:
        res, data = st.session_state["result"]
        if res["error"]:
            st.warning(res["error"] + " Download what was found, then upload that file to continue.")
        a, b, c = st.columns(3)
        a.metric("Emails added", res["emails"])
        b.metric("Mobiles added", res["phones"])
        c.metric("Creators checked", res["checked"])
        st.caption(f"{res['not_found']} channels not found. {res['no_key']} incomplete rows have no usable YouTube ID or handle.")
        st.download_button("Download updated Excel", data, "Creator_Master_Contacts_Filled.xlsx")


if __name__ == "__main__":
    main()
