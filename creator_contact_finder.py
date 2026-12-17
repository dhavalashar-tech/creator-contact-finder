"""Creator Contact Finder
Fills blank Email / Phone cells in the 'Unique Creators' sheet from public text
returned by the official YouTube Data API v3:
  step 1  the channel description
  step 2  the descriptions of the channel's latest 50 videos, for rows still missing something

Run:  pip install -r requirements.txt
      streamlit run creator_contact_finder.py

It never overwrites a value that is already there, and never guesses one.
"""
import io
import re
import unicodedata
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from urllib.parse import unquote

import openpyxl
import requests
from openpyxl.styles import PatternFill

API = "https://www.googleapis.com/youtube/v3/"
SHEET = "Unique Creators"
UCID = "YT Channel ID (UCID)"
NEW_COLS = ["Email Source", "Phone Source", "Lookup Note", "Video Lookup"]
CHANNEL_FILL = PatternFill("solid", fgColor="C6EFCE")  # green
VIDEO_FILL = PatternFill("solid", fgColor="D9C8F0")  # purple
MIN_VIDEOS = 3  # a contact must repeat in this many videos before it is trusted
WORKERS = 8
MODES = {  # choice shown in the app -> (read channel descriptions, read video descriptions)
    "Both: channel + video descriptions": (True, True),
    "Channel descriptions only (earlier way)": (True, False),
    "Video descriptions only (new way)": (False, True),
}

EMAIL = re.compile(r"[A-Za-z0-9][A-Za-z0-9._%+-]*@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}")
AT = re.compile(r"\s*[\[({]\s*at\s*[\])}]\s*", re.I)
DOT = re.compile(r"\s*[\[({]\s*dot\s*[\])}]\s*", re.I)
WA = re.compile(r"(?:wa\.me/|whatsapp\.com/send/?\?phone=)\+?(\d{10,13})", re.I)
# "Email-name@x.com" / "id-name@x.com": the label is not part of the address.
LABEL = re.compile(r"^(?:e-?mail|mail|gmail|id|at)-+(?=[a-z0-9])", re.I)
# A leading 0 is accepted only before a 9: 0755..., 080... and similar are landline codes.
PHONE = re.compile(r"(?<![\w/=@.-])(?:(?:\+?91[\s-]?)?([6-9](?:[\s-]?\d){9})|0(9(?:[\s-]?\d){9}))(?![\w@])")
# Shop / platform helpdesks that creators paste under videos.
NOT_CREATOR = re.compile(r"^(?:support|care|customercare|customer\.care|help|helpdesk|no-?reply|service|feedback|grievance)\b.*@"
                         r"|@(?:youtube|google|example|amazon|flipkart|meesho|myntra)\.", re.I)


class ApiError(Exception):
    """skip=True: only this channel failed, so the run can go on."""

    def __init__(self, msg, skip=False):
        super().__init__(msg)
        self.skip = skip


def emails_in(text):
    """Emails written in the text, in order, without repeats."""
    t = unicodedata.normalize("NFKC", text or "")
    t = DOT.sub(".", AT.sub("@", t))
    found = (LABEL.sub("", m.lower().rstrip(".")) for m in EMAIL.findall(t))
    return list(dict.fromkeys(m for m in found if not NOT_CREATOR.search(m)))


def mobiles_in(text):
    """Indian 10-digit mobiles written in the text, in order, without repeats."""
    t = unicodedata.normalize("NFKC", text or "")
    found = [n[-10:] for n in WA.findall(t) if len(n) == 10 or (len(n) == 12 and n.startswith("91"))]
    t = re.sub(r"https?://\S+", " ", t)
    found += [re.sub(r"\D", "", a or b) for a, b in PHONE.findall(t)]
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


def call_api(key, resource="channels", **params):
    for attempt in (1, 2):
        try:
            r = requests.get(API + resource, params={"part": "snippet", "key": key, **params}, timeout=30)
        except requests.RequestException as e:
            # Never show the raw error: it contains the URL, and the URL contains the key.
            if attempt == 1:
                continue
            raise ApiError(f"Could not reach YouTube ({type(e).__name__}).") from None
        if r.status_code < 500 or attempt == 2:
            break
    if r.status_code != 200:
        msg, reason = r.text[:200], ""
        try:
            err = r.json()["error"]
            msg = re.sub("<[^>]+>", "", err["message"])
            reason = err["errors"][0]["reason"]
        except Exception:
            pass
        skip = r.status_code == 404 or reason in ("playlistNotFound", "playlistItemsNotAccessible")
        raise ApiError(f"YouTube said ({r.status_code}): {msg}", skip)
    return r.json().get("items", [])


def repeated(texts, finder):
    """Contacts by number of videos they appear in: (trusted, seen too rarely)."""
    n = Counter(c for t in texts for c in finder(t))
    ranked = [c for c, _ in n.most_common()]
    return [c for c in ranked if n[c] >= MIN_VIDEOS], [c for c in ranked if n[c] < MIN_VIDEOS], n


def video_texts(key, how, value):
    """(channel id, descriptions of its latest 50 videos). None if the channel is gone."""
    if how != "id":
        items = call_api(key, **{how: value})
        if not items:
            return None
        value = items[0]["id"]
    try:
        # A channel's uploads playlist has its own ID with UU in place of UC.
        items = call_api(key, "playlistItems", playlistId="UU" + value[2:], maxResults=50)
    except ApiError as e:
        if not e.skip:
            raise
        items = []  # no public videos
    return value, [i["snippet"].get("description", "") for i in items]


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


def run(ws, key, progress=lambda done, total, label: None, channels=True, videos=True):
    """Fill blanks in ws. Returns a summary dict."""
    head = load_rows(ws)
    get = lambda r, c: ws.cell(r, head[c]).value
    out = {"emails": 0, "phones": 0, "v_emails": 0, "v_phones": 0, "checked": 0, "v_checked": 0,
           "not_found": 0, "no_key": 0, "error": None}

    def put(r, col, value, source, fill, counter):
        c = ws.cell(r, head[col], value)
        c.number_format, c.fill = "@", fill
        ws.cell(r, head[col + " Source"], source)
        out[counter] += 1

    def add_note(r, text):
        old = get(r, "Lookup Note")
        ws.cell(r, head["Lookup Note"], f"{old}; {text}" if old else text)

    def note_of(r):
        return str(get(r, "Lookup Note") or "")

    # ---- which rows need what
    ids, single, keys = {}, {}, {}
    for r in range(2, ws.max_row + 1):
        if get(r, "Email") and get(r, "Phone"):
            continue
        k = lookup_key(get(r, UCID), get(r, "YT Link"), get(r, "Channel / Handle"))
        if not k:
            out["no_key"] += 1
            continue
        keys[r] = k
        if not channels or "Checked" in note_of(r):
            continue  # step 1 is switched off, or was done in an earlier run
        (ids.setdefault(k[1], []) if k[0] == "id" else single.setdefault(k, [])).append(r)

    # ---- step 1: channel descriptions
    def fill(rows, item):
        desc = item["snippet"].get("description", "") if item else ""
        mails, phones = emails_in(desc), mobiles_in(desc)
        src = f"YouTube description ({item['id']})" if item else ""
        for r in rows:
            out["checked"] += 1
            if not item:
                out["not_found"] += 1
                add_note(r, "Checked - channel not found on YouTube")
                continue
            keys[r] = ("id", item["id"])
            add_note(r, "Checked")
            if not get(r, "Email") and mails:
                put(r, "Email", mails[0], src, CHANNEL_FILL, "emails")
                if mails[1:]:
                    add_note(r, "other emails: " + ", ".join(mails[1:]))
            if not get(r, "Phone") and phones:
                put(r, "Phone", phones[0], src, CHANNEL_FILL, "phones")
                if phones[1:]:
                    add_note(r, "other mobiles: " + ", ".join(phones[1:]))

    # ---- step 2: video descriptions
    def fill_videos(rows, res):
        if res is None:
            for r in rows:
                ws.cell(r, head["Video Lookup"], "Channel not found")
            return
        cid, texts = res
        for r in rows:
            out["v_checked"] += 1
            ws.cell(r, head["Video Lookup"], f"Checked {len(texts)} videos")
            for col, finder, counter in (("Email", emails_in, "v_emails"), ("Phone", mobiles_in, "v_phones")):
                if get(r, col):
                    continue
                good, rare, n = repeated(texts, finder)
                if good:
                    put(r, col, good[0], f"YouTube video descriptions, {n[good[0]]} of {len(texts)} videos ({cid})",
                        VIDEO_FILL, counter)
                more = good[1:4] + rare[:3]
                if more:
                    add_note(r, f"{col.lower()} also seen in videos, not verified: "
                             + ", ".join(f"{c} ({n[c]}x)" for c in more))

    try:
        batches = [list(ids)[i:i + 50] for i in range(0, len(ids), 50)]
        total, done = len(batches) + len(single), 0
        label = "Channel descriptions"
        for b in batches:
            got = {i["id"]: i for i in call_api(key, id=",".join(b), maxResults=50)}
            for u in b:
                fill(ids[u], got.get(u))
            done += 1
            progress(done, total, label)
        for (param, value), rows in single.items():
            items = call_api(key, **{param: value})
            fill(rows, items[0] if items else None)
            done += 1
            progress(done, total, label)

        todo = {}
        for r, k in keys.items() if videos else ():
            if (get(r, "Email") and get(r, "Phone")) or get(r, "Video Lookup") or "not found" in note_of(r):
                continue
            todo.setdefault(k, []).append(r)
        jobs = list(todo)
        with ThreadPoolExecutor(WORKERS) as pool:
            for i in range(0, len(jobs), WORKERS * 4):
                chunk = jobs[i:i + WORKERS * 4]
                futures = [pool.submit(video_texts, key, *k) for k in chunk]
                failed = None
                for k, fut in zip(chunk, futures):
                    try:
                        fill_videos(todo[k], fut.result())
                    except ApiError as e:
                        failed = failed or e
                if failed:
                    raise failed
                progress(i + len(chunk), len(jobs), "Video descriptions")
    except ApiError as e:
        out["error"] = str(e)  # keep everything found so far
    return out


def main():
    import streamlit as st

    st.set_page_config(page_title="Creator Contact Finder", page_icon="📇")
    st.title("Creator Contact Finder")
    st.write("Fills blank emails and mobile numbers from public YouTube channel and video descriptions.")
    key = st.text_input("YouTube Data API key", type="password")
    up = st.file_uploader("Creator Master (.xlsx)", type="xlsx")
    mode = st.radio("Where should it look?", list(MODES))
    if st.button("Find contacts", type="primary", disabled=not (key and up)):
        wb = openpyxl.load_workbook(up)
        if SHEET not in wb.sheetnames:
            st.error(f"No sheet called '{SHEET}' in this file.")
            return
        bar = st.progress(0.0)
        try:
            res = run(wb[SHEET], key.strip(), lambda d, t, label: bar.progress(d / max(t, 1), f"{label} ({d} of {t})"),
                      *MODES[mode])
        except ValueError as e:
            st.error(str(e))
            return
        buf = io.BytesIO()
        wb.save(buf)
        st.session_state["result"] = (res, buf.getvalue(), mode)
    if "result" in st.session_state:
        res, data, used = st.session_state["result"]
        st.subheader("Result")
        st.caption(f"Searched: {used}")
        if res["error"]:
            st.warning(res["error"] + " Download what was found, then upload that file to continue.")
        a, b = st.columns(2)
        a.metric("Emails added", res["emails"] + res["v_emails"])
        a.caption(f"{res['emails']} from channel descriptions, {res['v_emails']} from videos")
        b.metric("Mobiles added", res["phones"] + res["v_phones"])
        b.caption(f"{res['phones']} from channel descriptions, {res['v_phones']} from videos")
        st.write("🟩 Green cells came from the channel description. 🟪 Purple cells came from video descriptions.")
        st.caption(f"Channel descriptions checked for {res['checked']} creators, videos for {res['v_checked']}. "
                   f"{res['not_found']} channels not found. "
                   f"{res['no_key']} incomplete rows have no usable YouTube ID or handle.")
        st.info("Your results are only in the file below. The file you uploaded is not changed.")
        st.download_button("Download updated Excel", data, "Creator_Master_Contacts_Filled.xlsx")


if __name__ == "__main__":
    main()
