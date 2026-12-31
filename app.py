import datetime as dt
import io
import urllib.parse
from concurrent.futures import ThreadPoolExecutor, as_completed

import pandas as pd
import streamlit as st

import engine

st.set_page_config(page_title="Ratings Tracker", layout="wide")
st.title("Ratings Tracker")

master = st.file_uploader("1. Your master tracker (Ratings Tracker.xlsx)", type="xlsx")
emails = st.file_uploader("2. Today's rating emails (.msg)", type="msg", accept_multiple_files=True)
saved = st.file_uploader("3. Optional: saved rationale files (PDF or HTML), if a link cannot be opened",
                         type=["pdf", "html", "htm"], accept_multiple_files=True)
open_links = st.checkbox("Open the rationale links in the emails", value=True)

if st.button("Process", type="primary", disabled=not (master and emails)):
    step = st.empty()
    step.info("Step 1: reading your tracker...")
    try:
        tracker = engine.Tracker(master.getvalue())
    except Exception as exc:
        st.error(f"Could not read the tracker: {exc}")
        st.stop()
    results, summary = [], []
    for f in emails:
        step.info(f"Step 2: reading {f.name}...")
        try:
            agency, entries = engine.read_email(f.getvalue(), f.name)
        except Exception as exc:
            agency, entries = "Unreadable", []
            st.error(f"{f.name}: {exc}")
        if not entries:
            st.error(f"{f.name}: no rating entries read. Check this email by hand.")
        results += engine.screen(entries, tracker)
        summary.append({"Email": f.name, "Agency": agency, "Entries read": len(entries)})

    step.info("Step 3: checking rationales...")
    documents = [(s.name, engine.document_text(s.getvalue(), s.name)) for s in saved or []]
    wanted = [r for r in results if r["status"] in (engine.ADD, engine.CHECK)]
    bar = st.progress(0.0, "Reading rationales")
    def load(r):
        name = engine.norm_name(r["row"]["Issuer Name/Entity"])
        text = next((t for _, t in documents if name in engine.norm_name(t[:4000])), "")
        if not text and open_links and r["link"]:
            return r, name, *engine.fetch_text(r["link"])
        return r, name, text, ""

    with ThreadPoolExecutor(max_workers=8) as pool:
        for i, job in enumerate(as_completed([pool.submit(load, r) for r in wanted])):
            r, name, text, problem = job.result()
            if text and name.split()[0] in text.lower():
                engine.enrich(r, text)
            else:
                r["reason"] += f" | Rationale not read: {problem or 'no matching text'}"
            bar.progress((i + 1) / len(wanted), "Reading rationales")
    bar.empty()
    step.success("Finished. Results are below.")
    st.session_state.update(results=results, summary=summary, tracker=tracker)

if "results" in st.session_state:
    results, tracker = st.session_state.results, st.session_state.tracker
    st.table(pd.DataFrame(st.session_state.summary))
    counts = pd.Series([r["status"] for r in results]).value_counts()
    for col, label in zip(st.columns(4), [engine.ADD, engine.CHECK, engine.DONE, engine.OUT]):
        col.metric(label, int(counts.get(label, 0)))

    st.subheader("Tracker rows")
    open_rows = [r for r in results if r["status"] in (engine.ADD, engine.CHECK)]
    def grid(rows, key):
        table = pd.DataFrame([{
            "Include": r["status"] == engine.ADD, **{k: str(v) for k, v in r["row"].items()},
            "Why": r["reason"], "Open rationale": r["link"],
            "Look up company": "https://www.google.com/search?q=" + urllib.parse.quote(
                r["row"]["Issuer Name/Entity"] + " promoter group industry")} for r in rows])
        return st.data_editor(table, hide_index=True, key=key, column_config={
            "Open rationale": st.column_config.LinkColumn(display_text="open"),
            "Look up company": st.column_config.LinkColumn(display_text="search")})

    if open_rows:
        frames = []
        confirmed = [r for r in open_rows if r["status"] == engine.ADD]
        doubtful = [r for r in open_rows if r["status"] == engine.CHECK]
        if confirmed:
            frames.append(grid(confirmed, "confirmed"))
        else:
            st.info("No new row is confirmed by the rules.")
        if doubtful:
            st.subheader("Not confirmed: NOT added unless you tick them")
            st.caption("The email alone does not show that these qualify. Open the release first.")
            frames.append(grid(doubtful, "doubtful"))
        edited = pd.concat(frames, ignore_index=True)
        chosen = []
        for _, rec in edited[edited["Include"]].iterrows():
            row = {k: rec[k] for k in engine.COLUMNS}
            try:
                row["Date"] = dt.date.fromisoformat(row["Date"])
            except ValueError:
                st.error(f"Date for {row['Issuer Name/Entity']} must look like 2026-12-30")
                st.stop()
            blanks = [k for k in engine.COLUMNS if not str(row[k]).strip()]
            if blanks:
                st.warning(f"{row['Issuer Name/Entity']}: still blank: {', '.join(blanks)}")
            chosen.append(row)
        if chosen:
            st.download_button(f"Download updated tracker (+{len(chosen)} rows)", tracker.append(chosen),
                               f"Ratings Tracker {dt.date.today():%d %b %Y}.xlsx")
        else:
            st.info("No rows ticked, so there is nothing to add.")
    else:
        st.success("Nothing new to add from these emails.")

    log = pd.DataFrame([{"Status": r["status"], "Reason": r["reason"], "Agency": r["row"]["Rating Agency"],
                         "Issuer": r["row"]["Issuer Name/Entity"], "Email section": r["email_section"],
                         "Email text": r["email_text"], "Link": r["link"]} for r in results])
    with st.expander(f"Every entry in the emails ({len(log)})"):
        st.dataframe(log, hide_index=True)
    buffer = io.BytesIO()
    log.to_excel(buffer, index=False)
    st.download_button("Download screening log", buffer.getvalue(), "Screening log.xlsx")
