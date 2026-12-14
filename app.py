"""MCC allotment PDF -> Excel, with institute mapping against Format.xlsx.

Run:  streamlit run app.py
"""
import os
import tempfile
from concurrent.futures import ProcessPoolExecutor
from concurrent.futures.process import BrokenProcessPool

import pandas as pd
import streamlit as st

import core

st.set_page_config(page_title="MCC Allotment Mapper", page_icon="🗂️", layout="wide")
st.title("MCC allotment → Excel mapper")
st.caption("Upload the allotment PDF and Format.xlsx, extract, map institutes, fix any unmatched ones by hand, download.")

workers = st.sidebar.slider(
    "Parallel workers", 1, 8, 1,
    help="1 is the safest and already fast (about 30 seconds for a 1,700-page PDF). "
         "Raise it only if you want to try several CPU cores; if it fails, the app falls back to 1.",
)
if not core.fast_available():
    st.sidebar.warning("PyMuPDF is not installed, so extraction uses the slow reader. "
                       "Run: python -m pip install pymupdf")

col1, col2 = st.columns(2)
pdf_file = col1.file_uploader("Allotment PDF", type="pdf")
fmt_file = col2.file_uploader("Format.xlsx (institute lookup)", type=["xlsx"])


def run_extraction(pdf_bytes, n_workers, bar, engine="fast"):
    with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as f:
        f.write(pdf_bytes)
        path = f.name
    try:
        total = core.page_count(path)
        step = 40
        ranges = [(s, min(s + step, total)) for s in range(0, total, step)]
        rows = []
        if n_workers > 1:
            try:
                with ProcessPoolExecutor(max_workers=n_workers) as ex:
                    futures = [ex.submit(core.extract_pages, path, a, b, engine) for a, b in ranges]
                    for k, fut in enumerate(futures, 1):
                        rows += fut.result()
                        bar.progress(k / len(futures), text=f"Extracted {min(k * step, total)} of {total} pages")
                return rows
            except BrokenProcessPool:
                st.warning("Parallel extraction was blocked or crashed on this PC. "
                           "Switching to a single process, which is still fast.")
                rows = []
        for k, (a, b) in enumerate(ranges, 1):  # single process
            rows += core.extract_pages(path, a, b, engine)
            bar.progress(k / len(ranges), text=f"Extracted {b} of {total} pages")
        return rows
    finally:
        os.remove(path)


@st.cache_data(show_spinner=False)
def read_format(data):
    import io
    return core.load_format(io.BytesIO(data))


if not pdf_file or not fmt_file:
    st.info("Upload both files to begin.")
    st.stop()

sig = (pdf_file.name, pdf_file.size)

# ---------- 1. Extract ----------
if st.session_state.get("sig") != sig:
    st.session_state.pop("df", None)
    st.session_state.pop("xlsx", None)

if "df" not in st.session_state:
    if st.button("Extract tables from PDF", type="primary"):
        bar = st.progress(0.0, text="Starting…")
        try:
            try:
                rows = run_extraction(pdf_file.getvalue(), workers, bar, "fast")
                df, skipped, default_inst = core.rows_to_df(rows)
            except ValueError:  # fast reader found no rows -> retry with the slower reader
                st.info("Fast reader found no tables; retrying with the slower reader.")
                rows = run_extraction(pdf_file.getvalue(), workers, bar, "plumber")
                df, skipped, default_inst = core.rows_to_df(rows)
        except Exception as e:  # show a readable error instead of a traceback
            st.error(f"Extraction failed: {e}")
            st.stop()
        st.session_state.update(sig=sig, df=df, skipped=skipped, default_inst=default_inst)
        bar.empty()
        st.rerun()
    st.stop()

df = st.session_state["df"]
skipped = st.session_state["skipped"]
default_inst = st.session_state["default_inst"]

st.success(f"Extracted {len(df):,} rows from {df['PDF Page'].nunique():,} pages.")
if skipped:
    with st.expander(f"⚠️ {len(skipped)} rows had an unexpected column count and were left out"):
        st.dataframe(pd.DataFrame([[p] + c for p, c in skipped]).fillna(""), use_container_width=True)

# ---------- 2. Options ----------
try:
    fmt, conflicts = read_format(fmt_file.getvalue())
except Exception as e:
    st.error(str(e))
    st.stop()
if conflicts:
    st.warning(f"{conflicts} institute texts in Format.xlsx map to more than one code. The first entry is used.")

inst_cols = [c for c in df.columns if c != "PDF Page"]
# Always the LATEST round in the file (Round 3 file -> Round 3, Round 2 file -> Round 2, ...).
# Only if the layout wasn't recognised do we fall back to the column that best matches Format.xlsx.
start_col = default_inst if default_inst in inst_cols else core.guess_institute_col(df, fmt, None)
c1, c2, c3 = st.columns([2, 2, 2])
inst_col = c1.selectbox(
    "Institute column to map (latest round)", inst_cols,
    index=inst_cols.index(start_col) if start_col in inst_cols else 0,
    help="Defaults to the latest round in the PDF. Earlier rounds' columns are left as they are, unmapped.",
)
only_seats = c2.checkbox("Keep only rows allotted a seat in this round", value=False,
                         help="Tick to drop candidates with '-' in this round. Unticked keeps every row.")
round_label = c3.text_input("Round label for 'Format additions' sheet", value="Round 3")

# ---------- 3. Map + manual fixes ----------
_, unmatched = core.map_institutes(df, inst_col, fmt)
label_rows = core.option_labels(fmt)
manual = {}

if unmatched.empty:
    st.success("Every institute in this column matched Format.xlsx.")
else:
    st.subheader(f"Unmatched institutes ({len(unmatched)})")
    st.caption("Pick the right institute in 'Map to' for each one. Suggestions are best guesses, so check them.")
    prefill = st.toggle("Pre-fill 'Map to' with the suggestions", value=False)
    with st.spinner("Finding close matches…"):
        suggestions = core.suggest(list(unmatched["key"]), fmt, core.labels_by_key(fmt))
    table = unmatched[["Institute (PDF)", "Rows"]].copy()
    table["Suggested match"] = suggestions
    table["Map to"] = suggestions if prefill else [None] * len(table)
    edited = st.data_editor(
        table,
        hide_index=True,
        use_container_width=True,
        disabled=["Institute (PDF)", "Rows", "Suggested match"],
        column_config={
            "Map to": st.column_config.SelectboxColumn("Map to", options=sorted(label_rows), width="large"),
        },
        key=f"editor_{sig}_{prefill}_{inst_col}",
    )
    for (_, orig), (_, row) in zip(unmatched.iterrows(), edited.iterrows()):
        if row["Map to"] and row["Map to"] in label_rows:
            manual[orig["key"]] = label_rows[row["Map to"]]

final, remaining = core.map_institutes(df, inst_col, fmt, manual)
if only_seats:
    final = final[~final[inst_col].isin(["-", ""])]

m1, m2, m3, m4, m5 = st.columns(5)
m1.metric("Rows", f"{len(final):,}")
m2.metric("Exact matches", f"{(final['Match Source'] == 'Exact').sum():,}")
m3.metric("Name + address matches", f"{(final['Match Source'] == 'Prefix').sum():,}",
          help="The PDF text is a Format.xlsx entry followed by the institute's address.")
m4.metric("Manual matches", f"{(final['Match Source'] == 'Manual').sum():,}")
m5.metric("Still unmatched (rows)", f"{int(remaining['Rows'].sum()) if len(remaining) else 0:,}")

st.dataframe(final.head(300), use_container_width=True)

# ---------- 4. Export ----------
additions = pd.DataFrame(
    [
        {
            "Alloted Institute": unmatched.loc[unmatched["key"] == k, "Institute (PDF)"].iloc[0],
            **{c: row[c] for c in core.MAP_COLS},
            "Rounds": round_label,
        }
        for k, row in manual.items()
    ],
    columns=core.FORMAT_COLS + ["Rounds"],
)

if st.button("Prepare Excel file"):
    with st.spinner("Building workbook…"):
        st.session_state["xlsx"] = core.to_excel(final, remaining, additions)
if "xlsx" in st.session_state:
    st.download_button(
        "⬇️ Download Excel",
        st.session_state["xlsx"],
        file_name=os.path.splitext(pdf_file.name)[0] + "_mapped.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.caption("Rebuild the file after changing any mapping above. The 'Format additions' sheet is ready to paste into Format.xlsx.")
