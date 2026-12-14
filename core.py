"""Core logic for the MCC allotment mapper (no Streamlit imports, so it is easy to test)."""
import collections
import difflib
import io
import math
import re

import pandas as pd
import pdfplumber

FORMAT_COLS = ["Alloted Institute", "Institute Code", "State", "Institute Name", "Institute Type"]
MAP_COLS = ["Institute Code", "State", "Institute Name", "Institute Type"]

# Column layout of an MCC allotment table:
#   [ID columns] + [one 4-column block per earlier round] + [7-column block for the current round]
ID_NAMES = {1: ["Rank"], 2: ["Rank", "Roll No"], 3: ["SNo", "Rank", "Roll No"]}
PREVIOUS = ["Quota", "Institute", "Course", "Remarks"]
CURRENT = ["Quota", "Institute", "Course", "Allotted Category", "Candidate Category", "Option No", "Remarks"]


# ---------- text helpers ----------
def norm(s):
    """Collapse line breaks / repeated spaces so PDF text and Format.xlsx text compare equal."""
    if s is None:
        return ""
    return re.sub(r"\s+", " ", str(s).replace("\xa0", " ")).strip()


def norm_key(s):
    """Match key: ONLY the letters and digits, lower-case. Spaces, line breaks, commas, hyphens,
    brackets and every other symbol are ignored, so 'Po-\nLaxmiposi' == 'Po- Laxmiposi' == 'po laxmiposi'."""
    return re.sub(r"[^a-z0-9]", "", norm(s).lower())


# ---------- PDF extraction ----------
# FAST path: PyMuPDF reads the table cell boxes and words directly (roughly 20x faster than
# pdfplumber's table detection). Same approach as the UG mapper script. If PyMuPDF is not
# installed, or finds no tables, we fall back to pdfplumber automatically.
try:
    import pymupdf as _pymupdf
except ImportError:  # older PyMuPDF versions install as "fitz"
    try:
        import fitz as _pymupdf
    except ImportError:
        _pymupdf = None


def fast_available():
    return _pymupdf is not None


def page_count(path):
    if _pymupdf is not None:
        with _pymupdf.open(path) as doc:
            return len(doc)
    with pdfplumber.open(path) as pdf:
        return len(pdf.pages)


def _page_rows_fast(page):
    """Table rows of one PyMuPDF page as lists of cell texts (visual order)."""
    import bisect

    M = page.rotation_matrix
    cells = []
    for d in page.get_drawings():
        r = _pymupdf.Rect(d["rect"]) * M
        if r.width > 3 and r.height > 3:
            cells.append((round(r.y0, 1), round(r.y1, 1), r.x0, r.x1))
    if not cells:
        return []
    rows = {}
    for y0, y1, x0, x1 in cells:
        rows.setdefault((y0, y1), []).append((x0, x1))
    row_keys = sorted(rows)
    row_cells = [sorted(set(rows[k])) for k in row_keys]
    row_y0 = [k[0] for k in row_keys]
    col_x0 = [[c[0] for c in rc] for rc in row_cells]
    texts = [[[] for _ in rc] for rc in row_cells]
    for w in page.get_text("words"):
        r = _pymupdf.Rect(w[:4]) * M
        cx, cy = (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2
        i = bisect.bisect_right(row_y0, cy) - 1
        if i < 0 or cy > row_keys[i][1]:
            continue
        j = bisect.bisect_right(col_x0[i], cx) - 1
        if j < 0 or cx > row_cells[i][j][1]:
            continue
        texts[i][j].append((round(r.y0), r.x0, w[4]))
    return [[" ".join(t[2] for t in sorted(cell)) for cell in tr] for tr in texts]


def extract_pages(path, start, end, engine="fast"):
    """Return [(page_no, row_cells), ...] for pages start..end-1 (0-based).
    engine="fast" uses PyMuPDF when installed; engine="plumber" forces the slower pdfplumber reader.
    Safe to run in a worker process."""
    out = []
    if engine == "fast" and _pymupdf is not None:
        doc = _pymupdf.open(path)
        try:
            for i in range(start, min(end, len(doc))):
                for row in _page_rows_fast(doc[i]):
                    out.append((i + 1, row))
        finally:
            doc.close()
        return out
    with pdfplumber.open(path) as pdf:
        for i in range(start, min(end, len(pdf.pages))):
            for table in pdf.pages[i].extract_tables():
                for row in table:
                    out.append((i + 1, row))
    return out


def label_columns(n):
    """Work out column names from the number of columns. Returns (names, default_institute_column)."""
    for k in range(4):  # k = number of earlier-round blocks
        rem = n - len(CURRENT) - len(PREVIOUS) * k
        if rem in ID_NAMES:
            names = list(ID_NAMES[rem])
            for r in range(1, k + 1):
                names += [f"R{r} {x}" for x in PREVIOUS]
            names += [f"R{k + 1} {x}" for x in CURRENT]
            return names, f"R{k + 1} Institute"
    return [f"Col {i + 1}" for i in range(n)], None


def _header_names(rows, n):
    """Use the PDF's own header row when there is exactly one with n cells and unique names."""
    for _, row in rows:
        cells = [norm(c) for c in row if c is not None]
        if len(cells) == n and cells[0].lower().replace(".", "") in ("sno", "rank"):
            names = [x.replace("Alloted", "Allotted") for x in cells]
            if len(set(names)) == n and all(names):
                return names
    return None


def rows_to_df(rows):
    """Turn raw table rows into a clean DataFrame. Returns (df, skipped_rows, default_institute_col)."""
    recs = []
    for page, row in rows:
        cells = [norm(c) for c in row if c is not None]  # None = merged-cell artefact
        if cells and re.fullmatch(r"\d+", cells[0]):  # data rows start with a number
            recs.append((page, cells))
    if not recs:
        raise ValueError("No data rows found. Is this an MCC allotment PDF with a text layer?")
    n = collections.Counter(len(c) for _, c in recs).most_common(1)[0][0]
    good = [(p, c) for p, c in recs if len(c) == n]
    skipped = [(p, c) for p, c in recs if len(c) != n]
    names = _header_names(rows, n)  # real headers (single-round PDFs)
    if names:
        default_inst = next((x for x in reversed(names) if "Institute" in x), None)  # latest round
    else:  # multi-round PDFs: work the names out from the column count
        names, default_inst = label_columns(n)
    df = pd.DataFrame([c for _, c in good], columns=names)
    for col in names:
        if col in ("SNo", "Rank", "Roll No") or col.endswith("Option No"):
            df[col] = df[col].map(lambda v: int(v) if v.isdigit() else v)
    df["PDF Page"] = [p for p, _ in good]
    return df, skipped, default_inst


# ---------- Format.xlsx ----------
def load_format(src):
    fmt = pd.read_excel(src)
    missing = [c for c in FORMAT_COLS if c not in fmt.columns]
    if missing:
        raise ValueError(f"Format file is missing columns: {', '.join(missing)}")
    fmt = fmt.copy()
    fmt["key"] = fmt["Alloted Institute"].map(norm_key)
    fmt["text"] = fmt["Alloted Institute"].map(lambda s: norm(s).lower())
    conflicts = int((fmt.groupby("key")["Institute Code"].nunique() > 1).sum())
    return fmt.drop_duplicates("key"), conflicts


def option_labels(fmt):
    """{'700367 | Institute Name': row} for the manual-mapping dropdown."""
    uniq = fmt.drop_duplicates(["Institute Code", "Institute Name"])
    return {f"{r['Institute Code']} | {r['Institute Name']}": r for _, r in uniq.iterrows()}


def guess_institute_col(df, fmt, default=None):
    """Pick the column whose values best match Format.xlsx institute texts
    (ties go to the later column, i.e. the latest round). Falls back to `default`."""
    keys = set(fmt["key"])
    best, best_rate = None, 0.0
    for col in df.columns:
        if col == "PDF Page":
            continue
        vals = df[col].astype(str).map(norm_key)
        vals = vals[~vals.isin(["-", ""])]
        if vals.empty:
            continue
        if len(vals) > 2000:
            vals = vals.sample(2000, random_state=0)
        rate = float(vals.isin(keys).mean())
        if rate > 0 and rate >= best_rate:
            best, best_rate = col, rate
    return best if best_rate >= 0.3 else default


# ---------- mapping ----------
def map_institutes(df, inst_col, fmt, manual=None):
    """Add Institute Code/State/Name/Type (+ Match Source) after inst_col.
    manual = {norm_key: Format row} for hand-mapped institutes. Returns (mapped_df, unmatched_df)."""
    manual = manual or {}
    lookup = fmt.set_index("key")[MAP_COLS]
    keys = df[inst_col].map(norm_key)
    mapped = lookup.reindex(keys.values).reset_index(drop=True)
    mapped.index = df.index
    source = mapped["Institute Code"].notna().map({True: "Exact", False: ""})
    # Round 1 PDFs write "<institute name>,<full address>"; Format.xlsx has only the name.
    # Match when a Format entry is the start of the PDF text AND a comma follows it in the original
    # text (so "Surat" never matches "Suratgarh"). Longest Format entry wins.
    fkeys = sorted((k for k in lookup.index if k), key=len, reverse=True)
    unresolved_keys = set(keys[mapped["Institute Code"].isna()]) - {"-", ""}
    originals = df[inst_col].groupby(keys).first()
    for k in unresolved_keys:
        text = norm(originals[k]).lower()
        pos = [m.start() for m in re.finditer(r"[a-z0-9]", text)]  # where each key character sits in the text
        for fk in fkeys:
            n = len(fk)
            if n < len(k) and k.startswith(fk) and "," in text[pos[n - 1] + 1: pos[n]]:
                mask = keys.eq(k) & mapped["Institute Code"].isna()
                for col in MAP_COLS:
                    mapped.loc[mask, col] = lookup.at[fk, col]
                source[mask] = "Prefix"
                break
    for key, row in manual.items():
        mask = keys.eq(key) & mapped["Institute Code"].isna()
        for col in MAP_COLS:
            mapped.loc[mask, col] = row[col]
        source[mask] = "Manual"
    codes = pd.to_numeric(mapped["Institute Code"], errors="coerce")
    if codes.notna().sum() == mapped["Institute Code"].notna().sum():
        mapped["Institute Code"] = codes.astype("Int64")
    out = df.copy()
    pos = out.columns.get_loc(inst_col) + 1
    for i, col in enumerate(MAP_COLS):
        out.insert(pos + i, col, mapped[col])
    out.insert(pos + len(MAP_COLS), "Match Source", source)

    unresolved = mapped["Institute Code"].isna() & ~keys.isin(["-", ""])
    tmp = pd.DataFrame({"key": keys[unresolved], "orig": df.loc[unresolved, inst_col]})
    unmatched = (
        tmp.groupby("key").agg(orig=("orig", "first"), rows=("orig", "size")).reset_index()
        .sort_values("rows", ascending=False).reset_index(drop=True)
    )
    unmatched = unmatched.rename(columns={"orig": "Institute (PDF)", "rows": "Rows"})
    return out, unmatched


def _tokens(text):
    return set(re.findall(r"[a-z0-9]+", text.lower().replace(".", "")))


def suggest(texts, fmt, labels_by_key, limit=300, threshold=0.35):
    """Closest Format entry for each unmatched institute text, using rarity-weighted word overlap
    (rare words like a town name count more than 'government medical college').
    Only the first `limit` keys get a suggestion, to stay fast."""
    cands = [
        (r["key"], _tokens(f"{r['text']} {r['Institute Name']}")) for _, r in fmt.iterrows()
    ]
    df_count = collections.Counter(t for _, toks in cands for t in toks)
    n = len(cands)
    weight = lambda t: math.log((n + 1) / (df_count.get(t, 0) + 1)) + 1
    cand_w = [(k, toks, sum(weight(t) for t in toks)) for k, toks in cands]
    out = []
    for i, k in enumerate(texts):
        if i >= limit:
            out.append("")
            continue
        toks = _tokens(k)
        tw = sum(weight(t) for t in toks) or 1
        best, best_score = None, 0.0
        for ck, ctoks, cw in cand_w:
            shared = sum(weight(t) for t in toks & ctoks)
            if not shared:
                continue
            score = shared / ((tw * cw) ** 0.5)
            if score > best_score:
                best, best_score = ck, score
        out.append(labels_by_key.get(best, "") if best and best_score >= threshold else "")
    return out


def labels_by_key(fmt):
    return {r["key"]: f"{r['Institute Code']} | {r['Institute Name']}" for _, r in fmt.iterrows()}


# ---------- Excel export ----------
def to_excel(df, unmatched, additions):
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="Allotment", index=False)
        unmatched.drop(columns=[c for c in ["key"] if c in unmatched.columns]).to_excel(w, sheet_name="Unmatched", index=False)
        additions.to_excel(w, sheet_name="Format additions", index=False)
        for ws in w.book.worksheets:
            for c in ws[1]:
                c.font = Font(name="Arial", bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="305496")
                c.alignment = Alignment(wrap_text=True, vertical="center")
            for i, col in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 200)), 1):
                width = max((len(str(c.value)) for c in col if c.value is not None), default=8)
                ws.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 8), 60)
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
    return bio.getvalue()
