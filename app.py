import io
import re

import openpyxl
import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl.styles import Alignment

CLAUSE_RE = re.compile(r"^[A-Z]{0,3}\d+(\.\d+)*[A-Z]?(\(\w+\))?$")


def norm(s):
    s = str(s or "").upper()
    s = re.sub(r"^(CL\.?|CLAUSE)\s*", "", s)
    return re.sub(r"\s+", "", s).rstrip(".-:")


def no_prefix(k):
    return re.sub(r"^[A-Z]+(?=\d)", "", k)


def clean(t):
    return re.sub(r"[ \t]+", " ", str(t or "").replace("\r", "")).strip()


def add(out, key, field, text, sep):
    if text:
        out[key][field] = (out[key][field] + sep + text).strip() if out[key][field] else text


def parse_tables(pdf, ci, di, si):
    out, cur = {}, None
    for page in pdf.pages:
        for tbl in page.extract_tables():
            for row in tbl:
                cells = [clean(c) for c in row]
                if len(cells) <= max(ci, di):
                    continue
                key = norm(cells[ci])
                if cells[ci] and CLAUSE_RE.match(key):
                    cur = key
                    out.setdefault(cur, {"desc": "", "spec": ""})
                if cur is None:
                    continue
                add(out, cur, "desc", cells[di], " ")
                add(out, cur, "spec", "\n".join(c for c in cells[si:] if c), "\n")
    return out


def parse_text(pdf, c1, c2):
    out, cur = {}, None
    for page in pdf.pages:
        W = page.width
        lines = []
        for w in sorted(page.extract_words(), key=lambda w: (w["top"], w["x0"])):
            for ln in lines:
                if abs(ln["top"] - w["top"]) < 4:
                    ln["w"].append(w)
                    break
            else:
                lines.append({"top": w["top"], "w": [w]})
        for ln in sorted(lines, key=lambda l: l["top"]):
            ws = sorted(ln["w"], key=lambda w: w["x0"])
            left = "".join(w["text"] for w in ws if w["x0"] / W < c1)
            desc = " ".join(w["text"] for w in ws if c1 <= w["x0"] / W < c2)
            spec = " ".join(w["text"] for w in ws if w["x0"] / W >= c2)
            if left and CLAUSE_RE.match(norm(left)):
                cur = norm(left)
                out.setdefault(cur, {"desc": "", "spec": ""})
            if cur is None:
                continue
            add(out, cur, "desc", desc, " ")
            add(out, cur, "spec", spec, "\n")
    return out


def parse_pdf(file, mode, ci, di, si, c1, c2):
    with pdfplumber.open(file) as pdf:
        has_text = any((p.extract_text() or "").strip() for p in pdf.pages[:5])
        if not has_text:
            return None, "no_text"
        res, used = {}, mode
        if mode in ("Auto", "Table lines"):
            res, used = parse_tables(pdf, ci, di, si), "Table lines"
        if mode == "Text positions" or (mode == "Auto" and len(res) < 3):
            res, used = parse_text(pdf, c1, c2), "Text positions"
        return res, used


def guess_header(ws):
    for r in range(1, min(40, ws.max_row) + 1):
        t = [str(c.value or "").strip().lower() for c in ws[r]]
        if any(re.match(r"^(clause|cl\.?\s*no)", x) for x in t) and any(x.startswith("spec") for x in t):
            return r
    return 1


def set_cell(ws, r, c, v):
    try:
        cell = ws.cell(r, c)
        cell.value = v
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    except AttributeError:
        pass  # merged cell


st.set_page_config(page_title="PDF to Excel Filler", page_icon="📄", layout="wide")
st.title("PDF to Excel Template Filler")
st.caption("Matches clause numbers in the Excel template with the PDF and fills Description and Specification.")

c_a, c_b = st.columns(2)
pdf_file = c_a.file_uploader("1. Choose PDF", type="pdf")
xls_file = c_b.file_uploader("2. Choose Excel template", type="xlsx")

with st.expander("PDF reading settings", expanded=False):
    mode = st.radio("Reading mode", ["Auto", "Table lines", "Text positions"], horizontal=True)
    s1, s2, s3 = st.columns(3)
    ci = s1.number_input("Table: clause column no.", 1, 10, 1) - 1
    di = s2.number_input("Table: description column no.", 1, 10, 2) - 1
    si = s3.number_input("Table: specification starts at column no.", 1, 10, 3) - 1
    p1, p2 = st.columns(2)
    c1 = p1.number_input("Text mode: clause column ends at (% width)", 3, 40, 14) / 100
    c2 = p2.number_input("Text mode: specification starts at (% width)", 30, 90, 62) / 100
    loose = st.checkbox("Also match clauses ignoring the letter prefix (4.3.2 = B4.3.2)", value=True)

sc = dc = cc = hr = None
if xls_file:
    xls_bytes = xls_file.getvalue()
    wb0 = openpyxl.load_workbook(io.BytesIO(xls_bytes))
    sheet = st.selectbox("Sheet", wb0.sheetnames)
    ws0 = wb0[sheet]
    hr = st.number_input("Header row number", 1, max(ws0.max_row, 1), guess_header(ws0))
    heads = {f"{c.column_letter}: {c.value}": c.column for c in ws0[hr] if str(c.value or "").strip()}
    labels = list(heads)

    def pick(pattern, after=0):
        for i, l in enumerate(labels):
            if re.search(pattern, l.split(": ", 1)[1].lower()) and heads[l] > after:
                return i
        return 0

    g_clause = pick(r"^(clause|cl\.?\s*no)")
    g_spec = pick(r"^spec")
    g_desc = pick(r"^desc", after=heads[labels[g_spec]] if labels else 0)
    k1, k2, k3 = st.columns(3)
    cc = heads[k1.selectbox("Clause no column", labels, index=g_clause)]
    sc = heads[k2.selectbox("Specification column", labels, index=g_spec)]
    dl = k3.selectbox("Description column", ["(none)"] + labels, index=g_desc + 1 if g_desc else 0)
    dc = None if dl == "(none)" else heads[dl]

if st.button("Fill template", type="primary"):
    if not pdf_file or not xls_file:
        st.warning("Please choose both files.")
    else:
        with st.spinner("Reading PDF..."):
            clauses, used = parse_pdf(pdf_file, mode, ci, di, si, c1, c2)
        if clauses is None:
            st.error("No text found. This looks like a scanned PDF, which needs OCR.")
        else:
            loose_map = {}
            for k, v in clauses.items():
                loose_map.setdefault(no_prefix(k), v)
            rows = []
            for r in range(hr + 1, ws0.max_row + 1):
                raw = ws0.cell(r, cc).value
                key = norm(raw)
                if not key:
                    continue
                hit = clauses.get(key) or (loose_map.get(no_prefix(key)) if loose else None)
                spec, desc = (hit["spec"], hit["desc"]) if hit else ("", "")
                rows.append({"Row": r, "Clause no": raw, "Description (editable)": desc,
                             "Specification (editable)": spec,
                             "Status": "Filled" if (spec or desc) else "Not found in PDF"})
            st.session_state.update(rows=pd.DataFrame(rows), clauses=clauses, used=used,
                                    xls=xls_bytes, sheet=sheet, sc=sc, dc=dc)

if "rows" in st.session_state:
    df = st.session_state["rows"]
    n = int((df["Status"] == "Filled").sum())
    st.write(f"Mode used: **{st.session_state['used']}**. "
             f"{len(st.session_state['clauses'])} clauses read from the PDF. "
             f"{n} of {len(df)} template rows filled. Check the values before you download.")
    edited = st.data_editor(df, use_container_width=True, hide_index=True,
                            disabled=["Row", "Clause no", "Status"])
    wb = openpyxl.load_workbook(io.BytesIO(st.session_state["xls"]))
    ws = wb[st.session_state["sheet"]]
    for _, r in edited.iterrows():
        set_cell(ws, int(r["Row"]), st.session_state["sc"], r["Specification (editable)"])
        if st.session_state["dc"]:
            set_cell(ws, int(r["Row"]), st.session_state["dc"], r["Description (editable)"])
    buf = io.BytesIO()
    wb.save(buf)
    st.download_button("Download filled Excel", buf.getvalue(), "filled_template.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    all_df = pd.DataFrame([{"Clause": k, "Description": v["desc"], "Specification": v["spec"]}
                           for k, v in st.session_state["clauses"].items()])
    st.download_button("Download all PDF clauses (CSV)", all_df.to_csv(index=False),
                       "pdf_clauses.csv", "text/csv")