import glob
import html
import os
import re

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="CSE-1 Option Form", page_icon="🎓", layout="wide")

# ----------------------------------------------------------------------------
# Settings
# ----------------------------------------------------------------------------
BATCH_LABEL = "CSE-1 · Y23 BATCH"
REG_SHEET = "Y23_CSE-1_EVENSEM_REGISTRATION"   # main registration sheet
ICP_SHEET = "ICP-PS"                            # ICP / PS students sheet
OE_SHEET = "OE3-SECTIONS"                       # open elective sections sheet

CATEGORY_LABELS = {
    "OPEN ELECTIVE-3": "Open Elective-3",
    "SCIENCE ELECTIVE(PHY)": "Science Elective (Physics)",
    "SCIENCE ELECTIVE(CHEMISTRY)": "Science Elective (Chemistry)",
    "DEPT. SCIENCE ELECTIVE": "Dept. Science Elective",
    "HSS-MANAGEMENT ELECTIVE": "HSS Management Elective",
    "HSS-FL": "HSS Foreign Language",
    "AUDIT COURSE(IC)": "Audit Course (IC)",
    "AUDIT COURSE(E&E)": "Audit Course (E&E)",
    "HSS-UHV": "HSS UHV",
    "HSS-CORE": "HSS Core",
}

SECTION_RE = re.compile(r"^S\d+$")
CODE_RE = re.compile(r"^\d{2}[A-Z]{2}\d{4}[A-Z]?(/\d{2}[A-Z]{2}\d{4}[A-Z]?)*$")


# ----------------------------------------------------------------------------
# Styling
# ----------------------------------------------------------------------------
CSS = """
<style>
#MainMenu, footer, header[data-testid="stHeader"] {visibility: hidden; height: 0;}
.stApp {background: #fbefd9;}
.block-container {max-width: 1100px; padding-top: 0 !important;}
.topbar {background:#243348; color:#fff; padding:14px 28px; margin:0 -9999px 24px -9999px;
         padding-left:9999px; padding-right:9999px; display:flex; align-items:center; gap:14px;}
.topbar img {height:46px; border-radius:6px; background:#fff; padding:2px;}
.topbar .t1 {font-weight:700; font-size:20px; line-height:1.2;}
.topbar .t2 {font-size:14px; opacity:.8;}
.eyebrow {color:#a85d00; font-weight:700; letter-spacing:.05em; font-size:14px; text-transform:uppercase;}
.hero {font-family: Georgia, 'Times New Roman', serif; font-size:56px; font-weight:700;
       color:#1c1a17; line-height:1.05; margin:6px 0 10px 0;}
.sub {color:#555; font-size:18px; margin-bottom:20px;}
.name {font-size:34px; font-weight:800; color:#1c1a17; margin:2px 0 10px 0;}
.card {background:#fff; border:1px solid #ecd9b5; border-radius:18px; padding:20px 26px; margin:16px 0;}
.info {display:flex; flex-wrap:wrap; gap:28px 48px;}
.info .lbl {color:#6b6b6b; font-size:14px;}
.info .val {font-size:19px; font-weight:600; color:#1c1a17;}
table.courses {width:100%; border-collapse:collapse; background:#fff;}
table.courses th {background:#f1f5f9; color:#334155; text-align:left; padding:14px 18px; font-size:14px;}
table.courses td {padding:14px 18px; border-top:1px solid #f0e6d2; vertical-align:top; font-size:17px; color:#1c1a17;}
table.courses td.c, table.courses th.c {text-align:center; font-weight:600;}
.cname {font-weight:600; text-transform:uppercase;}
.cmeta {color:#6b6b6b; font-size:14px; margin-top:4px;}
.wrap {border:1px solid #ecd9b5; border-radius:18px; overflow:hidden; background:#fff;}
.total {text-align:right; font-weight:700; font-size:18px; padding:14px 18px; background:#f1f5f9;}
.note {color:#6b6b6b; font-size:13px;}
div[data-testid="stTextInput"] input {border-radius:12px; padding:14px; font-size:18px;}
div.stButton > button {background:#d97706; color:#fff; border:0; border-radius:12px;
                       padding:12px 24px; font-weight:700; font-size:17px;}
div.stButton > button:hover {background:#b45309; color:#fff;}
@media print {
  .no-print, div.stButton, div[data-testid="stTextInput"], iframe {display:none !important;}
  .stApp {background:#fff;}
}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# ----------------------------------------------------------------------------
# Data loading
# ----------------------------------------------------------------------------
def find_excel():
    files = [f for f in glob.glob("*.xlsx") if not os.path.basename(f).startswith("~$")]
    return sorted(files)[0] if files else None


def clean(v):
    """Excel cell -> stripped string or None."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    s = re.sub(r"\s+", " ", str(v)).strip()
    return s or None


def category_of(name, code):
    n = (name or "").upper()
    c = (code or "").upper()
    if "ANY OE" in n:
        return "Open Elective-3"
    if "PH" in c[2:4] and c:
        return "Science Elective (Physics)"
    if c.startswith("23CY"):
        return "Science Elective (Chemistry)"
    if c.startswith("23MB"):
        return "HSS Management Elective"
    if c.startswith("23FL"):
        return "HSS Foreign Language"
    if c.startswith("23UC0008"):
        return "Audit Course (IC)"
    if c.startswith("23UC0009"):
        return "Audit Course (E&E)"
    if c.startswith("23UC0026"):
        return "HSS UHV"
    if c.startswith("23UC4040"):
        return "HSS Core"
    if c.startswith("23CS"):
        return "Dept. Science Elective"
    return "Course"


def parse_courses(cells, category=None):
    """Walk the wide row: name -> (section) -> (code) -> (credits). 'DONE' = not registered."""
    courses, cur = [], None
    for raw in cells:
        v = clean(raw)
        if v is None or v.upper() == "DONE":
            continue
        if SECTION_RE.match(v):
            if cur is not None and cur["section"] is None:
                cur["section"] = v
            continue
        if CODE_RE.match(v):
            if cur is not None:
                cur["code"] = v
            continue
        try:
            num = float(v)
            if cur is not None and cur["credits"] is None:
                cur["credits"] = num
            continue
        except ValueError:
            pass
        cur = {"name": v, "section": None, "code": None, "credits": None}
        courses.append(cur)
    for c in courses:
        c["category"] = category or category_of(c["name"], c["code"])
    return courses


def read_sheet(path, sheet):
    raw = pd.read_excel(path, sheet_name=sheet, header=None, dtype=object)
    hdr = raw.index[raw.apply(lambda r: r.astype(str).str.strip().eq("Student ID").any(), axis=1)][0]
    return raw.iloc[hdr + 1:].reset_index(drop=True), list(raw.iloc[hdr])


def parse_students(path, sheet):
    body, header = read_sheet(path, sheet)
    h = [clean(x) for x in header]

    def get(r, name, default="–"):
        """Value of a column by header name; default if the column is missing."""
        if name in h:
            return clean(r.iloc[h.index(name)]) or default
        return default

    code_i = h.index("COURSE CODE")           # capstone block starts here
    end = len(h)
    if h[-1] is None or h[-1].upper().startswith("TOTAL"):
        end -= 1                                # last column is a total, not a course
    # Split the course columns into blocks, one per course category header
    sub = ("SECTIONS", "COURSE CODE")
    blocks = []
    for i in range(code_i + 5, end):
        title = h[i]
        if title and title not in sub and not title.lower().startswith("credits"):
            blocks.append([CATEGORY_LABELS.get(title.upper(), title.title()), []])
        if blocks:
            blocks[-1][1].append(i)
    out = {}
    for _, r in body.iterrows():
        sid = clean(r.iloc[h.index("Student ID")])
        if not sid:
            continue
        sid = sid.split(".")[0]
        cap = {
            "name": clean(r.iloc[code_i + 1]),
            "code": clean(r.iloc[code_i]),
            "skill": clean(r.iloc[code_i + 2]),
            "practical": clean(r.iloc[code_i + 3]),
            "credits": clean(r.iloc[code_i + 4]),
        }
        cap["credits"] = float(cap["credits"]) if cap["credits"] else None
        courses = []
        for label, cols in blocks:
            courses += parse_courses([r.iloc[i] for i in cols], label)
        cluster = get(r, "CLUSTER")
        stype = get(r, "TR/TNR")
        if stype.upper() in ("#N/A", "NAN", "–"):
            stype = get(r, "ICP/PS")
        out[sid] = {
            "id": sid,
            "name": get(r, "Student Name", ""),
            "spec": get(r, "Specialization"),
            "group": get(r, "GROUP"),
            "type": "–" if stype.upper() in ("#N/A", "NAN") else stype,
            "cluster": cluster.split(".")[0],
            "counsellor": get(r, "Counsellor Name"),
            "capstone": cap,
            "courses": courses,
        }
    return out


def parse_oe(path):
    """OE3 options: {column label: [(code, name, 'S79 to S80'), ...]}"""
    raw = pd.read_excel(path, sheet_name=OE_SHEET, header=None, dtype=object)
    labels = {"CRT": 4, "Group-A": 6, "Group-B": 8, "Group-C": 10, "Group-D": 12, "Group-E": 14}
    data = raw.iloc[4:]
    res = {k: [] for k in labels}
    for _, r in data.iterrows():
        code, name = clean(r.iloc[1]), clean(r.iloc[2])
        if not code:
            continue
        for k, ci in labels.items():
            a, b = clean(r.iloc[ci]), clean(r.iloc[ci + 1])
            if a:
                res[k].append((code, name, f"{a} to {b}" if b else a))
    return res


@st.cache_data(show_spinner=False)
def load_data(path, mtime):
    students = parse_students(path, REG_SHEET)
    if ICP_SHEET in pd.ExcelFile(path).sheet_names:   # older files had a separate ICP sheet
        students.update(parse_students(path, ICP_SHEET))
    try:
        oe = parse_oe(path)
    except Exception:
        oe = {}
    return students, oe


# ----------------------------------------------------------------------------
# UI helpers
# ----------------------------------------------------------------------------
def e(x):
    return html.escape(str(x))


def fmt_credits(c):
    if c is None:
        return "–"
    return f"{c:g}"


def topbar():
    logo = ""
    for f in ("logo.png", "logo.jpg", "logo.jpeg"):
        if os.path.exists(f):
            import base64
            ext = "png" if f.endswith("png") else "jpeg"
            b64 = base64.b64encode(open(f, "rb").read()).decode()
            logo = f'<img src="data:image/{ext};base64,{b64}">'
            break
    st.markdown(
        f'<div class="topbar">{logo}<div><div class="t1">Koneru Lakshmaiah Education Foundation</div>'
        f'<div class="t2">Deemed to be University</div></div></div>',
        unsafe_allow_html=True,
    )


def render_result(s, oe):
    cap = s["capstone"]
    rows = [
        (cap["name"] or "CAPSTONE PROJECT", f'{cap["code"] or ""} · CAPSTONE', "–", cap["skill"], cap["practical"], cap["credits"])
    ]
    for c in s["courses"]:
        meta = " · ".join(x for x in (c["code"], c["category"]) if x)
        rows.append((c["name"], meta, c["section"], None, None, c["credits"]))

    body = ""
    for name, meta, sec, skill, prac, cr in rows:
        body += (
            f'<tr><td><div class="cname">{e(name.replace("/", " / "))}</div><div class="cmeta">{e(meta)}</div></td>'
            f'<td class="c">{e(sec or "–")}</td><td class="c">{e(skill or "–")}</td>'
            f'<td class="c">{e(prac or "–")}</td><td class="c">{e(fmt_credits(cr))}</td></tr>'
        )
    total = sum((r[5] or 0) for r in rows)

    st.markdown(f'<div class="eyebrow">CSE-1 · Option Form</div><div class="name">{e(s["name"].upper())}</div>',
                unsafe_allow_html=True)
    st.markdown(
        '<div class="card info">'
        f'<div><div class="lbl">Student ID</div><div class="val">{e(s["id"])}</div></div>'
        f'<div><div class="lbl">Specialization</div><div class="val">{e(s["spec"].upper())}</div></div>'
        f'<div><div class="lbl">Student type</div><div class="val">{e(s["type"])}</div></div>'
        f'<div><div class="lbl">Cluster</div><div class="val">{e(s["cluster"])}</div></div>'
        f'<div><div class="lbl">Group</div><div class="val">{e(s["group"])}</div></div>'
        f'<div><div class="lbl">Counsellor</div><div class="val">{e(s["counsellor"])}</div></div>'
        "</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        '<div class="wrap"><table class="courses"><thead><tr><th>Course</th><th class="c">Section</th>'
        '<th class="c">Skill-Sec</th><th class="c">Practical-Sec</th><th class="c">Credits</th></tr></thead>'
        f"<tbody>{body}</tbody></table>"
        f'<div class="total">Total credits: {total:g}</div></div>',
        unsafe_allow_html=True,
    )

    # Open elective options for this student's group
    if any("ANY OE" in c["name"].upper() for c in s["courses"]):
        key = "CRT" if s["group"] == "CRT" else f'Group-{s["group"]}'
        opts = oe.get(key, [])
        if opts:
            with st.expander("Open Elective-3 options available for you (choose any one)"):
                tbl = "".join(
                    f"<tr><td>{e(n)}<div class='cmeta'>{e(c)}</div></td><td class='c'>{e(sec)}</td></tr>"
                    for c, n, sec in opts
                )
                st.markdown(
                    '<table class="courses"><thead><tr><th>Course</th><th class="c">Sections</th></tr></thead>'
                    f"<tbody>{tbl}</tbody></table>",
                    unsafe_allow_html=True,
                )

    print_btn = (
        '<button onclick="window.parent.print()" style="background:#fff;border:1px solid #ecd9b5;'
        'border-radius:12px;padding:10px 22px;font-size:16px;font-weight:600;cursor:pointer;">Print</button>'
    )
    if hasattr(st, "iframe"):          # newer Streamlit
        st.iframe(print_btn, height=60)
    else:                              # older Streamlit
        components.html(print_btn, height=60)


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
topbar()

path = find_excel()
if not path:
    st.error("No Excel (.xlsx) file found next to app.py. Upload it to the repo and redeploy.")
    st.stop()

students, oe = load_data(path, os.path.getmtime(path))

if "sid" not in st.session_state:
    st.session_state.sid = None

if st.session_state.sid is None:
    left, right = st.columns([3, 2], gap="large")
    with left:
        st.markdown(f'<div class="eyebrow" style="margin-top:60px">{BATCH_LABEL}</div>'
                    '<div class="hero">Student Registered Courses</div>'
                    '<div class="sub">View your registered courses and sections for the semester.</div>',
                    unsafe_allow_html=True)
    with right:
        st.markdown('<div class="eyebrow" style="margin-top:70px;color:#2563eb">Student access</div>'
                    '<div style="font-family:Georgia,serif;font-size:36px;color:#243348;margin-bottom:14px">'
                    "View your options</div>", unsafe_allow_html=True)
        with st.form("login", border=False):
            sid = st.text_input("Student ID", placeholder="Enter your 10-digit ID", max_chars=10)
            go = st.form_submit_button("View options", use_container_width=True)
        if go:
            sid = sid.strip()
            if sid in students:
                st.session_state.sid = sid
                st.rerun()
            else:
                st.error("Student ID not found. Please check and try again.")
else:
    c1, c2 = st.columns([6, 1])
    with c2:
        if st.button("Change ID"):
            st.session_state.sid = None
            st.rerun()
    render_result(students[st.session_state.sid], oe)