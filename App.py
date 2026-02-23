"""
Daily Progress Tracker — Clean & Beautiful
- Uses Streamlit's native sidebar (works properly)
- All buttons are real st.button() calls — fully functional
- Dark + Light theme toggle
- Data saved to tracker_data.xlsx
"""
import streamlit as st
import os
from datetime import date, datetime, timedelta
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment

# ── config ─────────────────────────────────────────────────────────────────
BASE      = os.path.dirname(os.path.abspath(__file__))
XLSX_PATH = os.path.join(BASE, "tracker_data.xlsx")
TASKS_SH  = "Tasks"
ROUT_SH   = "Routine"
MOOD_SH   = "Mood_Journal"
TPL_KEY   = "__tpl__"

st.set_page_config(page_title="Daily Tracker", page_icon="✦", layout="wide")

# ── session defaults ────────────────────────────────────────────────────────
if "theme" not in st.session_state: st.session_state.theme = "dark"
if "tab"   not in st.session_state: st.session_state.tab   = "todo"

DARK = st.session_state.theme == "dark"

# ── full CSS injection ──────────────────────────────────────────────────────
D = dict(
    bg        = "#0e0e12"   if DARK else "#f5f3ef",
    surface   = "#16161c"   if DARK else "#ffffff",
    surface2  = "#1e1e28"   if DARK else "#eeebe5",
    border    = "#2a2a3c"   if DARK else "#ddd8d0",
    accent    = "#7c6af7"   if DARK else "#5344d6",
    asoft     = "rgba(124,106,247,.14)" if DARK else "rgba(83,68,214,.09)",
    green     = "#34d399"   if DARK else "#059669",
    gsoft     = "rgba(52,211,153,.1)"  if DARK else "rgba(5,150,105,.09)",
    amber     = "#fbbf24"   if DARK else "#b45309",
    amsoft    = "rgba(251,191,36,.1)"  if DARK else "rgba(180,83,9,.08)",
    red       = "#f87171"   if DARK else "#dc2626",
    rsoft     = "rgba(248,113,113,.1)" if DARK else "rgba(220,38,38,.08)",
    text      = "#eaeaf4"   if DARK else "#18181b",
    text2     = "#9090a8"   if DARK else "#52525b",
    muted     = "#55556a"   if DARK else "#a1a1aa",
    shadow    = "0 2px 16px rgba(0,0,0,.4)" if DARK else "0 2px 16px rgba(0,0,0,.07)",
)

st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700&family=Instrument+Serif:ital@0;1&display=swap');

/* ── hide streamlit decoration ── */
#MainMenu, footer, header,
[data-testid="stToolbar"],
[data-testid="stDecoration"] {{
  display: none !important;
}}
.block-container {{
  padding: 2rem 2.5rem 3rem !important;
  max-width: 860px !important;
}}
[data-testid="stAppViewContainer"],
[data-testid="stMain"],
.main {{
  background: {D['bg']} !important;
}}
[data-testid="stSidebar"] {{
  background: {D['surface']} !important;
  border-right: 1px solid {D['border']} !important;
}}
[data-testid="stSidebar"] > div:first-child {{
  padding: 1.5rem 0 !important;
}}

/* ── global font ── */
html, body, .stApp, button, input, textarea, [class*="st-"] {{
  font-family: 'Plus Jakarta Sans', sans-serif !important;
}}

/* ── sidebar nav buttons ── */
[data-testid="stSidebar"] .stButton > button {{
  background: transparent !important;
  border: none !important;
  color: {D['text2']} !important;
  text-align: left !important;
  padding: 10px 20px !important;
  font-size: .88rem !important;
  font-weight: 500 !important;
  width: 100% !important;
  border-radius: 0 !important;
  border-left: 3px solid transparent !important;
  transition: all .14s !important;
  box-shadow: none !important;
}}
[data-testid="stSidebar"] .stButton > button:hover {{
  background: {D['surface2']} !important;
  color: {D['text']} !important;
}}

/* active nav highlight applied via key suffix */
[data-testid="stSidebar"] [data-testid="nav_active"] .stButton > button {{
  background: {D['surface2']} !important;
  color: {D['accent']} !important;
  border-left-color: {D['accent']} !important;
}}

/* ── main area inputs ── */
.stTextInput > div > div > input {{
  background: {D['surface2']} !important;
  border: 1.5px solid {D['border']} !important;
  border-radius: 10px !important;
  color: {D['text']} !important;
  font-family: 'Plus Jakarta Sans', sans-serif !important;
  font-size: .88rem !important;
  padding: 9px 13px !important;
  transition: border .18s !important;
}}
.stTextInput > div > div > input:focus {{
  border-color: {D['accent']} !important;
  box-shadow: 0 0 0 3px {D['asoft']} !important;
  outline: none !important;
}}
.stTextInput > div > div > input::placeholder {{ color: {D['muted']} !important; }}
.stTextInput label {{ display: none !important; }}

.stTextArea > div > div > textarea {{
  background: {D['surface2']} !important;
  border: 1.5px solid {D['border']} !important;
  border-radius: 10px !important;
  color: {D['text']} !important;
  font-family: 'Plus Jakarta Sans', sans-serif !important;
  font-size: .88rem !important;
  line-height: 1.6 !important;
}}
.stTextArea > div > div > textarea:focus {{
  border-color: {D['accent']} !important;
  box-shadow: 0 0 0 3px {D['asoft']} !important;
  outline: none !important;
}}
.stTextArea label {{ display: none !important; }}

/* ── main buttons (default = accent) ── */
.stButton > button {{
  background: {D['accent']} !important;
  color: white !important;
  border: none !important;
  border-radius: 9px !important;
  font-family: 'Plus Jakarta Sans', sans-serif !important;
  font-size: .83rem !important;
  font-weight: 600 !important;
  padding: 8px 16px !important;
  transition: opacity .14s, transform .1s !important;
  box-shadow: none !important;
  cursor: pointer !important;
}}
.stButton > button:hover {{
  opacity: .88 !important;
  transform: translateY(-1px) !important;
}}
.stButton > button:focus {{
  box-shadow: 0 0 0 3px {D['asoft']} !important;
  outline: none !important;
}}

/* ── checkbox ── */
.stCheckbox label {{ color: {D['text']} !important; font-size: .88rem !important; }}
.stCheckbox > label > span:first-child {{
  background: {D['surface2']} !important;
  border: 2px solid {D['border']} !important;
}}

/* ── expander ── */
.streamlit-expanderHeader {{
  background: {D['surface2']} !important;
  border: 1px solid {D['border']} !important;
  border-radius: 10px !important;
  color: {D['text']} !important;
  font-size: .85rem !important;
  font-weight: 500 !important;
}}
.streamlit-expanderContent {{
  background: {D['surface']} !important;
  border: 1px solid {D['border']} !important;
  border-top: none !important;
  border-radius: 0 0 10px 10px !important;
}}
[data-testid="stExpander"] {{ margin-bottom: 6px !important; }}

/* ── divider ── */
hr {{
  border-color: {D['border']} !important;
  margin: 0.6rem 0 !important;
}}

/* ── scrollbar ── */
::-webkit-scrollbar {{ width: 4px; }}
::-webkit-scrollbar-track {{ background: transparent; }}
::-webkit-scrollbar-thumb {{ background: {D['border']}; border-radius: 99px; }}

/* ── caption / small text ── */
.stCaption, [data-testid="stCaptionContainer"] {{
  color: {D['muted']} !important;
}}
</style>
""", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════
# XLSX  READ / WRITE
# ══════════════════════════════════════════════════════════════════════════
def now_s():   return datetime.now().strftime("%H:%M:%S")
def dkey(d):   return d.strftime("%Y-%m-%d")
def blank():   return {"tasks": [], "routine": [], "mood": "", "note": ""}

def _hdr(ws, h):
    ws.append(h)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color="111827")
        c.alignment = Alignment(horizontal="center")

def _ws(wb, name, h):
    if name not in wb.sheetnames:
        ws = wb.create_sheet(name); _hdr(ws, h)
    return wb[name]

def _init_xlsx():
    if os.path.exists(XLSX_PATH): return
    wb = Workbook()
    if "Sheet" in wb.sheetnames: del wb["Sheet"]
    for n, h, widths in [
        (TASKS_SH,  ["Date","Task","Done","Created","Done Time"], [14,44,6,12,12]),
        (ROUT_SH,   ["Date","Slot","Activity","Done","Start","End"], [14,12,36,6,12,12]),
        (MOOD_SH,   ["Date","Mood","Journal"], [14,18,60]),
    ]:
        ws = wb.create_sheet(n); _hdr(ws, h)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[ws.cell(1,i).column_letter].width = w
    wb.save(XLSX_PATH)

def load_xlsx():
    _init_xlsx()
    try: wb = load_workbook(XLSX_PATH)
    except: return {}
    data = {}
    if TASKS_SH in wb.sheetnames:
        for r in wb[TASKS_SH].iter_rows(min_row=2, values_only=True):
            if not r[0]: continue
            dk, tx, dn, cr, dt = (list(r)+[None]*5)[:5]
            dk = str(dk); data.setdefault(dk, blank())
            data[dk]["tasks"].append({"text": tx or "", "done": dn=="YES",
                                       "created": cr or "", "done_time": dt or ""})
    if ROUT_SH in wb.sheetnames:
        for r in wb[ROUT_SH].iter_rows(min_row=2, values_only=True):
            if not r[0]: continue
            dk, sl, ac, dn, a_s, a_e = (list(r)+[None]*6)[:6]
            dk = str(dk); data.setdefault(dk, blank())
            data[dk]["routine"].append({"slot": sl or "", "activity": ac or "",
                                         "done": dn=="YES", "start": a_s or "", "end": a_e or ""})
    if MOOD_SH in wb.sheetnames:
        for r in wb[MOOD_SH].iter_rows(min_row=2, values_only=True):
            if not r[0]: continue
            dk, mo, no = (list(r)+[None]*3)[:3]
            dk = str(dk); data.setdefault(dk, blank())
            data[dk]["mood"] = mo or ""; data[dk]["note"] = no or ""
    return data

def save_xlsx():
    d = st.session_state.data
    _init_xlsx()
    try: wb = load_workbook(XLSX_PATH)
    except:
        wb = Workbook()
        if "Sheet" in wb.sheetnames: del wb["Sheet"]
    wt = _ws(wb, TASKS_SH,  ["Date","Task","Done","Created","Done Time"])
    wr = _ws(wb, ROUT_SH,   ["Date","Slot","Activity","Done","Start","End"])
    wm = _ws(wb, MOOD_SH,   ["Date","Mood","Journal"])
    for ws in [wt, wr, wm]:
        for row in ws.iter_rows(min_row=2):
            for c in row: c.value = None
    tr = rr = mr = 2
    for dk in sorted(d):
        dv = d[dk]
        for t in dv.get("tasks", []):
            wt.cell(tr,1,dk); wt.cell(tr,2,t["text"])
            wt.cell(tr,3,"YES" if t["done"] else "NO")
            wt.cell(tr,4,t.get("created","")); wt.cell(tr,5,t.get("done_time","")); tr+=1
        for r in dv.get("routine", []):
            wr.cell(rr,1,dk); wr.cell(rr,2,r.get("slot",""))
            wr.cell(rr,3,r["activity"]); wr.cell(rr,4,"YES" if r["done"] else "NO")
            wr.cell(rr,5,r.get("start","")); wr.cell(rr,6,r.get("end","")); rr+=1
        if dv.get("mood") or dv.get("note"):
            wm.cell(mr,1,dk); wm.cell(mr,2,dv.get("mood",""))
            wm.cell(mr,3,dv.get("note","")); mr+=1
    wb.save(XLSX_PATH)

# ══════════════════════════════════════════════════════════════════════════
# SESSION STATE INIT
# ══════════════════════════════════════════════════════════════════════════
if "data" not in st.session_state:
    st.session_state.data = load_xlsx()

data  = st.session_state.data
today = date.today()
TK    = dkey(today)

def ensure(dk):
    if dk not in data: data[dk] = blank()
    return data[dk]

def save():
    save_xlsx()

def get_tpl():
    return data.get(TPL_KEY, blank()).get("routine", [])

def save_tpl(lst):
    if TPL_KEY not in data: data[TPL_KEY] = blank()
    data[TPL_KEY]["routine"] = lst
    save()

def apply_tpl():
    day = ensure(TK)
    existing = {r["activity"] for r in day["routine"]}
    for r in get_tpl():
        if r["activity"] not in existing:
            day["routine"].append({
                "slot": r["slot"], "activity": r["activity"],
                "done": False, "start": "", "end": ""
            })
    save()

apply_tpl()
day_today = ensure(TK)

# ══════════════════════════════════════════════════════════════════════════
# HELPER: styled section header
# ══════════════════════════════════════════════════════════════════════════
def sec(title, subtitle=""):
    sub_html = f'<div style="font-size:.72rem;color:{D["muted"]};margin-top:3px">{subtitle}</div>' if subtitle else ""
    st.markdown(f"""
    <div style="margin-bottom:14px">
      <div style="font-size:.68rem;font-weight:700;letter-spacing:1.6px;
                  text-transform:uppercase;color:{D['muted']}">{title}</div>
      {sub_html}
    </div>""", unsafe_allow_html=True)

def prog_bar(done, total):
    if not total: return
    pct = int(done / total * 100)
    color = D['green'] if pct == 100 else D['accent']
    st.markdown(f"""
    <div style="margin:12px 0 4px">
      <div style="display:flex;justify-content:space-between;
                  font-size:.72rem;color:{D['muted']};margin-bottom:5px">
        <span>{done} of {total} done</span><span>{pct}%</span>
      </div>
      <div style="height:4px;background:{D['border']};border-radius:99px;overflow:hidden">
        <div style="height:100%;width:{pct}%;border-radius:99px;
                    background:{color};transition:width .3s ease"></div>
      </div>
    </div>""", unsafe_allow_html=True)

def badge(text, color, bg):
    return f'<span style="font-size:.65rem;font-weight:600;padding:2px 7px;border-radius:20px;background:{bg};color:{color}">{text}</span>'

def card_wrap(content_fn, padding="20px 22px"):
    st.markdown(f'<div style="background:{D["surface"]};border:1px solid {D["border"]};'
                f'border-radius:14px;padding:{padding};margin-bottom:14px">', unsafe_allow_html=True)
    content_fn()
    st.markdown('</div>', unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════
# SIDEBAR
# ══════════════════════════════════════════════════════════════════════════
MOODS = [("😄","Excellent"),("😊","Good"),("😐","Okay"),
         ("😔","Tough"),("😴","Tired"),("🔥","Productive"),("😰","Stressed")]

with st.sidebar:
    # Brand
    st.markdown(f"""
    <div style="padding:4px 20px 20px">
      <div style="font-family:'Instrument Serif',serif;font-size:1.5rem;
                  color:{D['text']};letter-spacing:-.2px">✦ Daily</div>
      <div style="font-size:.72rem;color:{D['muted']};margin-top:3px">
        {today.strftime("%A, %b %d %Y")}
      </div>
    </div>
    <div style="height:1px;background:{D['border']};margin-bottom:8px"></div>
    """, unsafe_allow_html=True)

    # Nav tabs — use colored background on active
    TABS = [("todo","☑  To-Do"), ("routine","◉  Routine"),
            ("mood","◈  Mood & Journal"), ("history","◎  History")]

    for tid, tlabel in TABS:
        is_active = st.session_state.tab == tid
        bg  = D['surface2'] if is_active else "transparent"
        clr = D['accent']   if is_active else D['text2']
        bdr = D['accent']   if is_active else "transparent"
        st.markdown(f"""
        <div style="background:{bg};border-left:3px solid {bdr};margin:1px 0">
        """, unsafe_allow_html=True)
        if st.button(tlabel, key=f"nav_{tid}", use_container_width=True):
            st.session_state.tab = tid
            st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)

    st.markdown(f'<div style="height:1px;background:{D["border"]};margin:12px 0"></div>', unsafe_allow_html=True)

    # Stats
    all_days  = [k for k in data if k != TPL_KEY]
    all_t     = [t for k in all_days for t in data[k].get("tasks",[])]
    done_t    = sum(1 for t in all_t if t["done"])
    all_r     = [r for k in all_days for r in data[k].get("routine",[])]
    done_r    = sum(1 for r in all_r if r["done"])

    for label, val in [("Days logged", len(all_days)),
                        ("Tasks done",  f"{done_t}/{len(all_t)}"),
                        ("Routine done",f"{done_r}/{len(all_r)}")]:
        st.markdown(f"""
        <div style="display:flex;justify-content:space-between;
                    padding:4px 20px;margin-bottom:2px">
          <span style="font-size:.72rem;color:{D['muted']}">{label}</span>
          <span style="font-size:.78rem;font-weight:600;color:{D['text']}">{val}</span>
        </div>""", unsafe_allow_html=True)

    st.markdown(f'<div style="height:1px;background:{D["border"]};margin:12px 0"></div>', unsafe_allow_html=True)

    # Theme toggle
    moon = "☀️ Light mode" if DARK else "🌙 Dark mode"
    if st.button(moon, key="theme_btn", use_container_width=True):
        st.session_state.theme = "light" if DARK else "dark"
        st.rerun()

# ══════════════════════════════════════════════════════════════════════════
# MAIN CONTENT
# ══════════════════════════════════════════════════════════════════════════
tab = st.session_state.tab

# Page title
titles = {"todo":"Today's Tasks","routine":"Daily Routine",
          "mood":"Mood & Journal","history":"History"}
st.markdown(f"""
<div style="margin-bottom:28px">
  <div style="font-family:'Instrument Serif',serif;font-size:2rem;
              font-weight:400;color:{D['text']};letter-spacing:-.3px;
              line-height:1.2">
    {titles[tab]}
  </div>
  <div style="font-size:.78rem;color:{D['muted']};margin-top:5px">
    {today.strftime("%A, %B %d %Y")}
  </div>
</div>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────
# TAB: TO-DO
# ─────────────────────────────────────────────────────────────────────────
if tab == "todo":
    col_l, col_r = st.columns([3, 2], gap="large")

    with col_l:
        # ── Add task ──
        st.markdown(f'<div style="font-size:.68rem;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;color:{D["muted"]};margin-bottom:10px">Add Task</div>', unsafe_allow_html=True)
        c1, c2 = st.columns([5, 1])
        new_task = c1.text_input("t", placeholder="What needs to be done?",
                                  label_visibility="collapsed", key="new_task")
        if c2.button("＋", key="btn_add_task"):
            if new_task.strip():
                day_today["tasks"].append({
                    "text": new_task.strip(), "done": False,
                    "created": now_s(), "done_time": ""
                })
                save()
                st.rerun()

        st.markdown(f'<div style="height:1px;background:{D["border"]};margin:14px 0 16px"></div>', unsafe_allow_html=True)

        # ── Task list ──
        tasks = day_today.get("tasks", [])
        if not tasks:
            st.markdown(f'<div style="text-align:center;padding:28px;color:{D["muted"]};font-size:.85rem">No tasks yet — add one above ↑</div>', unsafe_allow_html=True)
        else:
            for i, t in enumerate(tasks):
                strike = "line-through" if t["done"] else "none"
                clr    = D["muted"] if t["done"] else D["text"]
                c_chk, c_txt, c_del = st.columns([0.35, 5.5, 0.6])

                with c_chk:
                    checked = st.checkbox("", value=t["done"],
                                           key=f"chk_{TK}_{i}",
                                           label_visibility="collapsed")
                    if checked != t["done"]:
                        day_today["tasks"][i]["done"]      = checked
                        day_today["tasks"][i]["done_time"] = now_s() if checked else ""
                        save(); st.rerun()

                with c_txt:
                    time_info = ""
                    if t.get("created"):
                        time_info += f' <span style="font-size:.65rem;color:{D["muted"]};background:{D["surface2"]};padding:1px 6px;border-radius:20px;border:1px solid {D["border"]}">🕐 {t["created"]}</span>'
                    if t.get("done_time"):
                        time_info += f' <span style="font-size:.65rem;color:{D["green"]};background:{D["gsoft"]};padding:1px 6px;border-radius:20px;border:1px solid rgba(52,211,153,.2)">✓ {t["done_time"]}</span>'
                    st.markdown(
                        f'<div style="padding:6px 0;font-size:.9rem;'
                        f'text-decoration:{strike};color:{clr};line-height:1.4">'
                        f'{t["text"]}{time_info}</div>',
                        unsafe_allow_html=True)

                with c_del:
                    # Small ghost delete button
                    if st.button("✕", key=f"del_{TK}_{i}"):
                        day_today["tasks"].pop(i); save(); st.rerun()

                st.markdown(f'<div style="height:1px;background:{D["border"]};margin:2px 0 2px"></div>', unsafe_allow_html=True)

            done_c = sum(1 for t in tasks if t["done"])
            prog_bar(done_c, len(tasks))

    with col_r:
        sec("⏳ Carry-overs from past days")
        pending = [
            (datetime.strptime(dk,"%Y-%m-%d").strftime("%b %d"), t["text"])
            for dk, dv in sorted(data.items())
            if dk < TK and dk != TPL_KEY
            for t in dv.get("tasks", []) if not t["done"]
        ]
        if not pending:
            st.markdown(f'<div style="text-align:center;padding:22px;color:{D["muted"]};font-size:.82rem">🎉 All clear!</div>', unsafe_allow_html=True)
        else:
            for d_lbl, txt in pending:
                st.markdown(f"""
                <div style="display:flex;gap:10px;align-items:flex-start;
                            padding:9px 12px;margin-bottom:5px;
                            background:{D['amsoft']};
                            border:1px solid rgba(251,191,36,.2);border-radius:9px">
                  <span style="font-size:.68rem;font-weight:700;color:{D['amber']};
                               flex-shrink:0;margin-top:1px">{d_lbl}</span>
                  <span style="font-size:.83rem;color:{D['text']}">{txt}</span>
                </div>""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────
# TAB: ROUTINE
# ─────────────────────────────────────────────────────────────────────────
elif tab == "routine":
    col_l, col_r = st.columns([3, 2], gap="large")

    with col_l:
        sec("Today's Routine", f"{today.strftime('%A, %b %d')}")
        routine = day_today.get("routine", [])

        if not routine:
            st.markdown(f'<div style="text-align:center;padding:28px;color:{D["muted"]};font-size:.85rem">'
                        f'No routine yet — build your template →</div>', unsafe_allow_html=True)
        else:
            for i, r in enumerate(routine):
                is_done = r["done"]
                row_bg  = D["gsoft"]  if is_done else D["surface2"]
                row_bdr = "rgba(52,211,153,.2)" if is_done else D["border"]
                name_clr= D["muted"]  if is_done else D["text"]
                strike  = "line-through" if is_done else "none"

                c_chk, c_body, c_btn = st.columns([0.35, 4.5, 1.5])

                with c_chk:
                    chk = st.checkbox("", value=r["done"],
                                       key=f"rchk_{TK}_{i}",
                                       label_visibility="collapsed")
                    if chk != r["done"]:
                        day_today["routine"][i]["done"] = chk
                        if chk:
                            if not day_today["routine"][i]["start"]:
                                day_today["routine"][i]["start"] = now_s()
                            day_today["routine"][i]["end"] = now_s()
                        else:
                            day_today["routine"][i]["end"] = ""
                        save(); st.rerun()

                with c_body:
                    slot_str = f'<span style="font-size:.68rem;color:{D["muted"]};margin-left:6px">🕐 {r["slot"]}</span>' if r.get("slot") else ""
                    time_str = ""
                    if r.get("start") and not is_done:
                        time_str = f'<span style="font-size:.65rem;color:{D["green"]};background:{D["gsoft"]};padding:1px 6px;border-radius:20px">▶ {r["start"]}</span>'
                    elif is_done and r.get("end"):
                        time_str = f'<span style="font-size:.65rem;color:{D["green"]};background:{D["gsoft"]};padding:1px 6px;border-radius:20px">✓ {r["end"]}</span>'

                    st.markdown(
                        f'<div style="padding:8px 4px;border-left:3px solid {row_bdr};padding-left:10px">'
                        f'<div style="font-size:.88rem;font-weight:500;'
                        f'text-decoration:{strike};color:{name_clr}">'
                        f'{r["activity"]}{slot_str}</div>'
                        f'<div style="margin-top:3px">{time_str}</div>'
                        f'</div>',
                        unsafe_allow_html=True)

                with c_btn:
                    if not is_done and not r.get("start"):
                        if st.button("▶ Start", key=f"rstart_{TK}_{i}"):
                            day_today["routine"][i]["start"] = now_s()
                            save(); st.rerun()

                st.markdown(f'<div style="height:1px;background:{D["border"]};margin:4px 0"></div>', unsafe_allow_html=True)

            done_r = sum(1 for r in routine if r["done"])
            prog_bar(done_r, len(routine))

    with col_r:
        sec("Routine Template", "Set once — repeats every day automatically")

        # Add row
        c1, c2, c3 = st.columns([1.3, 3, 0.9])
        tpl_slot = c1.text_input("sl", placeholder="06:00", label_visibility="collapsed", key="tpl_slot_in")
        tpl_act  = c2.text_input("ac", placeholder="Activity…", label_visibility="collapsed", key="tpl_act_in")
        if c3.button("＋", key="tpl_add_btn"):
            if tpl_act.strip():
                tpl = get_tpl()
                tpl.append({"slot": tpl_slot.strip(), "activity": tpl_act.strip(),
                             "done": False, "start": "", "end": ""})
                save_tpl(tpl)
                apply_tpl()
                st.rerun()

        tpl = get_tpl()
        if not tpl:
            st.markdown(f'<div style="font-size:.78rem;color:{D["muted"]};padding:12px 0">'
                        f'No blocks yet — add your daily schedule above.</div>', unsafe_allow_html=True)
        else:
            st.markdown(f'<div style="height:1px;background:{D["border"]};margin:10px 0 8px"></div>', unsafe_allow_html=True)
            for i, r in enumerate(tpl):
                slot_str = f'  ·  {r["slot"]}' if r.get("slot") else ""
                c1, c2 = st.columns([6, 0.8])
                c1.markdown(
                    f'<div style="font-size:.85rem;color:{D["text"]};padding:5px 0">'
                    f'{r["activity"]}'
                    f'<span style="font-size:.7rem;color:{D["muted"]}">{slot_str}</span>'
                    f'</div>', unsafe_allow_html=True)
                if c2.button("✕", key=f"tpl_del_{i}"):
                    tpl = get_tpl(); tpl.pop(i)
                    save_tpl(tpl); st.rerun()

# ─────────────────────────────────────────────────────────────────────────
# TAB: MOOD & JOURNAL
# ─────────────────────────────────────────────────────────────────────────
elif tab == "mood":
    col_l, col_r = st.columns([1, 1.6], gap="large")

    with col_l:
        sec("How are you feeling?")
        cur_mood = day_today.get("mood", "")
        # 4-column grid for moods
        rows = [MOODS[:4], MOODS[4:]]
        for row in rows:
            cols = st.columns(len(row))
            for ci, (em, lb) in enumerate(row):
                full    = f"{em} {lb}"
                is_sel  = cur_mood == full
                bg_c    = D['asoft']  if is_sel else D['surface2']
                bdr_c   = D['accent'] if is_sel else D['border']
                lb_c    = D['accent'] if is_sel else D['muted']
                cols[ci].markdown(f"""
                <div style="padding:12px 6px;border-radius:12px;text-align:center;
                            background:{bg_c};border:2px solid {bdr_c};
                            margin-bottom:6px;cursor:pointer">
                  <div style="font-size:1.45rem;margin-bottom:3px">{em}</div>
                  <div style="font-size:.65rem;font-weight:600;color:{lb_c}">{lb}</div>
                </div>""", unsafe_allow_html=True)
                if cols[ci].button(em, key=f"mood_{TK}_{em}",
                                    use_container_width=True):
                    day_today["mood"] = full; save(); st.rerun()

        if cur_mood:
            st.markdown(f'<div style="margin-top:8px;font-size:.82rem;color:{D["text2"]}">Selected: <b style="color:{D["text"]}">{cur_mood}</b></div>',
                        unsafe_allow_html=True)

    with col_r:
        sec("Journal")
        note_val = st.text_area(
            "j", value=day_today.get("note", ""),
            height=200, label_visibility="collapsed",
            key=f"journal_{TK}",
            placeholder="Reflections, wins, blockers, gratitude…")
        if st.button("💾  Save Journal", key="save_note", use_container_width=True):
            day_today["note"] = note_val; save()
            st.markdown(f'<div style="font-size:.78rem;color:{D["green"]};margin-top:5px">✓ Saved</div>',
                        unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────
# TAB: HISTORY
# ─────────────────────────────────────────────────────────────────────────
elif tab == "history":
    hist_keys = sorted([k for k in data if k != TPL_KEY], reverse=True)[:30]
    if not hist_keys:
        st.markdown(f'<div style="text-align:center;padding:40px;color:{D["muted"]}">No history yet.</div>',
                    unsafe_allow_html=True)
    else:
        for dk in hist_keys:
            dv    = data[dk]
            tasks = dv.get("tasks", [])
            rout  = dv.get("routine", [])
            dt_   = sum(1 for t in tasks if t["done"])
            dr_   = sum(1 for r in rout  if r["done"])
            mood  = dv.get("mood", "")
            lbl   = datetime.strptime(dk, "%Y-%m-%d").strftime("%a, %b %d %Y")
            tpct  = f"{int(dt_/len(tasks)*100)}%" if tasks else "—"

            with st.expander(f"  {lbl}   {mood}   ·   {dt_}/{len(tasks)} tasks   ·   {dr_}/{len(rout)} routine"):
                c1, c2 = st.columns(2)
                with c1:
                    st.markdown(f'<div style="font-size:.72rem;font-weight:700;letter-spacing:1px;text-transform:uppercase;color:{D["muted"]};margin-bottom:8px">Tasks</div>', unsafe_allow_html=True)
                    if tasks:
                        for t in tasks:
                            clr = D['green'] if t["done"] else D['text2']
                            ico = "✓" if t["done"] else "○"
                            st.markdown(f'<div style="font-size:.82rem;color:{clr};padding:2px 0">{ico}  {t["text"]}</div>',
                                        unsafe_allow_html=True)
                    else:
                        st.caption("No tasks")
                with c2:
                    st.markdown(f'<div style="font-size:.72rem;font-weight:700;letter-spacing:1px;text-transform:uppercase;color:{D["muted"]};margin-bottom:8px">Routine</div>', unsafe_allow_html=True)
                    if rout:
                        for r in rout:
                            clr = D['green'] if r["done"] else D['text2']
                            ico = "✓" if r["done"] else "○"
                            sl  = f' <span style="color:{D["muted"]};font-size:.7rem">{r.get("slot","")}</span>' if r.get("slot") else ""
                            st.markdown(f'<div style="font-size:.82rem;color:{clr};padding:2px 0">{ico}{sl}  {r["activity"]}</div>',
                                        unsafe_allow_html=True)
                    else:
                        st.caption("No routine")
                if dv.get("note"):
                    st.markdown(f'<div style="margin-top:10px;padding-top:10px;border-top:1px solid {D["border"]};'
                                 f'font-size:.8rem;color:{D["text2"]};font-style:italic">"{dv["note"]}"</div>',
                                 unsafe_allow_html=True)