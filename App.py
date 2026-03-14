"""
Daily Progress Tracker — Final
The correct Streamlit architecture:
- Beautiful CSS injected via st.markdown to style native Streamlit widgets
- ALL interactions via native st.button / st.checkbox / st.text_input
- NO iframes, NO window.parent, NO broken bridges
- Native sidebar with collapse button hidden via CSS
- Data persists to tracker_data.xlsx
"""
import streamlit as st, os
from datetime import date, datetime
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment

BASE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(BASE, "tracker_data.xlsx")
TPL  = "__tpl__"

st.set_page_config(page_title="Daily Tracker", page_icon="✦", layout="wide",
                   initial_sidebar_state="expanded")

# ── session ───────────────────────────────────────────────────────────────────
if "tab"      not in st.session_state: st.session_state.tab      = "todo"
if "theme"    not in st.session_state: st.session_state.theme    = "dark"
if "task_inp" not in st.session_state: st.session_state.task_inp = ""
DARK = st.session_state.theme == "dark"

# ── palette ───────────────────────────────────────────────────────────────────
P = {
  "bg":      "#0a0a0f" if DARK else "#f5f3ef",
  "sb":      "#0e0e16" if DARK else "#ffffff",
  "card":    "#13131e" if DARK else "#ffffff",
  "card2":   "#1a1a28" if DARK else "#f0ece6",
  "line":    "#22223a" if DARK else "#e2ddd6",
  "acc":     "#a78bfa" if DARK else "#6d4fc2",
  "acc2":    "#7c5cbf" if DARK else "#8b6fd4",
  "acsoft":  "rgba(167,139,250,.15)" if DARK else "rgba(109,79,194,.1)",
  "grn":     "#34d399" if DARK else "#059669",
  "grnbg":   "rgba(52,211,153,.1)"   if DARK else "rgba(5,150,105,.08)",
  "amb":     "#fbbf24" if DARK else "#b45309",
  "ambbg":   "rgba(251,191,36,.1)"   if DARK else "rgba(180,83,9,.07)",
  "red":     "#f87171" if DARK else "#dc2626",
  "redbg":   "rgba(248,113,113,.1)"  if DARK else "rgba(220,38,38,.07)",
  "tx":      "#f0f0fa" if DARK else "#1a1a2e",
  "tx2":     "#8888aa" if DARK else "#52527a",
  "tx3":     "#44445e" if DARK else "#a0a0b8",
}

st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Sora:wght@300;400;500;600;700&family=Playfair+Display:ital,wght@0,700;1,500&display=swap');

/* ─ hide chrome ─ */
#MainMenu, footer, header,
[data-testid="stToolbar"],
[data-testid="stDecoration"],
[data-testid="stStatusWidget"],
[data-testid="stSidebarCollapseButton"],
[data-testid="collapsedControl"] {{
  display: none !important;
}}

/* ─ global ─ */
html, body, .stApp, [data-testid="stAppViewContainer"] {{
  font-family: 'Sora', sans-serif !important;
  background: {P['bg']} !important;
  color: {P['tx']} !important;
}}
[data-testid="stMain"] {{ background: {P['bg']} !important; }}
.block-container {{
  padding: 2.4rem 3rem 4rem !important;
  max-width: 860px !important;
}}

/* ─ sidebar ─ */
[data-testid="stSidebar"] {{
  background: {P['sb']} !important;
  border-right: 1px solid {P['line']} !important;
  min-width: 224px !important;
  max-width: 224px !important;
}}
[data-testid="stSidebar"] > div:first-child {{
  padding-top: 0 !important;
}}

/* ─ sidebar buttons → nav style ─ */
[data-testid="stSidebar"] .stButton button {{
  width: 100% !important;
  text-align: left !important;
  justify-content: flex-start !important;
  background: transparent !important;
  border: none !important;
  border-left: 3px solid transparent !important;
  border-radius: 0 !important;
  color: {P['tx2']} !important;
  font-family: 'Sora', sans-serif !important;
  font-size: 14px !important;
  font-weight: 500 !important;
  padding: 11px 20px !important;
  letter-spacing: 0 !important;
  box-shadow: none !important;
  transform: none !important;
  transition: background .12s, color .12s !important;
}}
[data-testid="stSidebar"] .stButton button:hover {{
  background: {P['card2']} !important;
  color: {P['tx']} !important;
  transform: none !important;
  opacity: 1 !important;
}}
[data-testid="stSidebar"] .stButton button:focus {{
  box-shadow: none !important; outline: none !important;
}}

/* active nav item */
.nav-active .stButton button {{
  background: {P['acsoft']} !important;
  color: {P['acc']} !important;
  border-left-color: {P['acc']} !important;
  font-weight: 600 !important;
}}
.nav-active .stButton button:hover {{
  background: {P['acsoft']} !important;
  color: {P['acc']} !important;
}}

/* ─ theme toggle ─ */
.theme-wrap .stButton button {{
  background: {P['card2']} !important;
  color: {P['tx2']} !important;
  border: 1px solid {P['line']} !important;
  border-radius: 9px !important;
  border-left: 1px solid {P['line']} !important;
  font-size: 12.5px !important;
  padding: 8px 14px !important;
  justify-content: center !important;
  transform: none !important;
}}
.theme-wrap .stButton button:hover {{
  border-color: {P['acc']} !important;
  color: {P['acc']} !important;
  opacity: 1 !important;
}}

/* ─ form submit button ─ */
[data-testid="stFormSubmitButton"] button {{
  background: {P['acc']} !important;
  color: #fff !important;
  border: none !important;
  border-radius: 9px !important;
  font-family: 'Sora', sans-serif !important;
  font-size: 13px !important;
  font-weight: 600 !important;
  padding: 9px 18px !important;
  box-shadow: none !important;
  width: 100% !important;
  cursor: pointer !important;
  transition: opacity .14s !important;
}}
[data-testid="stFormSubmitButton"] button:hover {{ opacity: .86 !important; }}

/* ─ all other main buttons ─ */
.stButton button {{
  background: {P['acc']} !important;
  color: #fff !important;
  border: none !important;
  border-radius: 9px !important;
  font-family: 'Sora', sans-serif !important;
  font-size: 13px !important;
  font-weight: 600 !important;
  padding: 9px 18px !important;
  box-shadow: none !important;
  transition: opacity .14s !important;
  transform: none !important;
  cursor: pointer !important;
}}
.stButton button:hover {{ opacity: .86 !important; transform: none !important; }}
.stButton button:focus {{ box-shadow: none !important; outline: none !important; }}

/* delete button */
.del-btn .stButton button {{
  background: transparent !important;
  color: {P['tx3']} !important;
  border: 1px solid {P['line']} !important;
  font-size: 11px !important;
  padding: 4px 9px !important;
  border-radius: 6px !important;
  font-weight: 500 !important;
}}
.del-btn .stButton button:hover {{
  color: {P['red']} !important;
  border-color: {P['red']} !important;
  background: {P['redbg']} !important;
  opacity: 1 !important;
}}

/* start button */
.start-btn .stButton button {{
  background: {P['acsoft']} !important;
  color: {P['acc']} !important;
  border: 1px solid rgba(167,139,250,.3) !important;
  font-size: 12px !important;
  padding: 5px 13px !important;
  border-radius: 7px !important;
}}
.start-btn .stButton button:hover {{ opacity: .82 !important; }}

/* ─ inputs ─ */
.stTextInput > div > div > input {{
  background: {P['card2']} !important;
  border: 1.5px solid {P['line']} !important;
  border-radius: 9px !important;
  color: {P['tx']} !important;
  font-family: 'Sora', sans-serif !important;
  font-size: 14px !important;
  padding: 10px 14px !important;
  caret-color: {P['acc']} !important;
}}
.stTextInput > div > div > input:focus {{
  border-color: {P['acc']} !important;
  box-shadow: 0 0 0 3px {P['acsoft']} !important;
  outline: none !important;
}}
.stTextInput > div > div > input::placeholder {{ color: {P['tx3']} !important; }}
.stTextInput label {{ display: none !important; }}

.stTextArea > div > div > textarea {{
  background: {P['card2']} !important;
  border: 1.5px solid {P['line']} !important;
  border-radius: 9px !important;
  color: {P['tx']} !important;
  font-family: 'Sora', sans-serif !important;
  font-size: 14px !important;
  line-height: 1.65 !important;
}}
.stTextArea > div > div > textarea:focus {{
  border-color: {P['acc']} !important;
  box-shadow: 0 0 0 3px {P['acsoft']} !important;
  outline: none !important;
}}
.stTextArea > div > div > textarea::placeholder {{ color: {P['tx3']} !important; }}
.stTextArea label {{ display: none !important; }}

/* ─ checkbox ─ */
.stCheckbox label {{
  color: {P['tx']} !important;
  font-family: 'Sora', sans-serif !important;
  font-size: 14px !important;
}}
.stCheckbox svg {{ color: {P['acc']} !important; }}

/* ─ expander ─ */
[data-testid="stExpander"] {{
  border: 1px solid {P['line']} !important;
  border-radius: 10px !important;
  background: {P['card']} !important;
  margin-bottom: 7px !important;
}}
[data-testid="stExpander"] summary {{
  color: {P['tx']} !important;
  font-family: 'Sora', sans-serif !important;
  font-size: 13.5px !important;
  font-weight: 500 !important;
  padding: 12px 16px !important;
}}
[data-testid="stExpander"] summary:hover {{ color: {P['acc']} !important; }}
[data-testid="stExpander"] [data-testid="stExpanderDetails"] {{
  padding: 4px 16px 14px !important;
}}

/* ─ divider ─ */
hr {{ border-color: {P['line']} !important; margin: 8px 0 !important; }}

/* ─ column gaps ─ */
[data-testid="column"] {{ padding: 0 8px !important; }}
[data-testid="column"]:first-child {{ padding-left: 0 !important; }}
[data-testid="column"]:last-child  {{ padding-right: 0 !important; }}

/* ─ scrollbar ─ */
::-webkit-scrollbar {{ width: 4px !important; }}
::-webkit-scrollbar-thumb {{ background: {P['line']} !important; border-radius: 99px !important; }}

/* ─ success / info ─ */
[data-testid="stAlert"] {{
  border-radius: 9px !important;
  font-family: 'Sora', sans-serif !important;
  font-size: 13px !important;
}}
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# XLSX helpers
# ─────────────────────────────────────────────────────────────────────────────
def now_s(): return datetime.now().strftime("%H:%M")
def dkey(d): return d.strftime("%Y-%m-%d")
def blank(): return {"tasks":[],"routine":[],"mood":"","note":""}

def _hdr(ws, h):
    ws.append(h)
    for c in ws[1]:
        c.font=Font(bold=True, color="FFFFFF")
        c.fill=PatternFill("solid", start_color="1e1e2e")

def _ws(wb, name, h):
    if name not in wb.sheetnames: ws=wb.create_sheet(name); _hdr(ws,h)
    return wb[name]

def _init():
    if os.path.exists(XLSX): return
    wb=Workbook()
    if "Sheet" in wb.sheetnames: del wb["Sheet"]
    for n,h in [(  "Tasks",   ["Date","Task","Done","Created","Done_At"]),
                ("Routine",   ["Date","Slot","Activity","Done","Start","End"]),
                ("Mood_Journal",["Date","Mood","Note"])]:
        _hdr(wb.create_sheet(n), h)
    wb.save(XLSX)

def load():
    _init()
    try: wb=load_workbook(XLSX)
    except: return {}
    D={}
    for r in wb["Tasks"].iter_rows(min_row=2, values_only=True) if "Tasks" in wb.sheetnames else []:
        if not r[0]: continue
        dk,tx,dn,cr,dt=(list(r)+[None]*5)[:5]; dk=str(dk)
        D.setdefault(dk,blank())
        D[dk]["tasks"].append({"text":tx or "","done":dn=="YES","created":cr or "","done_time":dt or ""})
    for r in wb["Routine"].iter_rows(min_row=2, values_only=True) if "Routine" in wb.sheetnames else []:
        if not r[0]: continue
        dk,sl,ac,dn,s,e=(list(r)+[None]*6)[:6]; dk=str(dk)
        D.setdefault(dk,blank())
        D[dk]["routine"].append({"slot":sl or "","activity":ac or "","done":dn=="YES","start":s or "","end":e or ""})
    for r in wb["Mood_Journal"].iter_rows(min_row=2, values_only=True) if "Mood_Journal" in wb.sheetnames else []:
        if not r[0]: continue
        dk,mo,no=(list(r)+[None]*3)[:3]; dk=str(dk)
        D.setdefault(dk,blank())
        D[dk]["mood"]=mo or ""; D[dk]["note"]=no or ""
    return D

def save():
    D=st.session_state.data; _init()
    try: wb=load_workbook(XLSX)
    except: wb=Workbook(); (wb.remove(wb["Sheet"]) if "Sheet" in wb.sheetnames else None)
    wt=_ws(wb,"Tasks",["Date","Task","Done","Created","Done_At"])
    wr=_ws(wb,"Routine",["Date","Slot","Activity","Done","Start","End"])
    wm=_ws(wb,"Mood_Journal",["Date","Mood","Note"])
    for ws in [wt,wr,wm]:
        for row in ws.iter_rows(min_row=2):
            for c in row: c.value=None
    tr=rr=mr=2
    for dk in sorted(D):
        dv=D[dk]
        for t in dv.get("tasks",[]):
            wt.cell(tr,1,dk); wt.cell(tr,2,t["text"])
            wt.cell(tr,3,"YES" if t["done"] else "NO")
            wt.cell(tr,4,t.get("created","")); wt.cell(tr,5,t.get("done_time","")); tr+=1
        for r in dv.get("routine",[]):
            wr.cell(rr,1,dk); wr.cell(rr,2,r.get("slot",""))
            wr.cell(rr,3,r["activity"]); wr.cell(rr,4,"YES" if r["done"] else "NO")
            wr.cell(rr,5,r.get("start","")); wr.cell(rr,6,r.get("end","")); rr+=1
        if dv.get("mood") or dv.get("note"):
            wm.cell(mr,1,dk); wm.cell(mr,2,dv.get("mood",""))
            wm.cell(mr,3,dv.get("note","")); mr+=1
    wb.save(XLSX)

# ─────────────────────────────────────────────────────────────────────────────
# DATA INIT
# ─────────────────────────────────────────────────────────────────────────────
if "data" not in st.session_state: st.session_state.data = load()
data  = st.session_state.data
today = date.today()
TK    = dkey(today)

def ensure(dk):
    if dk not in data: data[dk]=blank()
    return data[dk]

def get_tpl(): return data.get(TPL,blank()).get("routine",[])
def save_tpl(lst):
    if TPL not in data: data[TPL]=blank()
    data[TPL]["routine"]=lst; save()

def apply_tpl():
    day=ensure(TK); ex={r["activity"] for r in day["routine"]}
    for r in get_tpl():
        if r["activity"] not in ex:
            day["routine"].append({"slot":r["slot"],"activity":r["activity"],"done":False,"start":"","end":""})
    save()

apply_tpl()
D = ensure(TK)

def calc_streak():
    """Consecutive days (ending today) where user logged any task or routine activity."""
    from datetime import timedelta
    streak = 0
    check = today
    while True:
        dk = dkey(check)
        dv = data.get(dk, {})
        # "active" = has at least one task OR one routine item
        if dv.get("tasks") or dv.get("routine"):
            streak += 1
            check -= timedelta(days=1)
        else:
            break
    return streak

MOODS = [("😄","Great"),("😊","Good"),("😐","Okay"),("😔","Tough"),("😴","Tired"),("🔥","Focused"),("😰","Stressed")]

# ─────────────────────────────────────────────────────────────────────────────
# UI HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def heading(text):
    st.markdown(f"""
    <div style="margin:22px 0 14px">
      <div style="font-family:'Playfair Display',serif;font-size:1.75rem;
                  font-style:italic;color:{P['tx']};letter-spacing:-.3px">{text}</div>
    </div>""", unsafe_allow_html=True)

def section(label, sub=""):
    s = f' <span style="font-weight:400;text-transform:none;letter-spacing:0;font-size:11px">{sub}</span>' if sub else ""
    st.markdown(f'<p style="font-size:11px;font-weight:600;letter-spacing:1.4px;'
                f'text-transform:uppercase;color:{P["tx3"]};margin:20px 0 12px">{label}{s}</p>',
                unsafe_allow_html=True)

def sep():
    st.markdown(f'<hr style="border:none;border-top:1px solid {P["line"]};margin:6px 0">',
                unsafe_allow_html=True)

def chip(txt, color=None, bg=None, border=None):
    c = color  or P["tx3"]
    b = bg     or P["card2"]
    d = border or P["line"]
    return (f'<span style="font-size:11px;padding:2px 8px;border-radius:20px;'
            f'background:{b};border:1px solid {d};color:{c}">{txt}</span>')

def progress(done, total):
    if not total: return
    pct = int(done/total*100)
    bar = P["grn"] if pct==100 else P["acc"]
    st.markdown(f"""
    <div style="margin:14px 0 4px">
      <div style="display:flex;justify-content:space-between;font-size:11px;
                  color:{P['tx3']};margin-bottom:6px">
        <span>{done} of {total} complete</span>
        <span style="font-weight:600">{pct}%</span>
      </div>
      <div style="height:4px;background:{P['card2']};border-radius:99px;overflow:hidden">
        <div style="height:100%;width:{pct}%;background:{bar};border-radius:99px"></div>
      </div>
    </div>""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# SIDEBAR
# ─────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown(f"""
    <div style="padding:26px 20px 20px;border-bottom:1px solid {P['line']}">
      <div style="font-family:'Playfair Display',serif;font-size:1.4rem;
                  font-weight:700;color:{P['tx']}">✦ Daily</div>
      <div style="font-size:11.5px;color:{P['tx3']};margin-top:5px">
        {today.strftime("%A, %b %d %Y")}
      </div>
    </div>
    <div style="height:8px"></div>
    """, unsafe_allow_html=True)

    # Nav items
    for tid, icon, label in [("todo","☑","To-Do"),("routine","◉","Routine"),
                               ("mood","◈","Mood & Journal"),("history","◎","History")]:
        active = st.session_state.tab == tid
        st.markdown(f'<div class="{"nav-active" if active else ""}">', unsafe_allow_html=True)
        if st.button(f"{icon}  {label}", key=f"nav_{tid}", use_container_width=True):
            st.session_state.tab = tid; st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)

    # Stats
    st.markdown(f'<div style="height:1px;background:{P["line"]};margin:12px 0"></div>', unsafe_allow_html=True)
    ak     = [k for k in data if k != TPL]
    at     = [t for k in ak for t in data[k].get("tasks",[])]
    ar     = [r for k in ak for r in data[k].get("routine",[])]
    dt_    = sum(1 for t in at if t["done"])
    dr_    = sum(1 for r in ar if r["done"])
    streak = calc_streak()

    # Streak display — fire emoji for 3+, spark for 1-2
    if streak >= 7:   s_icon, s_color = "🔥", P["acc"]
    elif streak >= 3: s_icon, s_color = "⚡", P["amb"]
    elif streak >= 1: s_icon, s_color = "✦",  P["grn"]
    else:             s_icon, s_color = "—",  P["tx3"]

    streak_label = f"{s_icon} {streak} day{'s' if streak!=1 else ''}" if streak else "—"

    st.markdown(f"""
    <div style="margin:0 12px 14px;padding:14px 16px;
                background:{P['card2']};border:1px solid {P['line']};
                border-radius:10px;text-align:center">
      <div style="font-size:11px;font-weight:600;letter-spacing:1.3px;
                  text-transform:uppercase;color:{P['tx3']};margin-bottom:6px">Current Streak</div>
      <div style="font-size:1.6rem;font-weight:700;color:{s_color};line-height:1">{streak_label}</div>
      <div style="font-size:10.5px;color:{P['tx3']};margin-top:5px">
        {"Keep it going!" if streak >= 1 else "Log something today to start!"}
      </div>
    </div>
    <div style="padding:0 20px">
    {''.join(f'<div style="display:flex;justify-content:space-between;margin-bottom:10px">'
             f'<span style="font-size:11.5px;color:{P["tx3"]}">{k}</span>'
             f'<span style="font-size:12px;font-weight:600;color:{P["tx2"]}">{v}</span></div>'
             for k,v in [("Days logged",len(ak)),("Tasks done",f"{dt_}/{len(at)}"),("Routine done",f"{dr_}/{len(ar)}")])}
    </div>""", unsafe_allow_html=True)

    # Theme toggle
    st.markdown(f'<div style="height:1px;background:{P["line"]};margin:10px 0 12px"></div>', unsafe_allow_html=True)
    st.markdown('<div class="theme-wrap" style="padding:0 12px">', unsafe_allow_html=True)
    lbl = "☀️  Light mode" if DARK else "🌙  Dark mode"
    if st.button(lbl, key="btn_theme", use_container_width=True):
        st.session_state.theme = "light" if DARK else "dark"; st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# PAGE TITLE
# ─────────────────────────────────────────────────────────────────────────────
tab = st.session_state.tab
TITLES = {"todo":"Today's Tasks","routine":"Daily Routine","mood":"Mood & Journal","history":"History"}
heading(TITLES[tab])
st.markdown(f'<p style="font-size:12px;color:{P["tx3"]};margin:-10px 0 24px">'
            f'{today.strftime("%A, %B %d %Y")}</p>', unsafe_allow_html=True)

# ═════════════════════════════════════════════════════════════════════════════
# TAB: TO-DO
# ═════════════════════════════════════════════════════════════════════════════
if tab == "todo":
    col_l, col_r = st.columns([3, 2], gap="large")

    with col_l:
        section("Add Task")
        with st.form("task_form", clear_on_submit=True):
            ca, cb = st.columns([5, 1])
            new_task = ca.text_input("_nt", placeholder="What needs doing? Press Enter ↵",
                                      label_visibility="collapsed")
            submitted = cb.form_submit_button("Add ＋")
            if submitted and new_task.strip():
                D["tasks"].append({"text":new_task.strip(),"done":False,
                                    "created":now_s(),"done_time":""})
                save(); st.rerun()

        section("Tasks")
        tasks = D.get("tasks", [])
        if not tasks:
            st.markdown(f'<p style="font-size:13.5px;color:{P["tx3"]};padding:14px 0">'
                        f'No tasks yet — add one above ↑</p>', unsafe_allow_html=True)
        else:
            for i, t in enumerate(tasks):
                ca, cb, cc = st.columns([0.36, 5.5, 0.72])
                with ca:
                    chk = st.checkbox("", value=t["done"], key=f"chk_{TK}_{i}",
                                       label_visibility="collapsed")
                    if chk != t["done"]:
                        D["tasks"][i]["done"]      = chk
                        D["tasks"][i]["done_time"] = now_s() if chk else ""
                        save(); st.rerun()
                with cb:
                    strike = "line-through" if t["done"] else "none"
                    tc     = P["tx3"] if t["done"] else P["tx"]
                    chips  = ""
                    if t.get("created"):  chips += chip(f'🕐 {t["created"]}') + " "
                    if t.get("done_time"): chips += chip(f'✓ {t["done_time"]}', color=P["grn"], bg=P["grnbg"], border="rgba(52,211,153,.25)")
                    st.markdown(
                        f'<div style="padding:5px 0;font-size:14px;line-height:1.4;'
                        f'text-decoration:{strike};color:{tc}">{t["text"]}'
                        f'{"<br><span>" + chips + "</span>" if chips else ""}</div>',
                        unsafe_allow_html=True)
                with cc:
                    st.markdown('<div class="del-btn">', unsafe_allow_html=True)
                    if st.button("✕", key=f"del_{TK}_{i}"):
                        D["tasks"].pop(i); save(); st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
                sep()
            progress(sum(1 for t in tasks if t["done"]), len(tasks))

    with col_r:
        section("⏳ Carry-overs")
        pend = [(datetime.strptime(dk,"%Y-%m-%d").strftime("%b %d"), t["text"])
                for dk,dv in sorted(data.items())
                if dk < TK and dk != TPL
                for t in dv.get("tasks",[]) if not t["done"]]
        if not pend:
            st.markdown(f'<p style="font-size:13px;color:{P["tx3"]};padding:12px 0">🎉 All caught up!</p>',
                        unsafe_allow_html=True)
        else:
            for d_lbl, txt in pend:
                st.markdown(f"""
                <div style="display:flex;gap:10px;align-items:flex-start;padding:9px 12px;
                            margin-bottom:6px;background:{P['ambbg']};
                            border:1px solid rgba(251,191,36,.2);border-radius:9px">
                  <span style="font-size:11px;font-weight:700;color:{P['amb']};flex-shrink:0;padding-top:1px">{d_lbl}</span>
                  <span style="font-size:13.5px;color:{P['tx']}">{txt}</span>
                </div>""", unsafe_allow_html=True)

# ═════════════════════════════════════════════════════════════════════════════
# TAB: ROUTINE
# ═════════════════════════════════════════════════════════════════════════════
elif tab == "routine":
    col_l, col_r = st.columns([3, 2], gap="large")

    with col_l:
        section("Today's Routine", today.strftime("%A"))
        routine = D.get("routine", [])
        if not routine:
            st.markdown(f'<p style="font-size:13.5px;color:{P["tx3"]};padding:14px 0">'
                        f'No routine — build your template →</p>', unsafe_allow_html=True)
        else:
            for i, r in enumerate(routine):
                done   = r["done"]
                bdr    = "rgba(52,211,153,.3)" if done else P["line"]
                namec  = P["tx3"] if done else P["tx"]
                strike = "line-through" if done else "none"

                ca, cb, cc = st.columns([0.38, 4.8, 1.55])
                with ca:
                    chk = st.checkbox("", value=done, key=f"rchk_{TK}_{i}",
                                       label_visibility="collapsed")
                    if chk != done:
                        D["routine"][i]["done"] = chk
                        if chk:
                            if not D["routine"][i]["start"]: D["routine"][i]["start"] = now_s()
                            D["routine"][i]["end"] = now_s()
                        else: D["routine"][i]["end"] = ""
                        save(); st.rerun()
                with cb:
                    slot_h = (f'<span style="font-size:11px;color:{P["tx3"]};margin-left:7px">'
                              f'🕐 {r["slot"]}</span>' if r.get("slot") else "")
                    time_h = ""
                    if done and r.get("end"):
                        time_h = f'<br>{chip(f"✓ {r[chr(101)+chr(110)+chr(100)]}", color=P["grn"], bg=P["grnbg"], border="rgba(52,211,153,.25)")}'
                    elif r.get("start"):
                        time_h = f'<br>{chip(f"▶ {r[chr(115)+chr(116)+chr(97)+chr(114)+chr(116)]}", color=P["grn"], bg=P["grnbg"], border="rgba(52,211,153,.25)")}'
                    st.markdown(
                        f'<div style="padding:6px 0 6px 10px;border-left:3px solid {bdr}">'
                        f'<span style="font-size:14px;font-weight:500;'
                        f'text-decoration:{strike};color:{namec}">{r["activity"]}{slot_h}</span>'
                        f'{time_h}</div>', unsafe_allow_html=True)
                with cc:
                    if not done and not r.get("start"):
                        st.markdown('<div class="start-btn">', unsafe_allow_html=True)
                        if st.button("▶ Start", key=f"rs_{TK}_{i}"):
                            D["routine"][i]["start"] = now_s(); save(); st.rerun()
                        st.markdown('</div>', unsafe_allow_html=True)
                sep()
            progress(sum(1 for r in routine if r["done"]), len(routine))

    with col_r:
        section("Template", "set once · repeats daily")
        st.markdown(f'<p style="font-size:12px;color:{P["tx3"]};margin-bottom:14px;line-height:1.6">'
                    f'Add your daily blocks here once — they appear automatically every day.</p>',
                    unsafe_allow_html=True)
        ca, cb, cc = st.columns([1.4, 3.4, 1])
        ts = ca.text_input("_ts", placeholder="06:00", label_visibility="collapsed", key="inp_tslot")
        ta = cb.text_input("_ta", placeholder="Activity…", label_visibility="collapsed", key="inp_tact")
        if cc.button("Add ＋", key="btn_tpl_add"):
            if ta.strip():
                tpl = get_tpl()
                tpl.append({"slot":ts.strip(),"activity":ta.strip(),"done":False,"start":"","end":""})
                save_tpl(tpl); apply_tpl(); st.rerun()

        tpl = get_tpl()
        if not tpl:
            st.markdown(f'<p style="font-size:12px;color:{P["tx3"]};padding:10px 0">No blocks yet.</p>',
                        unsafe_allow_html=True)
        else:
            sep()
            for i, r in enumerate(tpl):
                ca, cb = st.columns([5.8, 0.9])
                sl = f' <span style="font-size:11px;color:{P["tx3"]}">· {r["slot"]}</span>' if r.get("slot") else ""
                ca.markdown(f'<div style="font-size:13.5px;color:{P["tx"]};padding:5px 0">'
                             f'{r["activity"]}{sl}</div>', unsafe_allow_html=True)
                with cb:
                    st.markdown('<div class="del-btn">', unsafe_allow_html=True)
                    if st.button("✕", key=f"tdel_{i}"):
                        tpl=get_tpl(); tpl.pop(i); save_tpl(tpl); st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)

# ═════════════════════════════════════════════════════════════════════════════
# TAB: MOOD & JOURNAL
# ═════════════════════════════════════════════════════════════════════════════
elif tab == "mood":
    col_l, col_r = st.columns([1, 1.6], gap="large")
    cur = D.get("mood","")

    with col_l:
        section("How are you feeling?")
        for row in [MOODS[:4], MOODS[4:]]:
            cols = st.columns(len(row))
            for ci, (em, lb) in enumerate(row):
                full = f"{em} {lb}"
                sel  = cur == full
                bg   = P["acsoft"] if sel else P["card2"]
                bd   = P["acc"]    if sel else P["line"]
                lbc  = P["acc"]    if sel else P["tx3"]
                cols[ci].markdown(f"""
                <div style="padding:12px 4px;border-radius:10px;text-align:center;
                            background:{bg};border:2px solid {bd};margin-bottom:6px">
                  <div style="font-size:1.4rem;margin-bottom:3px">{em}</div>
                  <div style="font-size:11px;font-weight:600;color:{lbc}">{lb}</div>
                </div>""", unsafe_allow_html=True)
                if cols[ci].button(lb, key=f"mood_{TK}_{em}", use_container_width=True):
                    D["mood"]=full; save(); st.rerun()
        if cur:
            st.markdown(f'<p style="font-size:13px;color:{P["tx2"]};margin-top:6px">'
                        f'Selected: <strong style="color:{P["tx"]}">{cur}</strong></p>',
                        unsafe_allow_html=True)

    with col_r:
        section("Journal")
        note = st.text_area("_jrn", value=D.get("note",""), height=190,
                             label_visibility="collapsed", key=f"jrn_{TK}",
                             placeholder="Reflections, wins, blockers, gratitude…")
        if st.button("💾  Save Journal", key="btn_note", use_container_width=True):
            D["note"]=note; save(); st.success("✓ Saved!")

# ═════════════════════════════════════════════════════════════════════════════
# TAB: HISTORY
# ═════════════════════════════════════════════════════════════════════════════
elif tab == "history":
    hk = sorted([k for k in data if k!=TPL], reverse=True)[:30]
    if not hk:
        st.markdown(f'<p style="font-size:13.5px;color:{P["tx3"]};padding:18px 0">No history yet.</p>',
                    unsafe_allow_html=True)
    else:
        for dk in hk:
            dv    = data[dk]
            tasks = dv.get("tasks",[])
            rout  = dv.get("routine",[])
            dt_   = sum(1 for t in tasks if t["done"])
            dr_   = sum(1 for r in rout  if r["done"])
            mood  = dv.get("mood","")
            lbl   = datetime.strptime(dk,"%Y-%m-%d").strftime("%a, %b %d %Y")
            with st.expander(f"{lbl}  {mood}  ·  {dt_}/{len(tasks)} tasks  ·  {dr_}/{len(rout)} routine"):
                ca, cb = st.columns(2)
                with ca:
                    st.markdown(f'<p style="font-size:11px;font-weight:700;letter-spacing:1.2px;'
                                f'text-transform:uppercase;color:{P["tx3"]};margin-bottom:8px">Tasks</p>',
                                unsafe_allow_html=True)
                    for t in tasks:
                        c = P["grn"] if t["done"] else P["tx2"]
                        st.markdown(f'<div style="font-size:13px;color:{c};padding:2px 0">'
                                    f'{"✓" if t["done"] else "○"}  {t["text"]}</div>',
                                    unsafe_allow_html=True)
                    if not tasks: st.caption("None")
                with cb:
                    st.markdown(f'<p style="font-size:11px;font-weight:700;letter-spacing:1.2px;'
                                f'text-transform:uppercase;color:{P["tx3"]};margin-bottom:8px">Routine</p>',
                                unsafe_allow_html=True)
                    for r in rout:
                        c  = P["grn"] if r["done"] else P["tx2"]
                        sl = f' <span style="color:{P["tx3"]};font-size:11px">{r["slot"]}</span>' if r.get("slot") else ""
                        st.markdown(f'<div style="font-size:13px;color:{c};padding:2px 0">'
                                    f'{"✓" if r["done"] else "○"}{sl}  {r["activity"]}</div>',
                                    unsafe_allow_html=True)
                    if not rout: st.caption("None")
                if dv.get("note"):
                    st.markdown(f'<div style="margin-top:10px;padding-top:10px;border-top:1px solid {P["line"]};'
                                f'font-size:12.5px;color:{P["tx2"]};font-style:italic">"{dv["note"]}"</div>',
                                unsafe_allow_html=True)
