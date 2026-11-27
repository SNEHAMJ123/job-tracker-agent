"""AI Job Application Tracker – Streamlit UI (data lives in an Excel file)."""
import html
from datetime import date

import streamlit as st
from dotenv import load_dotenv

load_dotenv()
from src import agent, store  # noqa: E402

st.set_page_config(page_title="Job Application Tracker", page_icon="💼", layout="wide")
COLORS = {"Applied": "#2563EB", "Screening": "#0891B2", "Interview Scheduled": "#D97706", "Interviewed": "#7C3AED",
          "Offer": "#16A34A", "Rejected": "#DC2626", "Withdrawn": "#6B7280"}
st.markdown("""<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
html,body,[class*="css"]{font-family:'Inter',sans-serif}
.block-container{max-width:1300px;padding-top:1.3rem}
.hero{background:linear-gradient(120deg,#1E40AF 0%,#6D28D9 60%,#DB2777 100%);color:#fff;padding:1.4rem 1.8rem;border-radius:18px;
  margin-bottom:1.2rem;box-shadow:0 10px 30px rgba(79,70,229,.25);display:flex;justify-content:space-between;align-items:center;gap:1rem;flex-wrap:wrap}
.hero h1{color:#fff;margin:0;font-size:1.8rem;font-weight:700}.hero p{margin:.3rem 0 0;opacity:.92}
.hero .date{background:rgba(255,255,255,.18);padding:.4rem .9rem;border-radius:999px;font-weight:600;font-size:.9rem}
[data-testid="stMetric"]{background:rgba(127,127,127,.08);border:1px solid rgba(127,127,127,.2);border-left:5px solid #6D28D9;
  border-radius:14px;padding:1rem 1.2rem;box-shadow:0 2px 8px rgba(0,0,0,.05)}
[data-testid="stMetricValue"]{font-weight:700}
button[data-baseweb="tab"]{font-weight:600;padding:.6rem 1rem}
.stButton>button,.stDownloadButton>button{border-radius:10px;font-weight:600}
[data-testid="stSidebar"]{border-right:1px solid rgba(127,127,127,.2)}
.icard{display:flex;justify-content:space-between;align-items:center;gap:1rem;padding:.9rem 1.2rem;margin:.5rem 0;border-radius:14px;
  background:rgba(127,127,127,.08);border:1px solid rgba(127,127,127,.2);border-left:5px solid #2563EB}
.icard span{opacity:.75;font-size:.88rem}.icard.urgent{border-left-color:#F59E0B;background:rgba(245,158,11,.12)}
.badge{background:#2563EB;color:#fff;padding:.25rem .8rem;border-radius:999px;font-size:.78rem;font-weight:600;white-space:nowrap}
.icard.urgent .badge{background:#D97706}
.kcol{border-radius:12px;padding:.5rem .7rem;color:#fff;font-weight:600;font-size:.85rem;margin-bottom:.4rem;display:flex;justify-content:space-between}
.kcard{padding:.7rem .9rem;margin:.4rem 0;border-radius:12px;background:rgba(127,127,127,.08);border:1px solid rgba(127,127,127,.2);font-size:.9rem}
.kcard span{opacity:.75}.kcard small{opacity:.55}
.empty{text-align:center;padding:2.5rem 1rem;border:2px dashed rgba(127,127,127,.35);border-radius:16px;opacity:.85}
.pill{color:#fff;padding:.15rem .7rem;border-radius:999px;font-size:.8rem;font-weight:600}
@media(max-width:640px){.hero h1{font-size:1.3rem}.icard{flex-direction:column;align-items:flex-start}}
</style>""", unsafe_allow_html=True)
st.markdown(f'<div class="hero"><div><h1>💼 AI Job Application Tracker</h1><p>Tell the agent where you applied. '
            f'Everything is saved to Excel and your interviews are tracked.</p></div>'
            f'<div class="date">📅 {date.today():%A, %d %b %Y}</div></div>', unsafe_allow_html=True)

S = st.session_state
client = agent.get_client()
esc = lambda v: html.escape(str(v if v is not None else ""))
pill = lambda s: f'<span class="pill" style="background:{COLORS.get(s, "#6B7280")}">{esc(s)}</span>'
try:
    df = store.load()
except store.StoreError as e:
    st.error(str(e))
    st.stop()
if S.get("flash"):
    st.toast(S.pop("flash"), icon="✅")

with st.sidebar:
    st.markdown("### ⚙️ Workspace")
    st.caption("🔑 AI agent: " + ("**ready**" if client else "**off** (no API key) – use the manual form"))
    st.caption(f"📁 `{store.PATH}`")
    if store.PATH.exists():
        st.download_button("⬇️ Download Excel", store.PATH.read_bytes(), "applications.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch")
    if len(store.upcoming(df, 365)):
        st.download_button("📅 Interviews → calendar (.ics)", store.to_ics(df), "interviews.ics", "text/calendar", width="stretch")
    st.divider()
    st.caption("Tip: edit the Excel file directly if you like – close it before saving from the app.")

t1, t2, t3, t4 = st.tabs(["📈 Dashboard", "➕ Add / Update", "📋 Applications", "📝 Job Details"])

with t1:
    up = store.upcoming(df, 60)
    c = st.columns(4)
    c[0].metric("Applications", len(df))
    c[1].metric("Active", int(df.Status.isin(["Applied", "Screening", "Interview Scheduled", "Interviewed"]).sum()))
    c[2].metric("Upcoming interviews", len(up))
    c[3].metric("Offers", int((df.Status == "Offer").sum()))
    if df.empty:
        st.markdown('<div class="empty"><h3>No applications yet</h3>Open the <b>➕ Add / Update</b> tab and tell the agent '
                    'where you applied.</div>', unsafe_allow_html=True)
    else:
        L, R = st.columns([3, 2])
        with L:
            st.subheader("🗓️ Upcoming interviews")
            if up.empty:
                st.caption("None scheduled yet. Try: “Google interview on 3 Dec at 14:30, video call”.")
            for r in up.to_dict("records"):
                n = (r["Interview Date"] - date.today()).days
                when = "TODAY" if n == 0 else "Tomorrow" if n == 1 else f"in {n} days"
                meta = " · ".join(p for p in [f"{r['Interview Date']} {r['Interview Time']}".strip(), r["Interview Type"], r["Location"]] if p)
                st.markdown(f'<div class="icard{" urgent" if n <= 2 else ""}"><div><b>{esc(r["Company"])} – {esc(r["Job Title"])}</b>'
                            f'<br><span>{esc(meta)}</span></div><div class="badge">{when}</div></div>', unsafe_allow_html=True)
        with R:
            st.subheader("📊 Pipeline")
            st.bar_chart(df.Status.value_counts().reindex(store.STATUSES).fillna(0), color="#6D28D9")
            fu = store.followups(df)
            if len(fu):
                st.subheader("⏰ Follow up")
                for r in fu.head(5).to_dict("records"):
                    st.markdown(f'<div class="kcard"><b>{esc(r["Company"])}</b> <span>– {esc(r["Job Title"])}</span><br>'
                                f'<small>applied {esc(r["Date Applied"])}</small></div>', unsafe_allow_html=True)
        st.subheader("🧭 Board")
        main = ["Applied", "Screening", "Interview Scheduled", "Interviewed", "Offer"]
        for col, s in zip(st.columns(5), main):
            rows = df[df.Status == s].to_dict("records")
            with col:
                st.markdown(f'<div class="kcol" style="background:{COLORS[s]}"><span>{s}</span><span>{len(rows)}</span></div>', unsafe_allow_html=True)
                for r in rows[:8]:
                    st.markdown(f'<div class="kcard"><b>{esc(r["Company"])}</b><br><span>{esc(r["Job Title"])}</span><br>'
                                f'<small>{esc(r["Date Applied"])}</small></div>', unsafe_allow_html=True)
                if len(rows) > 8:
                    st.caption(f"+{len(rows) - 8} more")
        closed = df[df.Status.isin(["Rejected", "Withdrawn"])]
        if len(closed):
            with st.expander(f"Closed ({len(closed)})"):
                for r in closed.to_dict("records"):
                    st.markdown(f'{pill(r["Status"])} &nbsp; **{esc(r["Company"])}** – {esc(r["Job Title"])}', unsafe_allow_html=True)

with t2:
    left, right = st.columns(2, gap="large")
    with left:
        st.subheader("🤖 Tell the agent")
        examples = ["Applied to Infosys as Data Analyst in Pune yesterday", "Infosys interview next Tuesday 11am, video call",
                    "Got an offer from TCS"]
        ec = st.columns(len(examples))
        for col, ex in zip(ec, examples):
            col.button(ex[:26] + "…", key=f"ex_{ex[:8]}", help=ex, width="stretch", on_click=lambda e=ex: S.update(msg=e))
        msg = st.text_area("Message", key="msg", height=90, max_chars=2000, placeholder="Describe what happened…")
        jd = st.text_area("Job description (optional – saved with a new application)", height=150, max_chars=30000)
        if st.button("🚀 Send to agent", type="primary", disabled=not client or not msg.strip(), width="stretch"):
            with st.spinner("Working…"):
                try:
                    S.flash = agent.run(client, msg, jd.strip())
                    st.rerun()
                except Exception as e:
                    st.error(f"AI request failed ({type(e).__name__}). Check key/quota or use the manual form.")
        if not client:
            st.info("Set OPENAI_API_KEY to enable the agent. The manual form always works.")
    with right:
        st.subheader("✍️ Manual form")
        with st.form("manual", clear_on_submit=True, border=True):
            a, b = st.columns(2)
            company, title = a.text_input("Company *", max_chars=100), b.text_input("Job title *", max_chars=150)
            loc, applied = a.text_input("Location", max_chars=100), b.date_input("Date applied", date.today())
            link, notes = a.text_input("Job link", max_chars=500), b.text_input("Notes", max_chars=2000)
            i1, i2, i3 = st.columns(3)
            idate = i1.date_input("Interview date", value=None)
            itime = i2.text_input("Time (HH:MM)", max_chars=5)
            itype = i3.text_input("Type", max_chars=50, placeholder="video, onsite…")
            jdesc = st.text_area("Job description", height=120, max_chars=30000)
            if st.form_submit_button("💾 Save application", type="primary", width="stretch"):
                try:
                    row = store.add(company, title, applied, loc, link, jdesc, notes)
                    if idate:
                        store.update(row["ID"], **{"Interview Date": idate, "Interview Time": itime,
                                                   "Interview Type": itype, "Status": "Interview Scheduled"})
                    S.flash = f"Saved {company} – {title}."
                    st.rerun()
                except store.StoreError as e:
                    st.error(str(e))

with t3:
    if df.empty:
        st.markdown('<div class="empty">No applications yet.</div>', unsafe_allow_html=True)
    else:
        f1, f2 = st.columns([2, 3])
        stat = f1.multiselect("Status", store.STATUSES, placeholder="All statuses")
        q = f2.text_input("Search", placeholder="Company or job title").lower()
        EDIT = ["Company", "Job Title", "Location", "Date Applied", "Status", "Interview Date", "Interview Time", "Interview Type", "Notes"]
        view = df[["ID"] + EDIT]
        if stat:
            view = view[view.Status.isin(stat)]
        if q:
            view = view[view.Company.str.lower().str.contains(q, regex=False) | view["Job Title"].str.lower().str.contains(q, regex=False)]
        st.caption(f"Showing {len(view)} of {len(df)} · double-click a cell to edit, then save")
        ed = st.data_editor(view, hide_index=True, disabled=["ID"], width="stretch", key="ed", column_config={
            "ID": st.column_config.NumberColumn(width="small"),
            "Status": st.column_config.SelectboxColumn(options=store.STATUSES, required=True),
            "Date Applied": st.column_config.DateColumn(format="YYYY-MM-DD"),
            "Interview Date": st.column_config.DateColumn(format="YYYY-MM-DD")})
        if st.button("💾 Save changes", type="primary"):
            full, e = df.set_index("ID"), ed.set_index("ID")
            for col in EDIT:
                full.loc[e.index, col] = e[col]
            try:
                store.save(full.reset_index())
                S.flash = "Changes saved."
                st.rerun()
            except store.StoreError as err:
                st.error(str(err))
        with st.expander("🗑️ Delete an application"):
            opt = {f"{r.ID} – {r.Company} – {r._3}": r.ID for r in df.itertuples()}
            pick = st.selectbox("Application", list(opt))
            if st.button("Delete permanently"):
                store.delete(opt[pick])
                S.flash = "Deleted."
                st.rerun()

with t4:
    if df.empty:
        st.markdown('<div class="empty">No applications yet.</div>', unsafe_allow_html=True)
    else:
        opt = {f"{r.ID} – {r.Company} – {r._3}": r.ID for r in df.itertuples()}
        pick = st.selectbox("Application", list(opt), key="jd_pick")
        row = df[df.ID == opt[pick]].iloc[0]
        st.markdown(f'<div class="icard"><div><b style="font-size:1.15rem">{esc(row.Company)}</b> – {esc(row["Job Title"])}<br>'
                    f'<span>📍 {esc(row.Location or "—")} · applied {esc(row["Date Applied"])}'
                    f'{" · interview " + esc(row["Interview Date"]) + " " + esc(row["Interview Time"]) if row["Interview Date"] else ""}</span></div>'
                    f'<div>{pill(row.Status)}</div></div>', unsafe_allow_html=True)
        if row["Job Link"].startswith(("http://", "https://")):
            st.link_button("🔗 Open job posting", row["Job Link"])
        new = st.text_area("Job description", row["Job Description"], height=360, max_chars=30000, key=f"jd_{row.ID}")
        if st.button("💾 Save description", type="primary"):
            try:
                store.update(int(row.ID), **{"Job Description": new})
                S.flash = "Description saved."
                st.rerun()
            except store.StoreError as e:
                st.error(str(e))