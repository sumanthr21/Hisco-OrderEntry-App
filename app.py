"""
app.py - Streamlit front-end:  streamlit run app.py

Team workflow: agents send their EOD workbook -> a team member drops the files here ->
preview what will be added -> Apply -> download (and/or commit) the updated master.
"""
import hashlib
import os
import tempfile

import pandas as pd
import streamlit as st

import eod_core as core

try:
    import gh_sync
except Exception:          # requests missing - GitHub features simply stay off
    gh_sync = None

st.set_page_config(page_title="EOD -> Master Report", page_icon=":bar_chart:", layout="wide")


def secret(key, default=None):
    try:
        return st.secrets[key]
    except Exception:
        return os.environ.get(key, default)


# ---- optional password gate (set APP_PASSWORD in secrets) --------------------------------------
if secret("APP_PASSWORD"):
    if st.text_input("Password", type="password") != secret("APP_PASSWORD"):
        st.stop()

GH_OK = bool(gh_sync and secret("GITHUB_TOKEN") and secret("GITHUB_REPO"))
MASTER_PATH = secret("MASTER_PATH", "master/Hisco_OS_Shopify_Order_Entry_Review_Report.xlsx")
BRANCH = secret("GITHUB_BRANCH", "main")

st.title("EOD -> Master Report")

# ---- 1. master -----------------------------------------------------------------------------------
st.subheader("1. Master report")
if GH_OK and st.button("Load latest master from GitHub"):
    with st.spinner("Downloading master..."):
        st.session_state["master"] = gh_sync.download_master(secret("GITHUB_REPO"), MASTER_PATH, secret("GITHUB_TOKEN"), BRANCH)
        st.session_state.pop("plan", None)
        st.session_state.pop("plan_sig", None)
up = st.file_uploader("...or upload the master workbook", type="xlsx", key="master_up")
if up is not None and st.session_state.get("master_up_id") != up.file_id:   # only when a NEW file is chosen
    st.session_state["master"] = up.getvalue()
    st.session_state["master_up_id"] = up.file_id
    st.session_state.pop("plan", None)
    st.session_state.pop("plan_sig", None)

master = st.session_state.get("master")
if not master:
    st.info("Load the master report to continue.")
    st.stop()
st.caption(f"Master loaded: {len(master) / 1e6:.1f} MB")

# ---- 2. EOD files ----------------------------------------------------------------------------------
st.subheader("2. Agents' EOD files")
eods = st.file_uploader("Drop Jomari / Stephanie / Ailyn ... EOD files", type="xlsx", accept_multiple_files=True)
if not eods:
    st.stop()

sig = hashlib.md5(master[:4096] + len(master).to_bytes(8, "big") + b"".join(f.getvalue() for f in eods)).hexdigest()
if st.session_state.get("plan_sig") != sig or "plan" not in st.session_state:
    tmp = tempfile.mkdtemp()
    mpath = os.path.join(tmp, "master.xlsx")
    open(mpath, "wb").write(master)
    paths = []
    for f in eods:
        p = os.path.join(tmp, f.name)
        open(p, "wb").write(f.getvalue())
        paths.append((p, f.name))
    with st.spinner("Comparing with the master..."):
        st.session_state.update(plan=core.build_plan(mpath, paths), plan_sig=sig, mpath=mpath)
plan = st.session_state["plan"]

# ---- 3. preview ----------------------------------------------------------------------------------------
st.subheader("3. Preview")
cols = st.columns(max(1, len(plan.stats)))
for col, (kind, s) in zip(cols, plan.stats.items()):
    col.metric(kind, f"{s['new']} new", f"{s['duplicate']} already in master", delta_color="off")
for w in plan.warnings:
    st.warning(w)
for kind, rows in plan.new_rows.items():
    if rows:
        fields = [f for f in core.TARGETS[kind]["fields"] if f not in ("year", "month", "week")]
        with st.expander(f"{kind}: {len(rows)} rows to be added"):
            st.dataframe(pd.DataFrame([{f: r.get(f) for f in fields} for r in rows]), use_container_width=True, hide_index=True)

# ---- 4. apply -------------------------------------------------------------------------------------------
st.subheader("4. Apply")
if plan.total_new == 0:
    st.success("Nothing new - everything in these files is already in the master.")
    st.stop()

if st.button(f"Add {plan.total_new} rows to the master", type="primary"):
    out = os.path.join(os.path.dirname(st.session_state["mpath"]), "updated.xlsx")
    with st.spinner("Writing..."):
        info = core.apply_plan(st.session_state["mpath"], out, plan)
    new_bytes = open(out, "rb").read()
    st.session_state["master"] = new_bytes          # next upload builds on the updated master
    st.session_state["result"] = (new_bytes, max(plan.dates), core.format_report(plan, info, True))
    st.session_state.pop("plan_sig", None)

if "result" in st.session_state:
    data, d, report = st.session_state["result"]
    st.success("Master updated.")
    st.code(report)
    fname = f"Hisco - OS - Shopify Order Entry & Review Report {d.day}-{d:%b}-{d.year}.xlsx"
    st.download_button("Download updated master", data, file_name=fname,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if GH_OK and st.button("Commit updated master to GitHub"):
        url = gh_sync.commit_master(secret("GITHUB_REPO"), MASTER_PATH, data, f"EOD update {d.isoformat()}", secret("GITHUB_TOKEN"), BRANCH)
        st.success(f"Committed: {url}")
    st.caption("Summary tabs recalculate when the file is opened in Excel.")
