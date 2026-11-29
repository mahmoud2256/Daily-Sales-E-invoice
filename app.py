import io
from datetime import datetime

import pandas as pd
import streamlit as st

from core import (build_ap_lookup, build_master_lookup, build_rows, invoice_summary, read_any,
                  read_countries, read_validation, review_credit_notes, write_template)

st.set_page_config(page_title="Daily Sales E-invoice", page_icon="🧾", layout="wide")

CSS = """
<style>
html, body, .stApp { background:#0A0F14 !important; color:#E6EEF2; font-family:'Inter',system-ui,sans-serif; }
[data-testid="stAppViewContainer"], [data-testid="stMain"], header[data-testid="stHeader"]{ background:transparent !important; }
section[data-testid="stSidebar"]{display:none;}
.block-container{ position:relative; z-index:2; max-width:1280px; padding-top:2rem; }
.bg-wrap{ position:fixed; inset:0; z-index:0; overflow:hidden; pointer-events:none; background:#0A0F14; }
.orb{ position:absolute; border-radius:50%; filter:blur(95px); opacity:.5; }
.o1{ width:560px; height:560px; background:#0D9488; left:-140px; top:-150px; animation:d1 24s ease-in-out infinite alternate; }
.o2{ width:520px; height:520px; background:#1E3A8A; right:-110px; top:18%; animation:d2 28s ease-in-out infinite alternate; }
.o3{ width:430px; height:430px; background:#B45309; left:40%; bottom:-190px; opacity:.26; animation:d3 32s ease-in-out infinite alternate; }
.grid{ position:absolute; inset:0; background-image:linear-gradient(rgba(255,255,255,.035) 1px,transparent 1px),linear-gradient(90deg,rgba(255,255,255,.035) 1px,transparent 1px); background-size:44px 44px; }
@keyframes d1{ to{ transform:translate(220px,160px) scale(1.15);} }
@keyframes d2{ to{ transform:translate(-240px,120px) scale(.9);} }
@keyframes d3{ to{ transform:translate(-260px,-80px) scale(1.2);} }
@media (prefers-reduced-motion: reduce){ .orb{ animation:none !important; } }
.glass{ background:rgba(255,255,255,.055); border:1px solid rgba(255,255,255,.1); border-radius:16px; backdrop-filter:blur(14px); }
.header-card{ padding:20px 26px; display:flex; justify-content:space-between; align-items:center; margin-bottom:18px; }
.card{ padding:14px 16px; }
.card h4{ margin:0 0 3px 0; color:#E6EEF2; font-size:14px; font-weight:700; }
.card p{ margin:0 0 8px 0; color:#8FA3AE; font-size:11px; }
.badge{ font-size:10px; font-weight:600; padding:3px 10px; border-radius:99px; display:inline-block; }
.badge-req{ background:rgba(52,211,153,.15); color:#6EE7B7; }
.badge-opt{ background:rgba(245,184,65,.16); color:#F8CF7A; }
.metric-card{ padding:14px 16px; }
.metric-card .l{ color:#8FA3AE; font-size:11px; }
.metric-card .v{ font-size:15px; font-weight:800; margin-top:3px; }
.metric-card .s{ color:#8FA3AE; font-size:10px; margin-top:2px; }
h1,h2,h3,h4{ color:#E6EEF2 !important; }
[data-testid="stFileUploaderDropzone"]{ background:rgba(255,255,255,.04) !important; border:1px dashed rgba(255,255,255,.22) !important; border-radius:12px !important; }
[data-testid="stFileUploader"] button{ background:rgba(255,255,255,.08) !important; color:#E6EEF2 !important; border:1px solid rgba(255,255,255,.18) !important; border-radius:8px !important; }
div.stButton > button{ background:linear-gradient(90deg,#34D399,#2DD4BF) !important; color:#04201C !important; font-weight:700 !important; border:0 !important; border-radius:10px !important; }
.stDownloadButton > button{ background:linear-gradient(90deg,#34D399,#2DD4BF) !important; color:#04201C !important; font-weight:700 !important; border:0 !important; border-radius:10px !important; }
[data-testid="stMetric"]{ background:rgba(255,255,255,.055); border:1px solid rgba(255,255,255,.1); border-radius:14px; padding:12px 16px; }
[data-testid="stMetricLabel"]{ color:#8FA3AE !important; }
hr{ border-color:rgba(255,255,255,.1) !important; }
</style>
<div class="bg-wrap"><div class="orb o1"></div><div class="orb o2"></div><div class="orb o3"></div><div class="grid"></div></div>
"""
st.markdown(CSS, unsafe_allow_html=True)

st.markdown("""
<div class="glass header-card">
  <div style="display:flex;align-items:center;gap:16px;">
    <div style="width:50px;height:50px;border-radius:13px;background:linear-gradient(135deg,#34D399,#0D9488);display:flex;align-items:center;justify-content:center;">
      <svg width="26" height="26" viewBox="0 0 24 24" fill="none" stroke="#04201C" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M6 3h9l4 4v14H6z"/><path d="M9 12h7M9 16h7M9 8h3"/></svg>
    </div>
    <div><div style="font-size:24px;font-weight:800;letter-spacing:-.3px;">Daily Sales E-invoice</div>
    <div style="font-size:12px;color:#8FA3AE;margin-top:3px;">ETA Portal Converter &middot; v20 &middot; Refund Check</div></div>
  </div>
  <div style="text-align:right;font-size:12px;color:#8FA3AE;">Developed by <span style="color:#E6EEF2;font-weight:700;">Mahmoud Amin</span></div>
</div>
""", unsafe_allow_html=True)

d1, d2, d3, d4 = st.columns(4)
d1.markdown('<div class="glass metric-card"><div class="l">Invoice Link</div><div class="v" style="color:#34D399;">Client Code + Invoice no.</div><div class="s">PO / Requester / Company ID</div></div>', unsafe_allow_html=True)
d2.markdown('<div class="glass metric-card"><div class="l">Date</div><div class="v">One date for all rows</div><div class="s">YYYY-MM-DD</div></div>', unsafe_allow_html=True)
d3.markdown('<div class="glass metric-card"><div class="l">Address / Tax ID</div><div class="v">From Masterdata</div><div class="s" style="color:#34D399;">Blank if not found</div></div>', unsafe_allow_html=True)
d4.markdown('<div class="glass metric-card"><div class="l">Refunds</div><div class="v" style="color:#F5B841;">Checked vs journal</div><div class="s">Wrong ones are corrected</div></div>', unsafe_allow_html=True)

st.markdown("### Converter Workspace")
c1, c2, c3 = st.columns(3)
with c1:
    st.markdown('<div class="glass card"><h4>Sales Data (EG)</h4><p>EG_YYYY-MM-DD_HH-MM-SS.csv / xlsx</p><span class="badge badge-req">Required</span></div>', unsafe_allow_html=True)
    sales_file = st.file_uploader("sales", type=["xlsx", "xls", "csv"], key="f1", label_visibility="collapsed")
with c2:
    st.markdown('<div class="glass card"><h4>All Processed Transactions</h4><p>PO NUM + Requester + Company ID</p><span class="badge badge-req">Required</span></div>', unsafe_allow_html=True)
    all_proc_file = st.file_uploader("all", type=["xlsx", "xls", "csv"], key="f2", label_visibility="collapsed")
with c3:
    st.markdown('<div class="glass card"><h4>Masterdata File</h4><p>Tax number + address by Company ID</p><span class="badge badge-req">Required</span></div>', unsafe_allow_html=True)
    master_file = st.file_uploader("master", type=["xlsx", "xls", "csv"], key="f3", label_visibility="collapsed")

c4, c5 = st.columns(2)
with c4:
    st.markdown('<div class="glass card"><h4>Empty Template File</h4><p>ETA upload template (sheet: Invoices)</p><span class="badge badge-req">Required</span></div>', unsafe_allow_html=True)
    template_file = st.file_uploader("template", type=["xlsx"], key="f4", label_visibility="collapsed")
with c5:
    st.markdown('<div class="glass card"><h4>Customer Invoice Journal</h4><p>Validation + refund correction</p><span class="badge badge-opt">Recommended</span></div>', unsafe_allow_html=True)
    trans_file = st.file_uploader("trans", type=["xlsx", "xls", "csv"], key="f5", label_visibility="collapsed")

st.markdown("---")
s1, s2 = st.columns([2, 3])
with s1:
    st.markdown("#### Generation Settings")
    inv_date = st.date_input("Invoice Date (written on every row)", value=datetime.now().date())
    keep_mice = st.text_input("Keep ' MICE' in the name for (comma separated keywords)", value="AMOUN")
with s2:
    st.markdown("#### Step 1")
    st.caption("Upload the files, then press the button. Refunds are checked against the journal and the wrong ones are fixed. "
               "Step 2 lets you choose which invoices go to the template.")
    prep_btn = st.button("Read files & list invoices", use_container_width=True, type="primary")

# ------------------------------------------------------------------ step 1
if prep_btn:
    if not sales_file or not all_proc_file or not master_file or not template_file:
        st.error("Upload Sales EG + All Processed + Masterdata + Empty Template")
        st.stop()
    try:
        eg = read_any(sales_file)
        ap = read_any(all_proc_file)
        master = read_any(master_file)
        ar_set, en_map = read_countries(template_file)
    except Exception as e:  # noqa: BLE001
        st.error(f"Could not read the files: {e}")
        st.stop()
    if "internalid" not in eg.columns:
        st.error("Sales file has no 'internalid' column - is this the EG file?")
        st.stop()
    for need in ("Client Code", "Invoice no."):
        if need not in ap.columns:
            st.error(f"All Processed file has no '{need}' column")
            st.stop()

    keywords = [k.strip() for k in keep_mice.split(",") if k.strip()]
    df = build_rows(eg, build_ap_lookup(ap), build_master_lookup(master), pd.Timestamp(inv_date), ar_set, en_map, keywords)

    jr, review = None, None
    if trans_file is not None:
        try:
            jr = read_validation(trans_file)
        except Exception as e:  # noqa: BLE001
            st.warning(f"Validation file could not be used: {e}")
    if jr is not None:
        df, review = review_credit_notes(df, jr)

    summ = invoice_summary(df)
    if jr is not None:
        jr = jr.assign(Invoice=jr["Invoice"].astype(str).str.strip())
        jr["journal"] = pd.to_numeric(jr["Invoice amount, currency"], errors="coerce").abs()
        jsum = jr.groupby("Invoice", as_index=False)["journal"].sum()
        summ = summ.merge(jsum, left_on="مسلسل الفاتورة", right_on="Invoice", how="left").drop(columns="Invoice")
        summ["diff"] = (summ["total"] - summ["journal"]).round(2)
        summ["check"] = summ.apply(lambda r: "not in journal" if pd.isna(r["journal"])
                                   else ("OK" if abs(r["diff"]) < 1 else "diff"), axis=1)
    summ["refund"] = ""
    if review is not None and len(review):
        summ["refund"] = summ["مسلسل الفاتورة"].map(dict(zip(review["invoice"], review["status"]))).fillna("")
    default_sel = (summ["type"] == "فاتورة") | summ["refund"].isin(["Matched", "Corrected"])
    summ.insert(0, "اختيار", default_sel)
    st.session_state.update(df=df, summ=summ, review=review, tpl_bytes=template_file.getvalue(),
                            ed_ver=st.session_state.get("ed_ver", 0) + 1)

# ------------------------------------------------------------------ refund report
review = st.session_state.get("review")
if review is not None and len(review):
    st.markdown("### Refund check")
    fixed = review[review["status"] == "Corrected"]
    for _, r in fixed.iterrows():
        st.warning(f"**{r['invoice']}** - {r['note']} ({r['lines_before']} سطر ← {r['lines_after']})")
    for _, r in review[review["status"].isin(["VAT differs", "Not in journal"])].iterrows():
        st.error(f"**{r['invoice']}** - {r['note']}")
    n_ok = int((review["status"] == "Matched").sum())
    st.caption(f"Matched: {n_ok} | Corrected: {len(fixed)} | Needs manual review: "
               f"{int(review['status'].isin(['VAT differs', 'Not in journal']).sum())}")
    with st.expander("Refund review table", expanded=False):
        st.dataframe(review.drop(columns=["note"]), use_container_width=True, hide_index=True)
    rbuf = io.BytesIO()
    review.to_excel(rbuf, index=False)
    st.download_button("Download refund review", data=rbuf.getvalue(), file_name="Refund_Review.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ------------------------------------------------------------------ step 2
if "summ" in st.session_state:
    df = st.session_state["df"]
    summ = st.session_state["summ"]
    st.markdown("### Step 2 - Choose invoices")
    st.caption("Refunds that match the journal (or were corrected) are selected by default. Others are unchecked - review them first.")
    b1, b2, b3, _ = st.columns([1, 1, 1.4, 3])
    if b1.button("Select all", use_container_width=True):
        st.session_state["summ"]["اختيار"] = True
        st.session_state["ed_ver"] += 1
        st.rerun()
    if b2.button("Clear", use_container_width=True):
        st.session_state["summ"]["اختيار"] = False
        st.session_state["ed_ver"] += 1
        st.rerun()
    if b3.button("Invoices only", use_container_width=True):
        st.session_state["summ"]["اختيار"] = st.session_state["summ"]["type"] == "فاتورة"
        st.session_state["ed_ver"] += 1
        st.rerun()

    edited = st.data_editor(
        st.session_state["summ"], hide_index=True, use_container_width=True, height=420,
        key=f"ed_{st.session_state['ed_ver']}",
        disabled=[c for c in summ.columns if c != "اختيار"],
        column_config={"اختيار": st.column_config.CheckboxColumn("Export?")})
    chosen = edited[edited["اختيار"]]["مسلسل الفاتورة"].tolist()
    out_df = df[df["مسلسل الفاتورة"].isin(chosen)].reset_index(drop=True)

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Invoices selected", len(chosen))
    m2.metric("Total lines", len(out_df))
    m3.metric("Lines with VAT 14", int((pd.to_numeric(out_df["الضريبة 1 - النسبة"], errors="coerce") == 14).sum()))
    m4.metric("Missing in Masterdata", int(out_df.groupby("مسلسل الفاتورة")["رقم ت.ض - رقم قومى"].first().isna().sum()) if len(out_df) else 0)

    if len(out_df):
        xbytes = write_template(st.session_state["tpl_bytes"], out_df)
        date_txt = pd.Timestamp(out_df["تاريخ الاصدار"].iloc[0]).strftime("%Y-%m-%d")
        st.dataframe(out_df[["مسلسل الفاتورة", "نوع الوثيقة", "الاسم", "رقم ت.ض - رقم قومى", "مرجع طلب الشراء",
                             "مرجع أمر البيع", "السعر قبل الخصم", "العملة", "الضريبة 1 - النسبة"]].head(30),
                     use_container_width=True, height=300)
        st.download_button("Download Output", data=xbytes, file_name=f"Daily_Sales_{date_txt}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           use_container_width=True)
    else:
        st.info("Select at least one invoice.")

st.markdown('<div style="text-align:center;color:#6B7F8B;font-size:11px;margin-top:24px;">Developed by Mahmoud Amin &middot; v20</div>', unsafe_allow_html=True)
