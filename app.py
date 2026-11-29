import io
from datetime import datetime

import pandas as pd
import streamlit as st

from core import (build_ap_lookup, build_master_lookup, build_rows, invoice_summary,
                  read_any, read_countries, read_validation, write_template)

st.set_page_config(page_title="Daily Sales E-invoice", page_icon="🧾", layout="wide")

CSS = """
<style>
.stApp { background-color: #0F172A; color: #E2E8F0; }
header[data-testid="stHeader"] { background: #0F172A; }
section[data-testid="stSidebar"]{display:none;}
.header-card{background:linear-gradient(135deg,#1E293B 0%,#0F172A 100%);border:1px solid #334155;border-radius:16px;padding:18px 22px;display:flex;justify-content:space-between;align-items:center;margin-bottom:18px;box-shadow:0 8px 24px rgba(0,0,0,0.4);}
.card{background:#1E293B;border:1px solid #334155;border-radius:14px;padding:14px;box-shadow:0 4px 16px rgba(0,0,0,0.3);}
.card h4{margin:6px 0 2px 0;color:#F1F5F9;font-size:14px;font-weight:700;}
.card p{margin:0;color:#94A3B8;font-size:11px;}
.badge{font-size:10px;padding:3px 8px;border-radius:10px;margin-top:6px;display:inline-block;}
.badge-req{background:#1E3A8A;color:#93C5FD;border:1px solid #3B82F6;}
.badge-opt{background:#334155;color:#CBD5E1;}
.badge-tpl{background:#0F766E;color:#99F6E4;border:1px solid #14B8A6;}
.badge-val{background:#14532D;color:#86EFAC;border:1px solid #22C55E;}
[data-testid="stFileUploaderDropzone"]{background-color:#0F172A !important;border:1px dashed #475569 !important;border-radius:10px !important;}
[data-testid="stFileUploader"] button{background-color:#2563EB !important;color:white !important;border:none !important;border-radius:8px !important;}
div.stButton > button{background:linear-gradient(90deg,#2563EB,#1D4ED8) !important;color:white !important;font-weight:700 !important;border:none !important;border-radius:10px !important;}
.stDownloadButton > button{background:linear-gradient(90deg,#059669,#047857) !important;color:white !important;font-weight:700 !important;border:none !important;border-radius:10px !important;}
.metric-card{background:#1E293B;border:1px solid #334155;border-radius:12px;padding:14px;}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)

st.markdown("""
<div class="header-card">
  <div style="display:flex;align-items:center;gap:14px;">
    <div style="width:52px;height:52px;background:#2563EB;border-radius:12px;display:flex;align-items:center;justify-content:center;font-size:26px;">🧾</div>
    <div><div style="font-size:24px;font-weight:800;color:#F8FAFC;">Daily Sales E-invoice</div>
    <div style="font-size:12px;color:#94A3B8;">ETA Portal Converter • v19 - Invoice Selection + Masterdata Lookup</div></div>
  </div>
  <div style="text-align:right;"><div style="color:#F8FAFC;font-size:13px;font-weight:700;">Developed by Mahmoud Amin</div></div>
</div>
""", unsafe_allow_html=True)

d1, d2, d3, d4 = st.columns(4)
d1.markdown('<div class="metric-card"><div style="color:#94A3B8;font-size:11px;">Invoice Link</div><div style="font-size:13px;font-weight:800;color:#22C55E;">Client Code + Invoice no.</div><div style="font-size:10px;color:#94A3B8;">PO / Requester / Company ID</div></div>', unsafe_allow_html=True)
d2.markdown('<div class="metric-card"><div style="color:#94A3B8;font-size:11px;">Date</div><div style="font-size:13px;font-weight:700;color:#3B82F6;">One date for all rows</div><div style="font-size:10px;color:#94A3B8;">YYYY-MM-DD</div></div>', unsafe_allow_html=True)
d3.markdown('<div class="metric-card"><div style="color:#94A3B8;font-size:11px;">Address / Tax ID</div><div style="font-size:13px;font-weight:700;">From Masterdata</div><div style="font-size:10px;color:#22C55E;">Blank if not found</div></div>', unsafe_allow_html=True)
d4.markdown('<div class="metric-card"><div style="color:#94A3B8;font-size:11px;">Invoices</div><div style="font-size:13px;font-weight:700;">You choose which to export</div><div style="font-size:10px;color:#94A3B8;">Credit notes: off by default</div></div>', unsafe_allow_html=True)

st.markdown("### Converter Workspace")
c1, c2, c3 = st.columns(3)
with c1:
    st.markdown('<div class="card"><h4>📊 Sales Data (EG)</h4><p>EG_YYYY-MM-DD_HH-MM-SS.csv / xlsx - Detailed lines</p><span class="badge badge-req">Required - Main</span></div>', unsafe_allow_html=True)
    sales_file = st.file_uploader("sales", type=["xlsx", "xls", "csv"], key="f1", label_visibility="collapsed")
with c2:
    st.markdown('<div class="card"><h4>📋 All Processed Transactions</h4><p>PO NUM + Requester + Company ID (by Client Code + Invoice no.)</p><span class="badge badge-req">Required - PO/Requester</span></div>', unsafe_allow_html=True)
    all_proc_file = st.file_uploader("all", type=["xlsx", "xls", "csv"], key="f2", label_visibility="collapsed")
with c3:
    st.markdown('<div class="card"><h4>🗄️ Masterdata File</h4><p>Customers - tax number + address (matched by Company ID)</p><span class="badge badge-req">Required - Address</span></div>', unsafe_allow_html=True)
    master_file = st.file_uploader("master", type=["xlsx", "xls", "csv"], key="f3", label_visibility="collapsed")

c4, c5 = st.columns(2)
with c4:
    st.markdown('<div class="card"><h4>📄 Empty Template File</h4><p>ETA upload template (sheet: Invoices)</p><span class="badge badge-tpl">Template - Required</span></div>', unsafe_allow_html=True)
    template_file = st.file_uploader("template", type=["xlsx"], key="f4", label_visibility="collapsed")
with c5:
    st.markdown('<div class="card"><h4>✅ Validation File</h4><p>Customer invoice journal report</p><span class="badge badge-val">Validation - Recommended</span></div>', unsafe_allow_html=True)
    trans_file = st.file_uploader("trans", type=["xlsx", "xls", "csv"], key="f5", label_visibility="collapsed")

st.markdown("---")
s1, s2 = st.columns([2, 3])
with s1:
    st.markdown("#### Generation Settings ⚙️")
    inv_date = st.date_input("Invoice Date (written on every row)", value=datetime.now().date())
    keep_mice = st.text_input("Keep ' MICE' in the name for (comma separated keywords)", value="AMOUN")
with s2:
    st.markdown("#### Step 1")
    st.caption("Upload the files, then press the button to read them and list the invoices. "
               "Step 2 lets you choose which invoices go to the template.")
    prep_btn = st.button("🔍 Read files & list invoices", use_container_width=True, type="primary")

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
    ts = pd.Timestamp(inv_date)
    df = build_rows(eg, build_ap_lookup(ap), build_master_lookup(master), ts, ar_set, en_map, keywords)
    summ = invoice_summary(df)

    if trans_file is not None:
        try:
            jr = read_validation(trans_file)
            jr = jr.assign(Invoice=jr["Invoice"].astype(str).str.strip())
            jr["journal"] = pd.to_numeric(jr["Invoice amount, currency"], errors="coerce").abs()
            summ = summ.merge(jr[["Invoice", "journal"]], left_on="مسلسل الفاتورة", right_on="Invoice", how="left").drop(columns="Invoice")
            summ["diff"] = (summ["total"] - summ["journal"]).round(2)
            summ["check"] = summ.apply(lambda r: "⚠️ not in journal" if pd.isna(r["journal"])
                                       else ("✅" if abs(r["diff"]) < 1 else "❌"), axis=1)
        except Exception as e:  # noqa: BLE001
            st.warning(f"Validation file could not be used: {e}")
    summ.insert(0, "اختيار", summ["type"] == "فاتورة")
    st.session_state["df"] = df
    st.session_state["summ"] = summ
    st.session_state["tpl_bytes"] = template_file.getvalue()
    st.session_state["ed_ver"] = st.session_state.get("ed_ver", 0) + 1

# ------------------------------------------------------------------ step 2
if "summ" in st.session_state:
    df = st.session_state["df"]
    summ = st.session_state["summ"]
    st.markdown("### Step 2 - Choose invoices")
    st.caption("Credit notes (إشعار دائن) are unchecked by default - refunds are still being worked out.")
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
        st.download_button("⬇️ Download Output", data=xbytes,
                           file_name=f"Daily_Sales_{date_txt}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           use_container_width=True)
    else:
        st.info("Select at least one invoice.")

st.markdown('<div style="text-align:center;color:#64748B;font-size:11px;margin-top:20px;">Developed by Mahmoud Amin • v19</div>', unsafe_allow_html=True)
