import html
import io
from datetime import datetime

import pandas as pd
import streamlit as st

from core import (BANK_COLS, DEFAULT_BANK, add_bank_columns, build_ap_lookup, build_master_lookup, build_rows,
                  invoice_summary, read_any, read_countries, read_validation, review_credit_notes, write_template)

st.set_page_config(page_title="Daily Sales E-invoice", page_icon="🧾", layout="wide")

# ====================================================================== texts
LANGS = {"English": "en", "عربي": "ar"}
T = {
    "en": {
        "title": "Daily Sales", "sub": "ETA portal report · v23", "files": "FILES", "settings": "SETTINGS",
        "f_eg": "EG sales (csv / xlsx)", "f_ap": "All Processed Transactions", "f_ms": "Masterdata",
        "f_tp": "Empty template (xlsx)", "f_jr": "Invoice journal (recommended)",
        "date": "Invoice date (written on every row)", "mice": "Keep ' MICE' in the name for (comma separated)",
        "read": "Read files & list invoices", "lang": "Language", "theme": "Theme", "dark": "Dark", "light": "Light",
        "bank": "Bank details on invoices", "bank_on": "Add bank details to these clients' lines", "bank_cl": "Clients (comma separated)",
        "b_name": "Bank name", "b_acc": "Account no.", "b_swift": "SWIFT", "b_iban": "IBAN", "b_addr": "Bank address", "b_terms": "Payment terms",
        "b_note": "Bank details added to {n} lines.",
        "steps": ["Upload files", "Refund check", "Choose invoices", "Download"],
        "intro": "Upload the files above, then press “Read files & list invoices”. Refunds are checked against the journal and the wrong ones are fixed.",
        "s_loaded": "Invoices loaded", "s_match": "Matched with journal", "s_corr": "Corrected refunds", "s_review": "Needs review",
        "refund": "REFUND CHECK", "r_ok": "All refunds match the journal.",
        "r_corr": "{inv} — calculation error fixed: system {sys:,.2f}, correct {jt:,.2f} (difference {d:,.2f}). Lines {lb} → {la}.",
        "r_vat": "{inv} — VAT differs: system {sv:,.2f}, journal {jv:,.2f}. Review manually.",
        "r_tot": "{inv} — total differs (system {sys:,.2f}, journal {jt:,.2f}) and could not be fixed automatically.",
        "r_nj": "{inv} — not found in the journal file, cannot be verified.",
        "r_tbl": "Refund review table", "r_dl": "Download refund review",
        "step2": "Choose invoices", "cap2": "Refunds that match the journal (or were corrected) are selected by default. The others are unchecked - review them first.",
        "all": "Select all", "none": "Clear", "only": "Invoices only", "export": "Export?",
        "c_inv": "Invoice", "c_client": "Client", "c_type": "Type", "c_cur": "Cur.", "c_lines": "Lines", "c_net": "Net",
        "c_tax": "VAT", "c_total": "Total", "c_j": "Journal", "c_diff": "Diff", "c_check": "Check", "c_refund": "Refund",
        "m_sel": "Invoices selected", "m_lines": "Total lines", "m_vat": "Lines with VAT 14", "m_ms": "Missing in Masterdata",
        "download": "Download Output", "pick": "Select at least one invoice.", "selected": "invoices selected",
        "t_inv": "Invoice", "t_cn": "Credit note", "e_files": "Upload Sales EG + All Processed + Masterdata + Empty Template",
        "p_inv": "Invoice", "p_type": "Type", "p_name": "Name", "p_tax": "Tax ID", "p_po": "PO", "p_req": "Requester", "p_price": "Price", "p_cur": "Cur.", "p_vat": "VAT %",
        "st": {"Matched": "Matched", "Corrected": "Corrected", "VAT differs": "VAT differs", "Not in journal": "Not in journal"},
        "chk": {"OK": "OK", "diff": "Diff", "not in journal": "Not in journal"},
    },
    "ar": {
        "title": "التقرير اليومي", "sub": "تقرير بوابة الضرائب · v23", "files": "الملفات", "settings": "الإعدادات",
        "f_eg": "ملف المبيعات EG (csv / xlsx)", "f_ap": "ملف All Processed", "f_ms": "ملف Masterdata",
        "f_tp": "القالب الفاضي (xlsx)", "f_jr": "دفتر الفواتير Journal (موصى به)",
        "date": "تاريخ الفاتورة (بيتكتب في كل الصفوف)", "mice": "أسماء تفضل بكلمة MICE (مفصولة بفاصلة)",
        "read": "قراءة الملفات وعرض الفواتير", "lang": "اللغة", "theme": "المظهر", "dark": "داكن", "light": "فاتح",
        "bank": "بيانات البنك على الفواتير", "bank_on": "إضافة بيانات البنك لسطور العملاء دول", "bank_cl": "العملاء (مفصولين بفاصلة)",
        "b_name": "اسم البنك", "b_acc": "رقم الحساب", "b_swift": "سويفت كود", "b_iban": "الايبان", "b_addr": "العنوان", "b_terms": "شروط الدفع",
        "b_note": "اتضافت بيانات البنك على {n} سطر.",
        "steps": ["رفع الملفات", "مراجعة المرتجعات", "اختيار الفواتير", "التحميل"],
        "intro": "ارفع الملفات من فوق وبعدها اضغط «قراءة الملفات وعرض الفواتير». المرتجعات بتتراجع على الجورنال والغلط منها بيتصلح.",
        "s_loaded": "فواتير محمّلة", "s_match": "مطابقة للجورنال", "s_corr": "مرتجعات اتصلحت", "s_review": "محتاجة مراجعة",
        "refund": "مراجعة المرتجعات", "r_ok": "كل المرتجعات مطابقة للجورنال.",
        "r_corr": "{inv} — كان فيه غلط في الحسبة واتصلح: النظام حسب {sys:,.2f} والصح {jt:,.2f} (الفرق {d:,.2f}). السطور {lb} ← {la}.",
        "r_vat": "{inv} — الضريبة مختلفة: النظام {sv:,.2f} والجورنال {jv:,.2f}. راجعه يدويًا.",
        "r_tot": "{inv} — الإجمالي مختلف (النظام {sys:,.2f} والجورنال {jt:,.2f}) ومقدرتش أصلحه تلقائيًا.",
        "r_nj": "{inv} — مش موجود في ملف الجورنال، مش متراجع.",
        "r_tbl": "جدول مراجعة المرتجعات", "r_dl": "تحميل مراجعة المرتجعات",
        "step2": "اختيار الفواتير", "cap2": "المرتجعات المطابقة للجورنال (أو اللي اتصلحت) متعلّمة تلقائيًا. الباقي مش متعلّم - راجعه الأول.",
        "all": "تحديد الكل", "none": "مسح", "only": "الفواتير فقط", "export": "تصدير؟",
        "c_inv": "الفاتورة", "c_client": "العميل", "c_type": "النوع", "c_cur": "العملة", "c_lines": "السطور", "c_net": "الصافي",
        "c_tax": "الضريبة", "c_total": "الإجمالي", "c_j": "الجورنال", "c_diff": "الفرق", "c_check": "الفحص", "c_refund": "المرتجع",
        "m_sel": "فواتير مختارة", "m_lines": "إجمالي السطور", "m_vat": "سطور بضريبة 14", "m_ms": "ناقصة في Masterdata",
        "download": "تحميل الملف النهائي", "pick": "اختار فاتورة واحدة على الأقل.", "selected": "فاتورة مختارة",
        "t_inv": "فاتورة", "t_cn": "إشعار دائن", "e_files": "ارفع ملف المبيعات EG + All Processed + Masterdata + القالب الفاضي",
        "p_inv": "الفاتورة", "p_type": "النوع", "p_name": "الاسم", "p_tax": "رقم ت.ض", "p_po": "أمر الشراء", "p_req": "الطالب", "p_price": "السعر", "p_cur": "العملة", "p_vat": "الضريبة %",
        "st": {"Matched": "مطابق", "Corrected": "تم التصحيح", "VAT differs": "الضريبة مختلفة", "Not in journal": "مش في الجورنال"},
        "chk": {"OK": "تمام", "diff": "فرق", "not in journal": "مش في الجورنال"},
    },
}
PALETTES = {
    "dark": dict(bg="#0B0B0C", panel="#171412", panel2="#100E0C", border="#2B2520", text="#F5F1EC", muted="#A39A90",
                 acc="#F97316", acc2="#FB923C", acc_t="#1A0E05", ok="#4ADE80", ok_bg="#14301D", warn="#FBBF24",
                 warn_bg="#3A2A0A", err="#F87171", err_bg="#3E1818", field="#0F0D0B", flt="",
                 o1="#C2410C", o2="#7C2D12", oa=".35"),
    "light": dict(bg="#FAF7F2", panel="#FFFFFF", panel2="#FDFBF8", border="#EADFD2", text="#1C1612", muted="#7B6C5E",
                  acc="#EA580C", acc2="#F97316", acc_t="#FFFFFF", ok="#15803D", ok_bg="#DCFCE7", warn="#B45309",
                  warn_bg="#FEF3C7", err="#B91C1C", err_bg="#FEE2E2", field="#FFFFFF", flt="invert(1) hue-rotate(180deg)",
                  o1="#FDBA74", o2="#FED7AA", oa=".5"),
}

lang = LANGS.get(st.session_state.get("lang_sel", "English"), "en")
theme = st.session_state.get("theme_sel", "dark")
if theme not in PALETTES:
    theme = "dark"
tx, P = T[lang], PALETTES[theme]
RTL = lang == "ar"

st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&family=Cairo:wght@400;600;700;800&display=swap');
:root {{ --bg:{P['bg']}; --panel:{P['panel']}; --panel2:{P['panel2']}; --border:{P['border']}; --text:{P['text']}; --muted:{P['muted']};
  --acc:{P['acc']}; --acc2:{P['acc2']}; --acc-t:{P['acc_t']}; --ok:{P['ok']}; --ok-bg:{P['ok_bg']}; --warn:{P['warn']};
  --warn-bg:{P['warn_bg']}; --err:{P['err']}; --err-bg:{P['err_bg']}; --field:{P['field']}; }}
html, body, .stApp {{ background:var(--bg) !important; color:var(--text) !important;
  font-family:{"'Cairo'" if RTL else "'Inter'"}, system-ui, sans-serif !important; }}
[data-testid="stAppViewContainer"], [data-testid="stMain"], header[data-testid="stHeader"] {{ background:transparent !important; }}
section[data-testid="stSidebar"] {{ display:none; }}
.block-container {{ position:relative; z-index:2; max-width:1320px; padding-top:3.9rem; direction:{"rtl" if RTL else "ltr"}; text-align:{"right" if RTL else "left"}; }}
.bgw {{ position:fixed; inset:0; z-index:0; overflow:hidden; pointer-events:none; }}
.orb {{ position:absolute; border-radius:50%; filter:blur(110px); opacity:{P['oa']}; }}
.oA {{ width:520px; height:520px; background:{P['o1']}; right:-140px; top:-160px; animation:mA 26s ease-in-out infinite alternate; }}
.oB {{ width:420px; height:420px; background:{P['o2']}; left:-120px; bottom:-140px; animation:mB 30s ease-in-out infinite alternate; }}
@keyframes mA {{ to {{ transform:translate(-200px,140px); }} }} @keyframes mB {{ to {{ transform:translate(260px,-120px); }} }}
@media (prefers-reduced-motion: reduce) {{ .orb {{ animation:none !important; }} }}
/* ---- text colours (explicit, so nothing is ever white-on-white) ---- */
.stApp [data-testid="stMarkdownContainer"] *, .stApp [data-testid="stWidgetLabel"] *, .stApp label *,
.stApp h1, .stApp h2, .stApp h3, .stApp h4 {{ color:var(--text); }}
.stApp [data-testid="stCaptionContainer"] * {{ color:var(--muted); }}
.stApp input, .stApp textarea {{ color:var(--text) !important; -webkit-text-fill-color:var(--text) !important; background:var(--field) !important; caret-color:var(--text); }}
.stApp input::placeholder {{ color:var(--muted) !important; -webkit-text-fill-color:var(--muted) !important; }}
div[data-baseweb="input"], div[data-baseweb="base-input"], div[data-baseweb="textarea"], div[data-baseweb="select"] > div {{
  background:var(--field) !important; border-color:var(--border) !important; border-radius:9px !important; color:var(--text) !important; }}
div[data-baseweb="input"] svg, .stDateInput svg {{ fill:var(--muted) !important; color:var(--muted) !important; }}
div[data-baseweb="popover"] > div, div[data-baseweb="calendar"], ul[role="listbox"] {{ background:var(--panel) !important; color:var(--text) !important; }}
div[data-baseweb="calendar"] * {{ color:var(--text) !important; }}
[data-testid="stFileUploaderDropzone"] {{ background:var(--panel2) !important; border:1px dashed var(--border) !important; border-radius:12px !important; padding:10px !important; }}
[data-testid="stFileUploaderDropzone"] *, [data-testid="stFileUploaderDropzoneInstructions"] * {{ color:var(--muted) !important; font-size:11px !important; }}
[data-testid="stFileUploader"] section button {{ background:var(--panel) !important; border:1px solid var(--border) !important; border-radius:8px !important; }}
[data-testid="stFileUploader"] section button * {{ color:var(--text) !important; }}
[data-testid="stFileUploaderFile"] {{ background:var(--field) !important; border:1px solid var(--border); border-radius:9px; padding:4px 8px; }}
[data-testid="stFileUploaderFile"] *, [data-testid="stFileUploaderFileName"] {{ color:var(--text) !important; background:transparent !important; }}
[data-testid="stFileUploaderFile"] small, [data-testid="stFileUploaderFile"] [data-testid="stFileUploaderFileData"] div:nth-child(2) {{ color:var(--muted) !important; }}
[data-testid="stFileUploaderFile"] svg {{ color:var(--muted) !important; fill:var(--muted) !important; }}
[data-testid="stFileChip"] {{ background:var(--field) !important; border:1px solid var(--border) !important; border-radius:9px !important; }}
[data-testid="stFileChip"] * {{ color:var(--text) !important; background:transparent !important; }}
[data-testid="stFileChip"] svg {{ fill:var(--muted) !important; color:var(--muted) !important; }}
[data-testid="stFileChipName"] + div {{ color:var(--muted) !important; }}
[data-testid="stFileUploader"] section [data-testid="stBaseButton-borderlessIcon"], [data-testid="stFileUploader"] section button[kind="borderlessIcon"] {{ background:transparent !important; border:0 !important; }}
[data-testid="stDateInputField"], [data-testid="stDateInputField"] * {{ background:var(--field) !important; color:var(--text) !important; }}
[data-testid="stDateInputField"] {{ border:1px solid var(--border) !important; border-radius:9px !important; }}
[data-testid="stExpander"] {{ background:var(--panel); border:1px solid var(--border); border-radius:12px; }}
[data-testid="stExpander"] summary * {{ color:var(--text) !important; }}
[data-baseweb="radio"][aria-checked="false"] > div:first-child {{ background-color:var(--field) !important; border:1.5px solid var(--muted) !important; }}
.stCheckbox span, .stRadio label p {{ color:var(--text) !important; }}
div.stButton > button, .stDownloadButton > button {{ background:linear-gradient(90deg,var(--acc2),var(--acc)) !important; border:0 !important; border-radius:10px !important; font-weight:800 !important; }}
div.stButton > button *, .stDownloadButton > button * {{ color:var(--acc-t) !important; font-weight:800 !important; }}
[data-testid="stDataFrame"], [data-testid="stDataEditor"] {{ filter:{P['flt'] or 'none'}; border-radius:10px; }}
hr {{ border-color:var(--border) !important; }}
/* ---- components ---- */
.panel {{ background:var(--panel); border:1px solid var(--border); border-radius:14px; padding:14px 18px; }}
.lbl {{ font-size:11px; letter-spacing:.8px; color:var(--muted) !important; font-weight:700; margin-bottom:8px; }}
.logo {{ display:flex; gap:14px; align-items:center; }}
.logo .m {{ width:46px; height:46px; border-radius:12px; background:linear-gradient(135deg,var(--acc2),var(--acc)); color:var(--acc-t) !important; font-weight:800; display:flex; align-items:center; justify-content:center; }}
.steps {{ display:flex; gap:10px; margin:12px 0 14px; }}
.step {{ flex:1; background:var(--panel); border:1px solid var(--border); border-radius:12px; padding:10px 16px; font-size:13px; font-weight:700; display:flex; gap:10px; align-items:center; color:var(--muted) !important; }}
.step.done {{ color:var(--text) !important; }} .step.done b {{ color:var(--ok) !important; }}
.step.on {{ background:linear-gradient(90deg,var(--acc2),var(--acc)); border-color:var(--acc); color:var(--acc-t) !important; }}
.step.on b {{ color:var(--acc-t) !important; }}
.chip {{ font-size:11px; font-weight:700; padding:3px 10px; border-radius:99px; display:inline-block; }}
.ok {{ background:var(--ok-bg); color:var(--ok) !important; }} .warn {{ background:var(--warn-bg); color:var(--warn) !important; }} .err {{ background:var(--err-bg); color:var(--err) !important; }}
.callout {{ border-radius:10px; padding:10px 14px; font-size:13px; margin-bottom:8px; background:var(--panel2); }}
.callout.warn {{ background:var(--warn-bg); }} .callout.err {{ background:var(--err-bg); }} .callout.ok {{ background:var(--ok-bg); }}
.callout .chip {{ margin-{"left" if RTL else "right"}:8px; background:rgba(127,127,127,.2); }}
.srow {{ display:flex; justify-content:space-between; padding:10px 0; border-bottom:1px solid var(--border); font-size:14px; }}
.srow:last-child {{ border-bottom:0; }} .srow span {{ color:var(--muted) !important; }}
.card .l {{ font-size:12px; color:var(--muted) !important; }} .card .v {{ font-size:30px; font-weight:800; line-height:1.15; margin-top:2px; }}
table.tbl {{ width:100%; border-collapse:collapse; font-size:13px; }}
table.tbl th {{ color:var(--muted) !important; font-size:11px; text-align:{"right" if RTL else "left"}; padding:8px 10px; border-bottom:1px solid var(--border); }}
table.tbl td {{ padding:8px 10px; border-bottom:1px solid var(--border); color:var(--text) !important; }}
</style>
<div class="bgw"><div class="orb oA"></div><div class="orb oB"></div></div>
""", unsafe_allow_html=True)


# ====================================================================== helpers
def esc(v):
    return html.escape("" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v))


def card(label, value, color=None):
    style = f' style="color:{color} !important"' if color else ""
    return f'<div class="panel card"><div class="l">{esc(label)}</div><div class="v"{style}>{esc(value)}</div></div>'


def callout(kind, chip, text):
    return f'<div class="callout {kind}"><span class="chip">{esc(chip)}</span>{esc(text)}</div>'


def html_table(df, headers):
    th = "".join(f"<th>{esc(h)}</th>" for h in headers)
    body = "".join("<tr>" + "".join(f"<td>{esc(v)}</td>" for v in row) + "</tr>" for row in df.itertuples(index=False))
    return f'<div class="panel" style="padding:6px 8px;overflow-x:auto"><table class="tbl"><tr>{th}</tr>{body}</table></div>'


def steps_bar(active):
    out = []
    for i, name in enumerate(tx["steps"]):
        cls = "on" if i == active else ("done" if i < active else "")
        mark = "✓" if i < active else str(i + 1)
        out.append(f'<div class="step {cls}"><b>{mark}</b>{esc(name)}</div>')
    return '<div class="steps">' + "".join(out) + "</div>"


# ====================================================================== header
h1, h2, h3 = st.columns([2.4, 1, 1])
with h1:
    st.markdown(f'<div class="logo"><div class="m">DS</div><div><div style="font-size:24px;font-weight:800">{esc(tx["title"])}</div>'
                f'<div style="font-size:12px;color:var(--muted)">{esc(tx["sub"])}</div></div></div>', unsafe_allow_html=True)
with h2:
    st.radio(tx["lang"], list(LANGS.keys()), key="lang_sel", horizontal=True, label_visibility="collapsed")
with h3:
    st.radio(tx["theme"], ["dark", "light"], key="theme_sel", horizontal=True, format_func=lambda x: tx[x],
             label_visibility="collapsed")
steps_slot = st.empty()

# ====================================================================== files + settings
fc = st.columns(5)
sales_file = fc[0].file_uploader(tx["f_eg"], type=["xlsx", "xls", "csv"], key="f1")
all_proc_file = fc[1].file_uploader(tx["f_ap"], type=["xlsx", "xls", "csv"], key="f2")
master_file = fc[2].file_uploader(tx["f_ms"], type=["xlsx", "xls", "csv"], key="f3")
template_file = fc[3].file_uploader(tx["f_tp"], type=["xlsx"], key="f4")
trans_file = fc[4].file_uploader(tx["f_jr"], type=["xlsx", "xls", "csv"], key="f5")

sc1, sc2, sc3 = st.columns([1, 1, 1.2], gap="medium")
inv_date = sc1.date_input(tx["date"], value=datetime.now().date())
keep_mice = sc2.text_input(tx["mice"], value="AMOUN")
sc3.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
prep_btn = sc3.button(tx["read"], use_container_width=True, type="primary")

with st.expander(tx["bank"]):
    use_bank = st.checkbox(tx["bank_on"], value=True)
    b0, b1, b2 = st.columns(3)
    bank_clients = b0.text_input(tx["bank_cl"], value="ALCON")
    bank_vals = {
        "اسم البنك": b1.text_input(tx["b_name"], value=DEFAULT_BANK["اسم البنك"]),
        "رقم الحساب": b2.text_input(tx["b_acc"], value=DEFAULT_BANK["رقم الحساب"]),
    }
    b3, b4, b5, b6 = st.columns(4)
    bank_vals["سويفت كود"] = b3.text_input(tx["b_swift"], value=DEFAULT_BANK["سويفت كود"])
    bank_vals["الايبان"] = b4.text_input(tx["b_iban"], value=DEFAULT_BANK["الايبان"])
    bank_vals["العنوان"] = b5.text_input(tx["b_addr"], value=DEFAULT_BANK["العنوان"])
    bank_vals["شروط الدفع"] = b6.text_input(tx["b_terms"], value=DEFAULT_BANK["شروط الدفع"])

# ====================================================================== step 1
if prep_btn:
    if not sales_file or not all_proc_file or not master_file or not template_file:
        st.error(tx["e_files"])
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
    summ["journal"], summ["diff"], summ["check"] = None, None, ""
    if jr is not None:
        jr = jr.assign(Invoice=jr["Invoice"].astype(str).str.strip())
        jr["journal"] = pd.to_numeric(jr["Invoice amount, currency"], errors="coerce").abs()
        jsum = jr.groupby("Invoice", as_index=False)["journal"].sum()
        summ = summ.drop(columns=["journal", "diff", "check"]).merge(
            jsum, left_on="مسلسل الفاتورة", right_on="Invoice", how="left").drop(columns="Invoice")
        summ["diff"] = (summ["total"] - summ["journal"]).round(2)
        summ["check"] = summ.apply(lambda r: "not in journal" if pd.isna(r["journal"])
                                   else ("OK" if abs(r["diff"]) < 1 else "diff"), axis=1)
    summ["refund"] = ""
    if review is not None and len(review):
        summ["refund"] = summ["مسلسل الفاتورة"].map(dict(zip(review["invoice"], review["status"]))).fillna("")
    summ.insert(0, "اختيار", (summ["type"] == "فاتورة") | summ["refund"].isin(["Matched", "Corrected"]))
    st.session_state.update(df=df, summ=summ, review=review, tpl_bytes=template_file.getvalue(),
                            ed_ver=st.session_state.get("ed_ver", 0) + 1)

steps_slot.markdown(steps_bar(2 if "summ" in st.session_state else 0), unsafe_allow_html=True)

# ====================================================================== results
if "summ" not in st.session_state:
    st.markdown(f'<div class="panel" style="font-size:14px;line-height:1.7">{esc(tx["intro"])}</div>', unsafe_allow_html=True)
else:
    df, summ, review = st.session_state["df"], st.session_state["summ"], st.session_state.get("review")
    has_rev = review is not None and len(review)
    bad = review[review["status"].isin(["VAT differs", "Not in journal"])] if has_rev else pd.DataFrame()
    fixed = review[review["status"] == "Corrected"] if has_rev else pd.DataFrame()
    n_match = int((summ["check"] == "OK").sum())

    main, side = st.columns([2.1, 1], gap="large")

    # ---------------------------------------------------------- side panel
    with side:
        rows = [(tx["s_loaded"], len(summ), "var(--text)"), (tx["s_match"], n_match, "var(--ok)"),
                (tx["s_corr"], len(fixed), "var(--warn)"), (tx["s_review"], len(bad), "var(--err)")]
        st.markdown('<div class="panel" style="padding:4px 18px">' + "".join(
            f'<div class="srow"><span>{esc(l)}</span><b style="color:{c} !important">{v}</b></div>' for l, v, c in rows) + "</div>",
            unsafe_allow_html=True)
        if has_rev:
            parts = []
            for _, r in fixed.iterrows():
                parts.append(callout("warn", tx["st"]["Corrected"], tx["r_corr"].format(
                    inv=r["invoice"], sys=r["system_total"], jt=r["journal_total"], d=r["difference"],
                    lb=r["lines_before"], la=r["lines_after"])))
            for _, r in bad.iterrows():
                if r["status"] == "Not in journal":
                    parts.append(callout("err", tx["st"]["Not in journal"], tx["r_nj"].format(inv=r["invoice"])))
                elif abs(float(r["system_vat"]) - float(r["journal_vat"])) > (0.5 if r["currency"] == "EGP" else 0.05):
                    parts.append(callout("err", tx["st"]["VAT differs"], tx["r_vat"].format(
                        inv=r["invoice"], sv=r["system_vat"], jv=r["journal_vat"])))
                else:
                    parts.append(callout("err", tx["st"]["VAT differs"], tx["r_tot"].format(
                        inv=r["invoice"], sys=r["system_total"], jt=r["journal_total"])))
            if not parts:
                parts.append(callout("ok", tx["st"]["Matched"], tx["r_ok"]))
            st.markdown(f'<div class="panel" style="margin-top:14px"><div class="lbl">{tx["refund"]}</div>'
                        + "".join(parts) + "</div>", unsafe_allow_html=True)
            with st.expander(tx["r_tbl"]):
                rv = review.drop(columns=["note"]).copy()
                rv["status"] = rv["status"].map(tx["st"]).fillna(rv["status"])
                st.markdown(html_table(rv.round(2), list(rv.columns)), unsafe_allow_html=True)
            rbuf = io.BytesIO()
            review.to_excel(rbuf, index=False)
            st.download_button(tx["r_dl"], data=rbuf.getvalue(), file_name="Refund_Review.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               use_container_width=True)

    # ---------------------------------------------------------- main panel
    with main:
        st.markdown(f"### {tx['step2']}")
        st.caption(tx["cap2"])
        b1, b2, b3, _ = st.columns([1, 1, 1.3, 1.2])
        if b1.button(tx["all"], use_container_width=True):
            st.session_state["summ"]["اختيار"] = True
            st.session_state["ed_ver"] += 1
            st.rerun()
        if b2.button(tx["none"], use_container_width=True):
            st.session_state["summ"]["اختيار"] = False
            st.session_state["ed_ver"] += 1
            st.rerun()
        if b3.button(tx["only"], use_container_width=True):
            st.session_state["summ"]["اختيار"] = st.session_state["summ"]["type"] == "فاتورة"
            st.session_state["ed_ver"] += 1
            st.rerun()

        disp = summ.copy()
        disp["type"] = disp["type"].map({"فاتورة": tx["t_inv"], "إشعار دائن": tx["t_cn"]}).fillna(disp["type"])
        disp["refund"] = disp["refund"].map(tx["st"]).fillna(disp["refund"])
        disp["check"] = disp["check"].map(tx["chk"]).fillna(disp["check"])
        num = lambda label: st.column_config.NumberColumn(label, format="%.2f")  # noqa: E731
        edited = st.data_editor(
            disp, hide_index=True, use_container_width=True, height=400, key=f"ed_{st.session_state['ed_ver']}",
            disabled=[c for c in disp.columns if c != "اختيار"],
            column_config={
                "اختيار": st.column_config.CheckboxColumn(tx["export"]),
                "مسلسل الفاتورة": st.column_config.TextColumn(tx["c_inv"]),
                "client": st.column_config.TextColumn(tx["c_client"]), "type": st.column_config.TextColumn(tx["c_type"]),
                "cur": st.column_config.TextColumn(tx["c_cur"]), "lines": st.column_config.NumberColumn(tx["c_lines"]),
                "net": num(tx["c_net"]), "tax": num(tx["c_tax"]), "total": num(tx["c_total"]), "journal": num(tx["c_j"]),
                "diff": num(tx["c_diff"]), "check": st.column_config.TextColumn(tx["c_check"]),
                "refund": st.column_config.TextColumn(tx["c_refund"]),
            })
        chosen = summ.loc[edited["اختيار"].values, "مسلسل الفاتورة"].tolist()
        out_df = df[df["مسلسل الفاتورة"].isin(chosen)].reset_index(drop=True)

        m1, m2, m3, m4 = st.columns(4)
        m1.markdown(card(tx["m_sel"], len(chosen)), unsafe_allow_html=True)
        m2.markdown(card(tx["m_lines"], len(out_df)), unsafe_allow_html=True)
        m3.markdown(card(tx["m_vat"], int((pd.to_numeric(out_df["الضريبة 1 - النسبة"], errors="coerce") == 14).sum())), unsafe_allow_html=True)
        miss = int(out_df.groupby("مسلسل الفاتورة")["رقم ت.ض - رقم قومى"].first().isna().sum()) if len(out_df) else 0
        m4.markdown(card(tx["m_ms"], miss, "var(--warn)"), unsafe_allow_html=True)

        bank_n = 0
        if use_bank and len(out_df):
            out_df, bank_n = add_bank_columns(out_df, [k for k in bank_clients.split(",")], bank_vals)
        if len(out_df):
            xbytes = write_template(st.session_state["tpl_bytes"], out_df)
            date_txt = pd.Timestamp(out_df["تاريخ الاصدار"].iloc[0]).strftime("%Y-%m-%d")
            prev = out_df[["مسلسل الفاتورة", "نوع الوثيقة", "الاسم", "رقم ت.ض - رقم قومى", "مرجع طلب الشراء",
                           "مرجع أمر البيع", "السعر قبل الخصم", "العملة", "الضريبة 1 - النسبة"]].head(30)
            prev = prev.assign(**{"نوع الوثيقة": prev["نوع الوثيقة"].map({"فاتورة": tx["t_inv"], "إشعار دائن": tx["t_cn"]})})
            if bank_n:
                st.caption(tx["b_note"].format(n=bank_n))
            st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)
            st.markdown(html_table(prev, [tx[k] for k in ("p_inv", "p_type", "p_name", "p_tax", "p_po", "p_req", "p_price", "p_cur", "p_vat")]),
                        unsafe_allow_html=True)
            st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)
            st.download_button(tx["download"], data=xbytes, file_name=f"Daily_Sales_{date_txt}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               use_container_width=True)
        else:
            st.info(tx["pick"])
