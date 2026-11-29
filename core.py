"""Core logic for the Daily Sales E-invoice converter (no Streamlit code here)."""
import re
import xml.etree.ElementTree as ET
import pandas as pd

OUT_COLS = [
    "مسلسل الفاتورة", "تاريخ الاصدار", "نوع الوثيقة", "مرجع طلب الشراء", "مرجع أمر البيع",
    "رقم الفاتورة المبدئية للتصدير", "المرجع", "قيمة الخصم الاضافى", "الصفة", "الاسم",
    "رقم ت.ض - رقم قومى", "الدولة", "المحافظة", "الحى", "الشارع", "رقم المبنى", "الوصف",
    "كود المنتج (EGS-GS1)", "الكود الداخلى", "وحدة القياس", "الكمية", "السعر قبل الخصم",
    "قيمة الخصم", "فرق القيمة", "العملة", "معامل تحويل العملة",
    "الضريبة 1 - التصنيف", "الضريبة 1 - التصنيف الفرعى", "الضريبة 1 - النسبة",
    "الضريبة 2 - التصنيف", "الضريبة 2 - التصنيف الفرعى", "الضريبة 2 - النسبة",
    "الضريبة 3 - التصنيف", "الضريبة 3 - التصنيف الفرعى", "الضريبة 3 - النسبة ",
    "الضريبة 4 - التصنيف", "الضريبة 4 - التصنيف الفرعى", "الضريبة 4 - النسبة ",
]

REQ_RE = re.compile(r"REQUESTER\s*:\s*(.*?)\s*(?:$|Description:)", re.S)
PO_RE = re.compile(r"PO NUMBER\s*:\s*(\S+)")
DESC_STRIP_RE = re.compile(r"[,;*\u2013]")
COUNTRY_ALIASES = {"EMIRATES": "الامارات العربية المتحدة", "UAE": "الامارات العربية المتحدة",
                   "U.A.E": "الامارات العربية المتحدة", "DUBAI": "الامارات العربية المتحدة"}


# ---------------------------------------------------------------- helpers
def s(v):
    if v is None:
        return ""
    if isinstance(v, float) and pd.isna(v):
        return ""
    t = str(v).strip()
    return "" if t.lower() in ("nan", "none", "nat") else t


def num_str(v):
    t = s(v)
    return t[:-2] if t.endswith(".0") else t


def to_num(v):
    t = num_str(v)
    if not t:
        return None
    try:
        f = float(t)
        return int(f) if f == int(f) and "e" not in t.lower() else t
    except ValueError:
        return t


def nz(v):
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    if pd.isna(f) or f == 0:
        return None
    return int(f) if f == int(f) else f


def clean_desc(t):
    t = DESC_STRIP_RE.sub("", s(t)).replace("/", "-")
    return re.sub(r"\s+", " ", t).strip()


def fix_ref(v):
    return v.replace(" / ", " - ").replace("/", " - ")


def first_join(vals):
    out = []
    for v in vals:
        v = s(v)
        if v and v not in out:
            out.append(v)
    return out


# ---------------------------------------------------------------- readers
def read_spreadsheetml(fileobj):
    """The 'All Processed Transactions' .xls is really Excel-2003 XML."""
    ns = {"ss": "urn:schemas-microsoft-com:office:spreadsheet"}
    fileobj.seek(0)
    root = ET.fromstring(fileobj.read())
    ws = root.find("ss:Worksheet", ns)
    rows = ws.find("ss:Table", ns).findall("ss:Row", ns)
    idx_attr = "{urn:schemas-microsoft-com:office:spreadsheet}Index"
    data = []
    for r in rows:
        vals, i = [], 1
        for c in r.findall("ss:Cell", ns):
            ci = c.get(idx_attr)
            if ci:
                while i < int(ci):
                    vals.append(None)
                    i += 1
            d = c.find("ss:Data", ns)
            vals.append(d.text if d is not None else None)
            i += 1
        data.append(vals)
    w = max(len(x) for x in data)
    data = [x + [None] * (w - len(x)) for x in data]
    return pd.DataFrame(data[1:], columns=data[0])


def read_any(f):
    """Read csv / xlsx / xls / SpreadsheetML as text (dtype=str)."""
    f.seek(0)
    head = f.read(200)
    f.seek(0)
    name = f.name.lower()
    if head.lstrip().startswith(b"<?xml") or head.lstrip().startswith(b"<Workbook"):
        return read_spreadsheetml(f)
    if name.endswith(".csv"):
        return pd.read_csv(f, dtype=str, keep_default_na=False)
    try:
        return pd.read_excel(f, dtype=str, engine="openpyxl")
    except Exception:
        f.seek(0)
        return pd.read_excel(f, dtype=str)


def read_validation(f):
    """Customer invoice journal report (header on row 8)."""
    f.seek(0)
    df = pd.read_excel(f, header=7)
    df = df.dropna(axis=1, how="all")
    if "Invoice" not in df.columns:
        return None
    df = df[df["Invoice"].astype(str).str.match(r"^E[A-Z]")]
    return df


# ---------------------------------------------------------------- lookups
def invoice_key(df):
    return (df["Client Code"].astype(str).str.strip()
            + df["Invoice no."].astype(str).str.replace(r"\.0$", "", regex=True).str.strip())


def build_ap_lookup(ap):
    ap = ap.copy()
    ap["_k"] = invoice_key(ap)
    look = {}
    for k, g in ap.groupby("_k"):
        po = first_join(g["PO NUM"]) if "PO NUM" in g else []
        rq = first_join(g["Requester"]) if "Requester" in g else []
        cid = first_join(g["Company ID"]) if "Company ID" in g else []
        if not cid and "Customer ID" in g:
            cid = first_join(g["Customer ID"])
        look[k] = {"po": fix_ref(po[0]) if po else "", "req": fix_ref(rq[0]) if rq else "",
                   "cid": num_str(cid[0]) if cid else ""}
    return look


def build_master_lookup(m):
    by_cid = {}
    for _, r in m.iterrows():
        c = num_str(r.get("Company id"))
        if c and c not in by_cid:
            by_cid[c] = r
    return by_cid


def read_countries(template_file):
    """Return (arabic_set, english_upper->arabic) from the template's Countries sheet."""
    import openpyxl
    template_file.seek(0)
    wb = openpyxl.load_workbook(template_file, read_only=True, data_only=True)
    ar, en = set(), {}
    if "Countries" in wb.sheetnames:
        for i, row in enumerate(wb["Countries"].iter_rows(values_only=True)):
            if i == 0 or not row or len(row) < 3:
                continue
            e, a = s(row[1]), s(row[2])
            if a:
                ar.add(a)
                if e:
                    en[e.upper()] = a
    template_file.seek(0)
    return ar, en


def resolve_country(mrow, ar_set, en_map):
    for col in ("rec_add_regioncity", "Area"):
        v = s(mrow.get(col)).replace("\xa0", " ").strip()
        if not v:
            continue
        if v in ar_set:
            return v
        if v.upper() in en_map:
            return en_map[v.upper()]
        if v.upper() in COUNTRY_ALIASES:
            return COUNTRY_ALIASES[v.upper()]
    return "مصر"


def clean_name(name, keep_mice_keywords):
    n = s(name)
    if n.upper().endswith(" MICE"):
        if not any(k and k.upper() in n.upper() for k in keep_mice_keywords):
            return n[:-5].strip()
    return n


# ---------------------------------------------------------------- main build
def build_rows(eg, ap_look, master_by_cid, issue_date, ar_set, en_map, keep_mice_keywords=("AMOUN",)):
    rows = []
    for _, r in eg.iterrows():
        k = s(r.get("internalid"))
        if not k or k.lower() == "internalid":
            continue
        desc = s(r.get("inv_description"))
        ap = ap_look.get(k, {})

        po = ap.get("po", "")
        if not po:
            m = PO_RE.search(desc)
            po = fix_ref(m.group(1)) if m else ""
        req = ap.get("req", "")
        if not req:
            m = REQ_RE.search(desc)
            req = fix_ref(m.group(1).strip()) if m else ""

        mrow = master_by_cid.get(ap.get("cid", ""))
        if mrow is not None:
            tax_id = to_num(mrow.get("VAT no. certificate"))
            country = resolve_country(mrow, ar_set, en_map)
            gov, dist = s(mrow.get("rec_add_regioncity")), s(mrow.get("Area"))
            street, bld = s(mrow.get("rec_add_street")), s(mrow.get("rec_add_buildingnumber"))
            receiver = "شركة" if country == "مصر" else "تصدير"
        else:
            tax_id = None
            country = gov = dist = street = bld = ""
            receiver = "شركة"

        cur = s(r.get("inv_unitval_currsold")) or "EGP"
        if cur.upper() == "USD":
            price, rate = nz(r.get("inv_unitval_amtsold")), nz(r.get("inv_unitval_currexcrate"))
        else:
            price, rate = nz(r.get("inv_unitval_amtegp")), None

        code = s(r.get("inv_itemcode"))
        if code.endswith("-"):
            code += "TS"

        vat = nz(r.get("inv_taxitems_rate_t1")) if s(r.get("inv_taxitems_taxtype_t1")) == "T1" else None
        row = {c: None for c in OUT_COLS}
        row.update({
            "مسلسل الفاتورة": k,
            "تاريخ الاصدار": issue_date,
            "نوع الوثيقة": "إشعار دائن" if s(r.get("documenttype")) == "C" else "فاتورة",
            "مرجع طلب الشراء": po or None,
            "مرجع أمر البيع": req or None,
            "المرجع": None,
            "الصفة": receiver,
            "الاسم": clean_name(r.get("rec_name"), keep_mice_keywords) or None,
            "رقم ت.ض - رقم قومى": tax_id,
            "الدولة": country or None, "المحافظة": gov or None, "الحى": dist or None,
            "الشارع": street or None, "رقم المبنى": bld or None,
            "الوصف": clean_desc(desc),
            "كود المنتج (EGS-GS1)": code or None, "الكود الداخلى": code or None,
            "وحدة القياس": "JOB",
            "الكمية": nz(r.get("inv_quantity")) or 1,
            "السعر قبل الخصم": price if price is not None else 0,
            "قيمة الخصم": nz(r.get("inv_discount_amount")),
            "فرق القيمة": nz(r.get("inv_valuedifference")),
            "العملة": cur,
            "معامل تحويل العملة": rate,
        })
        if vat is not None:
            row.update({"الضريبة 1 - التصنيف": "ضريبه القيمه المضافه",
                        "الضريبة 1 - التصنيف الفرعى": "سلع عامة", "الضريبة 1 - النسبة": vat})
        rows.append(row)
    return pd.DataFrame(rows, columns=OUT_COLS)


def invoice_summary(df):
    d = df.copy()
    d["_line"] = pd.to_numeric(d["السعر قبل الخصم"], errors="coerce").fillna(0) * pd.to_numeric(d["الكمية"], errors="coerce").fillna(1)
    d["_tax"] = d["_line"] * pd.to_numeric(d["الضريبة 1 - النسبة"], errors="coerce").fillna(0) / 100
    g = d.groupby("مسلسل الفاتورة", sort=False).agg(
        client=("الاسم", "first"), type=("نوع الوثيقة", "first"), cur=("العملة", "first"),
        lines=("مسلسل الفاتورة", "size"), net=("_line", "sum"), tax=("_tax", "sum"))
    g["total"] = (g["net"] + g["tax"]).round(2)
    return g.reset_index()


BANK_COLS = ["اسم البنك", "رقم الحساب", "سويفت كود", "الايبان", "العنوان", "شروط الدفع"]
DEFAULT_BANK = {"اسم البنك": "Attijariwafa bank", "رقم الحساب": "00010003165", "سويفت كود": "BCBIEGCX",
                "الايبان": "EG260034000200000000010003165", "العنوان": "cairo", "شروط الدفع": ""}
BANK_GROUP_LABEL = "بيانات البنك"


def _hkey(v):
    """Header key that ignores spaces, dashes, slashes and brackets (template versions differ)."""
    return "".join(ch for ch in str(v) if ch.isalnum()).lower() if v is not None else ""


def add_bank_columns(out_df, keywords, bank):
    """Fill the bank columns on every line of the clients whose name matches one of `keywords`."""
    kws = [k.strip() for k in keywords if k and k.strip()]
    if not kws or out_df is None or not len(out_df):
        return out_df, 0
    pat = re.compile("|".join(r"\b" + re.escape(k) + r"\b" for k in kws), re.IGNORECASE)
    mask = out_df["الاسم"].astype(str).apply(lambda n: bool(pat.search(n)))
    if not mask.any():
        return out_df, 0
    d = out_df.copy()
    for c in BANK_COLS:
        d[c] = None
        val = s(bank.get(c))
        if val:
            d.loc[mask, c] = val
    return d, int(mask.sum())


def write_template(template_bytes, out_df):
    """Fill the 'Invoices' sheet of the ETA template (header row 2, data from row 3).
    Extra bank columns (if present in out_df) are matched by header, or appended after the last column."""
    import copy
    import io
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
    ws = wb["Invoices"]
    if ws.max_row > 2:
        ws.delete_rows(3, ws.max_row - 2)
    last_col = max((c for c in range(1, ws.max_column + 1) if ws.cell(row=2, column=c).value not in (None, "")), default=38)
    norm = {_hkey(ws.cell(row=2, column=c).value): c for c in range(1, last_col + 1) if ws.cell(row=2, column=c).value}

    bank_cols = [c for c in BANK_COLS if c in out_df.columns]
    next_col = last_col + 1
    for i, c in enumerate(bank_cols):
        if _hkey(c) not in norm:
            hdr = ws.cell(row=2, column=next_col, value=c)
            src = ws.cell(row=2, column=last_col)
            if src.has_style:
                hdr.font, hdr.fill = copy.copy(src.font), copy.copy(src.fill)
                hdr.border, hdr.alignment = copy.copy(src.border), copy.copy(src.alignment)
            if i in (0, 2):
                grp = ws.cell(row=1, column=next_col, value=BANK_GROUP_LABEL)
                g_src = ws.cell(row=1, column=last_col)
                if g_src.has_style:
                    grp.font, grp.fill = copy.copy(g_src.font), copy.copy(g_src.fill)
                    grp.border, grp.alignment = copy.copy(g_src.border), copy.copy(g_src.alignment)
            norm[_hkey(c)] = next_col
            next_col += 1

    for r_idx, row in out_df.reset_index(drop=True).iterrows():
        for col in OUT_COLS + bank_cols:
            ci = norm.get(_hkey(col))
            v = row[col]
            if not ci or v is None or (isinstance(v, float) and pd.isna(v)):
                continue
            if col == "تاريخ الاصدار":
                cell = ws.cell(row=3 + r_idx, column=ci, value=pd.Timestamp(v).to_pydatetime())
                cell.number_format = "yyyy\\-mm\\-dd;@"
            else:
                cell = ws.cell(row=3 + r_idx, column=ci, value=v)
                if col in BANK_COLS:
                    cell.number_format = "@"
    for name in ws.tables:
        try:
            ws.tables[name].ref = f"A2:AC{len(out_df) + 2}"
        except Exception:  # noqa: BLE001
            pass
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------- refunds (credit notes)
def _num(series):
    return pd.to_numeric(series, errors="coerce")


def journal_totals(jr):
    """Per-invoice absolute totals from the Customer invoice journal report."""
    j = jr.copy()
    j["Invoice"] = j["Invoice"].astype(str).str.strip()
    for c in ("Sales tax", "Invoice amount, currency"):
        j[c] = pd.to_numeric(j[c], errors="coerce")
    g = j.groupby("Invoice").agg(j_total=("Invoice amount, currency", "sum"), j_vat=("Sales tax", "sum"))
    return g.abs().round(2).to_dict("index")


def review_credit_notes(df, jr):
    """Check every credit note against the journal and fix the ones whose lines are wrong.

    Returns (new_df, review_df). Statuses:
      Matched        total and VAT agree with the journal - lines untouched
      Corrected      VAT agrees but the total does not (extra non-taxable lines from the
                     system) - rebuilt from the journal total
      VAT differs    total or VAT disagree in a way we do not auto-fix - left as is
      Not in journal no journal row - cannot be verified, left as is
    """
    jt = journal_totals(jr) if jr is not None else {}
    cn = df["نوع الوثيقة"] == "إشعار دائن"
    out_parts, reviews = [], []
    for k, g in df.groupby("مسلسل الفاتورة", sort=False):
        if not cn[g.index].all():
            out_parts.append(g)
            continue
        p, q = _num(g["السعر قبل الخصم"]).fillna(0), _num(g["الكمية"]).fillna(1)
        r = _num(g["الضريبة 1 - النسبة"]).fillna(0)
        line = p * q
        vat = line * r / 100
        cur = s(g["العملة"].iloc[0]) or "EGP"
        tol_t, tol_v = (1.0, 0.5) if cur.upper() == "EGP" else (0.05, 0.05)
        calc_total, calc_vat = round((line + vat).sum(), 2), round(vat.sum(), 2)
        rec = {"invoice": k, "client": g["الاسم"].iloc[0], "currency": cur, "lines_before": len(g),
               "system_total": calc_total, "system_vat": calc_vat, "journal_total": None,
               "journal_vat": None, "difference": None, "status": "", "lines_after": len(g),
               "final_total": calc_total, "note": ""}
        j = jt.get(k)
        if j is None:
            rec.update(status="Not in journal", note="مش موجود في ملف الجورنال - مش متراجع")
            out_parts.append(g)
            reviews.append(rec)
            continue
        rec.update(journal_total=j["j_total"], journal_vat=j["j_vat"], difference=round(calc_total - j["j_total"], 2))
        total_ok = abs(calc_total - j["j_total"]) <= tol_t
        vat_ok = abs(calc_vat - j["j_vat"]) <= tol_v
        if total_ok and vat_ok:
            rec["status"] = "Matched"
            out_parts.append(g)
        elif vat_ok:
            taxable, non = g[r > 0], g[r == 0]
            taxed_total = float((line[r > 0] * (1 + r[r > 0] / 100)).sum())
            new_non = round(j["j_total"] - taxed_total, 2)
            if len(non) and new_non > 0:
                rows = []
                first = non.iloc[0].copy()
                first["السعر قبل الخصم"], first["الكمية"] = new_non, 1
                first["قيمة الخصم"] = first["فرق القيمة"] = None
                rows.append(first)
                if len(taxable):
                    t2 = taxable.copy()
                    t2["_amt"] = line[r > 0]
                    for (_, _rate), tg in t2.groupby(["كود المنتج (EGS-GS1)", "الضريبة 1 - النسبة"], sort=False):
                        row = tg.iloc[0].copy()
                        row["السعر قبل الخصم"], row["الكمية"] = round(float(tg["_amt"].sum()), 2), 1
                        row["قيمة الخصم"] = row["فرق القيمة"] = None
                        rows.append(row.drop(labels=["_amt"], errors="ignore"))
                fixed = pd.DataFrame(rows)[df.columns].reset_index(drop=True)
                fixed.index = range(len(fixed))
                out_parts.append(fixed)
                rec.update(status="Corrected", lines_after=len(fixed), final_total=j["j_total"],
                           note=f"كان فيه غلط في الحسبة: النظام حسب {calc_total:,.2f} والصح {j['j_total']:,.2f} "
                                f"(فرق {calc_total - j['j_total']:,.2f}) - اتشال سطور زيادة غير خاضعة للضريبة")
            else:
                rec.update(status="VAT differs", note="الضريبة مطابقة والإجمالي لأ، ومقدرتش أصلحه تلقائيًا")
                out_parts.append(g)
        else:
            rec.update(status="VAT differs",
                       note=f"ضريبة النظام {calc_vat:,.2f} وضريبة الجورنال {j['j_vat']:,.2f} - راجعه يدويًا")
            out_parts.append(g)
        reviews.append(rec)
    new_df = pd.concat(out_parts, ignore_index=True)[df.columns] if out_parts else df
    return new_df, pd.DataFrame(reviews)
