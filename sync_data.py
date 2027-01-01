import json
import os
import re
import sqlite3
import time
from collections import Counter, defaultdict
from datetime import datetime

import openpyxl

REPO_DIR = os.path.dirname(os.path.abspath(__file__))
BASE_DIR = os.path.dirname(REPO_DIR)
MEASURE_DIR = os.path.join(BASE_DIR, "Market")
EXCLUDE_DIR = os.path.join(BASE_DIR, "Known Products")
PATENT_DIR = os.path.join(BASE_DIR, "Patent")
SEC_APPS_DIR = os.path.join(BASE_DIR, "SEC", "Applications")
SEC_MOM_DIR = os.path.join(BASE_DIR, "SEC", "MOM")
REPORT_DB_PATH = os.path.join(REPO_DIR, ".report_cache.db")
PATENTS_JS_PATH = os.path.join(REPO_DIR, "patents.js")
SEC_APPS_JS_PATH = os.path.join(REPO_DIR, "sec_apps.js")
SEC_MOM_JS_PATH = os.path.join(REPO_DIR, "sec_mom.js")
SEARCH_JS_PATH = os.path.join(REPO_DIR, "search.js")
MOM_CACHE_PATH = os.path.join(REPO_DIR, ".mom_pdf_cache.json")

try:
    from python_calamine import CalamineWorkbook
    HAS_CALAMINE = True
except ImportError:
    HAS_CALAMINE = False


def norm_text(s):
    if s is None:
        return ""
    s = str(s).upper()
    return re.sub(r"\s+", " ", s).strip()


def tokenize_words(text):
    return set(re.findall(r"[A-Z0-9]+", text))


def parse_ym(val, max_ym="2099-12"):
    if val is None:
        return None
    try:
        iv = int(val)
        y = iv // 100
        m = iv % 100
        if 1950 <= y <= 2035 and 1 <= m <= 12:
            ym = f"{y:04d}-{m:02d}"
            if ym <= max_ym:
                return ym
    except Exception:
        pass
    return None


def fmt_ym_label(ym):
    if not ym:
        return ""
    try:
        y, m = ym.split("-")
        months = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]
        return f"{months[int(m) - 1]}'{y[-2:]}"
    except Exception:
        return ym


def parse_period_from_header(hdr_text):
    m = re.search(
        r"(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)'(\d{2})",
        str(hdr_text).upper(),
    )
    if not m:
        return ("", "")
    months = {
        "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
        "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12,
    }
    mon = months[m.group(1)]
    yr = 2000 + int(m.group(2))
    return (f"{yr:04d}-{mon:02d}-01", f"{m.group(1).title()}'{m.group(2)}")


def calc_unit_gr(cur_u, prev_u):
    if prev_u > 0:
        return round(((cur_u - prev_u) / prev_u) * 100.0, 1)
    if cur_u > 0:
        return "New"
    return None


def list_excel_files(folder):
    if not os.path.isdir(folder):
        return []
    out = []
    for f in sorted(os.listdir(folder)):
        if f.startswith("~$"):
            continue
        if f.lower().endswith((".xlsx", ".xlsm")):
            out.append(os.path.join(folder, f))
    return out


def find_measure_files(measure_dir):
    ims_path = os.path.join(measure_dir, "IMS Total.xlsx")
    ni_path = os.path.join(measure_dir, "NI 300.xlsx")
    tracker_path = os.path.join(measure_dir, "Tracker.xlsx")

    excel_files = list_excel_files(measure_dir)
    for path in excel_files:
        if os.path.exists(ims_path) and os.path.exists(ni_path) and os.path.exists(tracker_path):
            break
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            names = set(wb.sheetnames)
            wb.close()
            if not os.path.exists(ims_path) and "DATA QRY" in names:
                ims_path = path
            if not os.path.exists(ni_path) and "NI Top 300 Brands" in names:
                ni_path = path
            if not os.path.exists(tracker_path) and "IMS_Master" in names:
                tracker_path = path
        except Exception:
            continue

    return ims_path, ni_path, tracker_path


def num_val(v):
    return float(v) if isinstance(v, (int, float)) else 0.0


def _emit(progress_cb, msg, pct):
    if not progress_cb:
        return
    try:
        progress_cb(msg, pct)
    except TypeError:
        progress_cb(msg)


def scan_ims_total(ims_path, progress_cb=None):
    if not os.path.exists(ims_path):
        raise FileNotFoundError(f"IMS Total file not found: {ims_path}")

    _emit(progress_cb, f"Opening {os.path.basename(ims_path)}...", 4)

    est_rows = 115000
    if HAS_CALAMINE:
        wb = CalamineWorkbook.from_path(ims_path)
        all_rows = wb.get_sheet_by_name("DATA QRY").to_python()
        est_rows = max(1, len(all_rows) - 1)
        rows_iter = iter(all_rows)
        headers = next(rows_iter)
    else:
        wb = openpyxl.load_workbook(ims_path, read_only=True, data_only=True)
        ws = wb["DATA QRY"]
        if ws.max_row and ws.max_row > 100:
            est_rows = ws.max_row - 1
        rows_iter = ws.iter_rows(values_only=True)
        headers = list(next(rows_iter))

    _emit(progress_cb, f"Scanning {os.path.basename(ims_path)} (0%)...", 6)

    col_idx = {str(h).strip().upper(): i for i, h in enumerate(headers) if h is not None}
    i_mol = col_idx["MOLECULES"]
    i_comp = col_idx["COMPANY"]
    i_brand = col_idx.get("BRANDS", col_idx.get("BRD"))
    i_pack = col_idx.get("PACKS")
    i_pck_lnch = col_idx["PCK-LNCH"]
    i_brd_lnch = col_idx["BRD-LNCH"]

    # Sort all VAL MAT, UNT MAT, VAL MTH, UNT MTH columns chronologically
    def sorted_period_cols(prefix):
        cols = [
            (i, str(h).strip(), *parse_period_from_header(str(h).strip()))
            for i, h in enumerate(headers)
            if h and str(h).strip().upper().startswith(prefix)
        ]
        cols = [c for c in cols if c[2]]
        cols.sort(key=lambda x: x[2])
        return cols

    val_mat_cols = sorted_period_cols("VAL MAT ")
    unt_mat_cols = sorted_period_cols("UNT MAT ")
    val_mth_cols = sorted_period_cols("VAL MTH ")
    unt_mth_cols = sorted_period_cols("UNT MTH ")

    i_mat_cur, _, latest_period_iso, latest_period_lbl = val_mat_cols[-1]
    i_mat_prev = val_mat_cols[-2][0]
    i_umat_cur = unt_mat_cols[-1][0]
    i_umat_prev = unt_mat_cols[-2][0]

    # Last 4 months (M-3, M-2, M-1, M0) and same 4 months last year (M-15, M-14, M-13, M-12)
    m_cur_val = [c[0] for c in val_mth_cols[-4:]]
    m_cur_lbl = [c[3] for c in val_mth_cols[-4:]]
    m_cur_unt = [c[0] for c in unt_mth_cols[-4:]]
    m_prev_unt = [c[0] for c in unt_mth_cols[-16:-12]] if len(unt_mth_cols) >= 16 else [None] * 4
    i_mth_prev_val = val_mth_cols[-13][0] if len(val_mth_cols) >= 13 else None

    # Last 25 monthly value columns for 24-month positive MoM trend calculation
    trend_val_cols = [c[0] for c in val_mth_cols[-25:]]

    report_meta = {
        "periodDate": latest_period_iso,
        "periodLabel": latest_period_lbl,
        "mLabels": m_cur_lbl,  # [M-3, M-2, M-1, Latest]
    }

    mol_agg = defaultdict(
        lambda: {
            "matCur": 0.0,
            "matPrev": 0.0,
            "mthCur": 0.0,
            "mthPrev": 0.0,
            "firstDol": None,
            "trendVals": [0.0] * len(trend_val_cols),
            "comps": defaultdict(
                lambda: {
                    "matCur": 0.0,
                    "matPrev": 0.0,
                    "mthCur": 0.0,
                    "skuCount": 0,
                    "firstDol": None,
                }
            ),
            "packs": [],
        }
    )

    row_idx = 0
    for r in rows_iter:
        row_idx += 1
        if row_idx % 5000 == 0:
            frac = min(1.0, row_idx / float(est_rows))
            pct = int(6 + frac * 52)
            _emit(progress_cb, f"Scanning IMS Total.xlsx ({row_idx:,} rows)...", pct)
        mol = r[i_mol]
        if not mol:
            continue
        mol = str(mol).strip()
        comp = str(r[i_comp]).strip() if r[i_comp] else "UNKNOWN"
        brand = str(r[i_brand]).strip() if (i_brand is not None and r[i_brand]) else ""
        pack = str(r[i_pack]).strip() if (i_pack is not None and r[i_pack]) else ""

        mat_cur = num_val(r[i_mat_cur])
        mat_prev = num_val(r[i_mat_prev])
        mth_cur = num_val(r[m_cur_val[3]])
        mth_prev = num_val(r[i_mth_prev_val]) if i_mth_prev_val is not None else 0.0

        ym_brd = parse_ym(r[i_brd_lnch], latest_period_iso[:7])
        ym_pck = parse_ym(r[i_pck_lnch], latest_period_iso[:7])
        row_dol = min([x for x in (ym_brd, ym_pck) if x], default=None)

        ma = mol_agg[mol]
        if row_dol and (ma["firstDol"] is None or row_dol < ma["firstDol"]):
            ma["firstDol"] = row_dol

        if mat_cur == 0.0 and mat_prev == 0.0 and mth_cur == 0.0:
            continue

        ma["matCur"] += mat_cur
        ma["matPrev"] += mat_prev
        ma["mthCur"] += mth_cur
        ma["mthPrev"] += mth_prev

        tv = ma["trendVals"]
        for ti, ci in enumerate(trend_val_cols):
            v = r[ci]
            if isinstance(v, (int, float)) and v:
                tv[ti] += float(v)

        ca = ma["comps"][comp]
        ca["matCur"] += mat_cur
        ca["matPrev"] += mat_prev
        ca["mthCur"] += mth_cur
        if mat_cur > 0:
            ca["skuCount"] += 1
            if row_dol and (ca["firstDol"] is None or row_dol < ca["firstDol"]):
                ca["firstDol"] = row_dol

            # Store pack-level metrics for the Email Report cache
            u_m = [num_val(r[ci]) * 1000.0 for ci in m_cur_unt]
            u_m_prev = [num_val(r[ci]) * 1000.0 if ci is not None else 0.0 for ci in m_prev_unt]
            v_m = [num_val(r[ci]) for ci in m_cur_val]
            u_mat = num_val(r[i_umat_cur]) * 1000.0
            u_mat_prev = num_val(r[i_umat_prev]) * 1000.0
            ma["packs"].append(
                (
                    brand,
                    pack,
                    comp,
                    ym_pck or ym_brd,
                    ym_brd or ym_pck,
                    u_m,
                    u_m_prev,
                    v_m,
                    u_mat,
                    u_mat_prev,
                    mat_cur,
                )
            )

    if not HAS_CALAMINE:
        wb.close()

    _emit(progress_cb, "Building SQLite Email Report cache...", 60)

    # Write SQLite report cache atomically
    tmp_db = REPORT_DB_PATH + ".tmp"
    if os.path.exists(tmp_db):
        os.remove(tmp_db)
    conn = sqlite3.connect(tmp_db)
    cur = conn.cursor()
    cur.execute("CREATE TABLE meta (k TEXT PRIMARY KEY, v TEXT)")
    cur.execute("CREATE TABLE mol_reports (molecule TEXT PRIMARY KEY, payload TEXT)")
    cur.execute("INSERT INTO meta (k, v) VALUES (?, ?)", ("report_meta", json.dumps(report_meta)))

    data = []
    report_batch = []

    for mol, ma in mol_agg.items():
        if ma["matCur"] <= 0:
            continue
        mat_cr = round(ma["matCur"], 2)
        mth_cr = round(ma["mthCur"], 2)
        gr = (
            round(((ma["matCur"] - ma["matPrev"]) / ma["matPrev"]) * 100.0, 1)
            if ma["matPrev"] > 0
            else None
        )
        mth_yoy = (
            round(((ma["mthCur"] - ma["mthPrev"]) / ma["mthPrev"]) * 100.0, 1)
            if ma["mthPrev"] > 0
            else None
        )

        # Positive MoM growth count over last 24 months
        tv = ma["trendVals"]
        pos_months = 0
        total_months = max(0, len(tv) - 1)
        for idx in range(1, len(tv)):
            if tv[idx] > tv[idx - 1]:
                pos_months += 1

        details = []
        for c_name, ca in ma["comps"].items():
            if ca["matCur"] <= 0:
                continue
            c_mat = round(ca["matCur"], 2)
            c_mth = round(ca["mthCur"], 2)
            share = round((ca["matCur"] / ma["matCur"]) * 100.0, 1) if ma["matCur"] > 0 else 0.0
            c_gr = (
                round(((ca["matCur"] - ca["matPrev"]) / ca["matPrev"]) * 100.0, 1)
                if ca["matPrev"] > 0
                else None
            )
            details.append(
                {
                    "company": c_name,
                    "skuCount": ca["skuCount"],
                    "matValCr": c_mat,
                    "monthValCr": c_mth,
                    "sharePct": share,
                    "growth": c_gr,
                    "firstDol": ca["firstDol"],
                }
            )
        details.sort(key=lambda x: (-x["matValCr"], x["company"]))
        data.append(
            {
                "molecule": mol,
                "matValCr": mat_cr,
                "monthValCr": mth_cr,
                "growth": gr,
                "firstDol": ma["firstDol"],
                "companyDetails": details,
            }
        )

        # Build brand + pack report payload
        brands_map = defaultdict(
            lambda: {
                "company": "",
                "dol": None,
                "u_m": [0.0, 0.0, 0.0, 0.0],
                "u_m_prev": [0.0, 0.0, 0.0, 0.0],
                "v_m": [0.0, 0.0, 0.0, 0.0],
                "u_mat": 0.0,
                "u_mat_prev": 0.0,
                "v_mat": 0.0,
                "packs": [],
            }
        )
        tot_u_m = [0.0, 0.0, 0.0, 0.0]
        tot_u_m_prev = [0.0, 0.0, 0.0, 0.0]
        tot_v_m = [0.0, 0.0, 0.0, 0.0]
        tot_u_mat = 0.0
        tot_u_mat_prev = 0.0
        tot_v_mat = 0.0

        for (brand, pack, comp, p_dol, b_dol, u_m, u_m_prev, v_m, u_mat, u_mat_prev, v_mat) in ma["packs"]:
            bkey = (brand or pack, comp)
            bm = brands_map[bkey]
            bm["company"] = comp
            if b_dol and (bm["dol"] is None or b_dol < bm["dol"]):
                bm["dol"] = b_dol
            for k in range(4):
                bm["u_m"][k] += u_m[k]
                bm["u_m_prev"][k] += u_m_prev[k]
                bm["v_m"][k] += v_m[k]
                tot_u_m[k] += u_m[k]
                tot_u_m_prev[k] += u_m_prev[k]
                tot_v_m[k] += v_m[k]
            bm["u_mat"] += u_mat
            bm["u_mat_prev"] += u_mat_prev
            bm["v_mat"] += v_mat
            tot_u_mat += u_mat
            tot_u_mat_prev += u_mat_prev
            tot_v_mat += v_mat

            bm["packs"].append(
                {
                    "pack": pack,
                    "company": comp,
                    "dol": fmt_ym_label(p_dol),
                    "m": [[round(u_m[k]), round(v_m[k], 2), calc_unit_gr(u_m[k], u_m_prev[k])] for k in range(4)],
                    "mat": [round(u_mat), round(v_mat, 2), calc_unit_gr(u_mat, u_mat_prev)],
                    "_sort": v_mat,
                }
            )

        brands_list = []
        for (bname, _), bm in brands_map.items():
            bm["packs"].sort(key=lambda x: -x["_sort"])
            for p in bm["packs"]:
                p.pop("_sort", None)
            brands_list.append(
                {
                    "brand": bname,
                    "company": bm["company"],
                    "dol": fmt_ym_label(bm["dol"]),
                    "packCount": len(bm["packs"]),
                    "m": [
                        [round(bm["u_m"][k]), round(bm["v_m"][k], 2), calc_unit_gr(bm["u_m"][k], bm["u_m_prev"][k])]
                        for k in range(4)
                    ],
                    "mat": [round(bm["u_mat"]), round(bm["v_mat"], 2), calc_unit_gr(bm["u_mat"], bm["u_mat_prev"])],
                    "packs": bm["packs"],
                    "_sort": bm["v_mat"],
                }
            )
        brands_list.sort(key=lambda x: -x["_sort"])
        for b in brands_list:
            b.pop("_sort", None)

        rep_obj = {
            "molecule": mol,
            "periodLabel": latest_period_lbl,
            "mLabels": m_cur_lbl,
            "positiveMonths": pos_months,
            "totalMonths": total_months,
            "companyCount": len(details),
            "latestMonthValCr": mth_cr,
            "latestMonthYoY": mth_yoy,
            "latestMatValCr": mat_cr,
            "latestMatGrowth": gr,
            "totals": {
                "m": [
                    [round(tot_u_m[k]), round(tot_v_m[k], 2), calc_unit_gr(tot_u_m[k], tot_u_m_prev[k])]
                    for k in range(4)
                ],
                "mat": [round(tot_u_mat), round(tot_v_mat, 2), calc_unit_gr(tot_u_mat, tot_u_mat_prev)],
            },
            "brands": brands_list,
        }
        report_batch.append((mol, json.dumps(rep_obj, separators=(",", ":"))))

    cur.executemany("INSERT INTO mol_reports (molecule, payload) VALUES (?, ?)", report_batch)
    conn.commit()
    conn.close()
    os.replace(tmp_db, REPORT_DB_PATH)
    _emit(progress_cb, "Email Report cache ready.", 72)

    data.sort(key=lambda x: (-x["matValCr"], x["molecule"]))
    return latest_period_iso, data


def scan_ni_molecules(ni_path):
    ni_mols = set()
    if not os.path.exists(ni_path):
        return ni_mols
    wb = openpyxl.load_workbook(ni_path, read_only=True, data_only=True)
    if "NI Top 300 Brands" in wb.sheetnames:
        ws = wb["NI Top 300 Brands"]
        rows = list(ws.iter_rows(values_only=True))
        mol_col = 5
        brand_col = 1
        start_r = 3
        for idx, r in enumerate(rows[:6]):
            upper = [str(x).strip().upper() if x else "" for x in r]
            if "MOLECULES" in upper:
                mol_col = upper.index("MOLECULES")
                if "BRANDS" in upper:
                    brand_col = upper.index("BRANDS")
                start_r = idx + 1
                break
        for r in rows[start_r:]:
            if len(r) <= max(mol_col, brand_col):
                continue
            brand = r[brand_col]
            mol = r[mol_col]
            if mol and brand and str(brand).strip().upper() != "TOTAL":
                ni_mols.add(str(mol).strip().upper())
    wb.close()
    return ni_mols


def scan_tracker_molecules(tracker_path):
    tr_mols = set()
    if not os.path.exists(tracker_path):
        return tr_mols
    wb = openpyxl.load_workbook(tracker_path, read_only=True, data_only=True)
    if "IMS_Master" in wb.sheetnames:
        ws = wb["IMS_Master"]
        rows = list(ws.iter_rows(values_only=True))
        mol_col = 5
        if rows:
            upper = [str(x).strip().upper() if x else "" for x in rows[0]]
            for i, h in enumerate(upper):
                if "MOLECULE" in h:
                    mol_col = i
                    break
        for r in rows[1:]:
            if len(r) > mol_col and r[mol_col]:
                tr_mols.add(str(r[mol_col]).strip().upper())
    wb.close()
    return tr_mols


HEADER_KEYWORDS = (
    "MOLECULE",
    "COMPOSITION",
    "GENERIC",
    "INGREDIENT",
    "FORMULATION",
    "PRODUCT NAME",
    "DRUG",
    "API",
)
SKIP_SHEETS = {
    "SUMMARY", "FIND PIF", "FIND BRAND", "NAMES", "BACKUP NAMES",
    "PIVOT", "NPD-TRACKER", "DEVELOPMENT COST AND DCGI REGIS",
}


def extract_exclude_records_from_file(path):
    fname = os.path.basename(path)
    records = []
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)

    if fname == "Ajanta.xlsx" and "Product Parsing Master" in wb.sheetnames:
        ws = wb["Product Parsing Master"]
        by_pid = defaultdict(list)
        for r in list(ws.iter_rows(values_only=True))[1:]:
            pid = r[1] if len(r) > 1 else None
            comp = norm_text(r[4]) if len(r) > 4 else ""
            if comp:
                if pid:
                    by_pid[pid].append(comp)
                else:
                    records.append(comp)
        for comps in by_pid.values():
            records.append(" + ".join(comps))
        wb.close()
        return list(dict.fromkeys(records))

    if fname == "BD.xlsx" and "Sheet1" in wb.sheetnames:
        ws = wb["Sheet1"]
        by_prod = defaultdict(list)
        for r in list(ws.iter_rows(values_only=True))[1:]:
            prod = norm_text(r[1]) if len(r) > 1 else ""
            ing = norm_text(r[2]) if len(r) > 2 else ""
            if ing:
                records.append(ing)
                if prod:
                    by_prod[prod].append(ing)
        for ings in by_prod.values():
            if len(ings) > 1:
                records.append(" + ".join(ings))
        wb.close()
        return list(dict.fromkeys(records))

    for sname in wb.sheetnames:
        if sname.strip().upper() in SKIP_SHEETS:
            continue
        ws = wb[sname]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue

        header_row_idx = None
        target_cols = []
        for r_idx, r in enumerate(rows[:10]):
            matched = []
            for c_idx, val in enumerate(r):
                if val is None:
                    continue
                h = norm_text(val)
                if any(kw in h for kw in HEADER_KEYWORDS):
                    matched.append(c_idx)
            if matched:
                header_row_idx = r_idx
                target_cols = matched
                break

        if header_row_idx is not None and target_cols:
            for r in rows[header_row_idx + 1:]:
                for ci in target_cols:
                    if len(r) > ci and r[ci] is not None:
                        t = norm_text(r[ci])
                        if t and len(t) >= 3:
                            records.append(t)
        else:
            for r in rows:
                for val in r:
                    if isinstance(val, str):
                        t = norm_text(val)
                        if 4 <= len(t) <= 200:
                            records.append(t)

    wb.close()
    return list(dict.fromkeys(records))


def match_exclude_files(ims_data, exclude_dir, progress_cb=None, pct_start=76, pct_end=89):
    files = list_excel_files(exclude_dir)
    file_display_names = [os.path.splitext(os.path.basename(p))[0] for p in files]

    file_records = {}
    file_token_to_rec_ids = {}

    total_excl = max(1, len(files))
    span = max(1, pct_end - pct_start)
    for idx, (path, disp) in enumerate(zip(files, file_display_names), 1):
        pct = int(pct_start + (idx / float(total_excl)) * span)
        _emit(progress_cb, f"Scanning Known Products ({idx}/{total_excl}): {os.path.basename(path)}...", pct)
        try:
            recs = extract_exclude_records_from_file(path)
        except Exception:
            recs = []
        file_records[disp] = recs
        tok_map = defaultdict(set)
        for rid, rec in enumerate(recs):
            for tok in tokenize_words(rec):
                tok_map[tok].add(rid)
        file_token_to_rec_ids[disp] = tok_map

    _emit(progress_cb, f"Matching {len(ims_data):,} molecules against {len(files)} Known Products files...", pct_end)

    def clean_part(p):
        p = re.sub(r"\([^)]*\)", " ", p).strip()
        return re.sub(r"\s+", " ", p)

    mol_to_file_ids = {}
    for d in ims_data:
        mol = d["molecule"].strip().upper()
        parts = [clean_part(p) for p in mol.split("+") if clean_part(p)]
        if not parts:
            continue

        part_tokens = []
        part_regexes = []
        valid = True
        for p in parts:
            toks = [t for t in re.findall(r"[A-Z0-9]+", p) if len(t) >= 2]
            if not toks or (len(parts) == 1 and len(p) < 4):
                valid = False
                break
            part_tokens.append(toks)
            pattern = r"\b" + r"[\s\-/]+".join(re.escape(t) for t in toks) + r"\b"
            part_regexes.append(re.compile(pattern))
        if not valid:
            continue

        matched_ids = []
        for f_id, disp in enumerate(file_display_names):
            tok_map = file_token_to_rec_ids[disp]
            recs = file_records[disp]
            cand = None
            for toks in part_tokens:
                for t in toks:
                    rids = tok_map.get(t)
                    if not rids:
                        cand = set()
                        break
                    cand = rids.copy() if cand is None else (cand & rids)
                    if not cand:
                        break
                if not cand:
                    break
            if not cand:
                continue
            for rid in cand:
                if all(rx.search(recs[rid]) for rx in part_regexes):
                    matched_ids.append(f_id)
                    break

        if matched_ids:
            mol_to_file_ids[d["molecule"]] = matched_ids

    return file_display_names, mol_to_file_ids


def _search_cell_text(value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    return str(value).strip()


def scan_search_workbook(path, source_group):
    """Return compact source-faithful sheet tables from one Excel workbook."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return []

    tables = []
    fname = os.path.basename(path)
    for sname in wb.sheetnames:
        ws = wb[sname]
        row_iter = ws.iter_rows(values_only=True)
        sample = []
        header_candidates = []
        header_keywords = (
            "MOLECULE", "DRUG", "PRODUCT", "PIF", "PATENT", "APPLICANT", "DESCRIPTION",
            "REMARK", "BRAND", "GENERIC", "COMPANY", "FIRM", "STATUS", "DATE", "EMAIL",
            "IBH", "CH", "INDICATION", "SR NO", "SERIAL", "DOSAGE", "CATEGORY",
        )
        for idx, row in enumerate(row_iter):
            vals = list(row)
            sample.append(vals)
            nonempty = sum(1 for v in vals if v is not None and str(v).strip())
            if nonempty >= 2:
                row_text = " ".join(norm_text(v) for v in vals if v is not None)
                keyword_score = sum(1 for word in header_keywords if word in row_text)
                header_candidates.append((nonempty + keyword_score * 5, idx, vals))
            if idx >= 29:
                break

        if header_candidates:
            _, header_idx, headers = max(header_candidates, key=lambda item: (item[0], -item[1]))
        else:
            header_idx = -1
            headers = []
        max_cols = max([len(headers)] + [len(r) for r in sample]) if sample else len(headers)
        clean_headers = []
        seen_headers = defaultdict(int)
        for col_idx in range(max_cols):
            label = _search_cell_text(headers[col_idx]) if col_idx < len(headers) else ""
            if not label:
                label = f"Column {col_idx + 1}"
            seen_headers[label] += 1
            if seen_headers[label] > 1:
                label = f"{label} ({seen_headers[label]})"
            clean_headers.append(label)

        table = {
            "sourceGroup": source_group,
            "file": fname,
            "sheet": sname,
            "headers": clean_headers,
            "rows": [],
        }
        for row_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
            if row_idx - 1 == header_idx:
                continue
            vals = list(row)
            if not any(v is not None and str(v).strip() for v in vals):
                continue
            width = max(len(table["headers"]), len(vals))
            while len(table["headers"]) < width:
                table["headers"].append(f"Column {len(table['headers']) + 1}")
            sparse_values = []
            for col_idx in range(width):
                value = _search_cell_text(vals[col_idx]) if col_idx < len(vals) else ""
                if value:
                    sparse_values.append([col_idx, value])
            if not sparse_values:
                continue
            table["rows"].append({"row": row_idx, "values": sparse_values})
        if table["rows"]:
            tables.append(table)
    wb.close()
    return tables


def write_search_index(progress_cb=None):
    tables = []
    for source_group, folder in (("Known", EXCLUDE_DIR), ("Patent", PATENT_DIR)):
        files = list_excel_files(folder)
        for idx, path in enumerate(files, 1):
            _emit(progress_cb, f"Indexing {source_group} ({idx}/{len(files)}): {os.path.basename(path)}...", None)
            tables.extend(scan_search_workbook(path, source_group))

    payload = {
        "syncedAt": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "tables": tables,
    }
    tmp_path = SEARCH_JS_PATH + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        f.write("window.SEARCH_DATASET=")
        json.dump(payload, f, separators=(",", ":"), ensure_ascii=False)
        f.write(";\n")
    os.replace(tmp_path, SEARCH_JS_PATH)
    return sum(len(t["rows"]) for t in tables)


def sync_known_products_only(progress_cb=None):
    t0 = time.time()
    data_js_path = os.path.join(REPO_DIR, "data.js")
    if not os.path.exists(data_js_path):
        raise FileNotFoundError("data.js not found. Please run 'Sync IMS Total' first.")

    _emit(progress_cb, "Loading existing IMS molecule list...", 6)
    with open(data_js_path, "r", encoding="utf-8") as f:
        raw = f.read().strip()
    prefix = "window.IMS_DATASET="
    if raw.startswith(prefix):
        raw = raw[len(prefix):]
    if raw.endswith(";"):
        raw = raw[:-1]
    payload = json.loads(raw)

    rows = payload.get("rows", [])
    ims_stub = [{"molecule": r[0]} for r in rows]

    excl_files, mol_to_excl_ids = match_exclude_files(
        ims_stub, EXCLUDE_DIR, progress_cb=progress_cb, pct_start=10, pct_end=92
    )

    _emit(progress_cb, "Updating data.js with Known Products matches...", 96)
    excl_count = 0
    for r in rows:
        ef_ids = mol_to_excl_ids.get(r[0], [])
        if ef_ids:
            excl_count += 1
        if len(r) > 7:
            r[7] = ef_ids
        else:
            while len(r) < 7:
                r.append(0)
            r.append(ef_ids)

    synced_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    payload["excludeFiles"] = excl_files
    payload["syncedAt"] = synced_at

    tmp_path = data_js_path + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        f.write("window.IMS_DATASET=")
        json.dump(payload, f, separators=(",", ":"))
        f.write(";\n")
    os.replace(tmp_path, data_js_path)

    search_row_count = write_search_index(progress_cb=progress_cb)

    elapsed = round(time.time() - t0, 1)
    _emit(progress_cb, "Known Products sync complete.", 100)
    return {
        "scope": "known_products",
        "syncedAt": synced_at,
        "elapsedSec": elapsed,
        "imsCount": len(rows),
        "excludeFileCount": len(excl_files),
        "excludeFiles": excl_files,
        "excludeMatchedMolecules": excl_count,
        "searchRowCount": search_row_count,
    }


def run_sync(progress_cb=None, scope="all"):
    t0 = time.time()
    scope = (scope or "all").strip().lower()
    if scope not in {"all", "ims", "known_products", "sec_mom", "sec_apps", "patents"}:
        scope = "all"

    if scope == "known_products":
        return sync_known_products_only(progress_cb=progress_cb)

    if scope == "sec_mom":
        _emit(progress_cb, "Scanning SEC\\MOM PDFs...", 15)
        sec_mom_count = write_sec_mom_js()
        elapsed = round(time.time() - t0, 1)
        _emit(progress_cb, "SEC MOM sync complete.", 100)
        return {
            "scope": "sec_mom",
            "syncedAt": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "elapsedSec": elapsed,
            "secMomCount": sec_mom_count,
        }

    if scope == "sec_apps":
        _emit(progress_cb, "Scanning SEC\\Applications files...", 15)
        sec_apps_count = write_sec_apps_js()
        elapsed = round(time.time() - t0, 1)
        _emit(progress_cb, "SEC Applications sync complete.", 100)
        return {
            "scope": "sec_apps",
            "syncedAt": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "elapsedSec": elapsed,
            "secAppsCount": sec_apps_count,
        }

    if scope == "patents":
        _emit(progress_cb, "Scanning Patent files...", 15)
        patent_count = write_patents_js()
        search_row_count = write_search_index(progress_cb=progress_cb)
        elapsed = round(time.time() - t0, 1)
        _emit(progress_cb, "Patents sync complete.", 100)
        return {
            "scope": "patents",
            "syncedAt": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "elapsedSec": elapsed,
            "patentCount": patent_count,
            "searchRowCount": search_row_count,
        }

    ims_path, ni_path, tracker_path = find_measure_files(MEASURE_DIR)

    latest_period_iso, ims_data = scan_ims_total(ims_path, progress_cb=progress_cb)

    _emit(progress_cb, "Scanning NI & Tracker molecule lists...", 74)
    ni_set = scan_ni_molecules(ni_path)
    tracker_set = scan_tracker_molecules(tracker_path)

    excl_files, mol_to_excl_ids = match_exclude_files(ims_data, EXCLUDE_DIR, progress_cb=progress_cb)

    patent_count = None
    sec_apps_count = None
    sec_mom_count = None
    if scope == "all":
        _emit(progress_cb, "Scanning Patent files...", 91)
        patent_count = write_patents_js()

        _emit(progress_cb, "Scanning SEC\\Applications files...", 93)
        sec_apps_count = write_sec_apps_js()

        _emit(progress_cb, "Scanning SEC\\MOM PDFs...", 95)
        sec_mom_count = write_sec_mom_js()

    _emit(progress_cb, "Writing compact data.js...", 98)

    comp_set = sorted({c["company"] for d in ims_data for c in d["companyDetails"]})
    comp_to_id = {c: i for i, c in enumerate(comp_set)}

    compact_rows = []
    ni_count = 0
    tr_count = 0
    excl_count = 0

    for d in ims_data:
        mol_upper = d["molecule"].strip().upper()
        flags = (1 if mol_upper in ni_set else 0) | (2 if mol_upper in tracker_set else 0)
        if flags & 1:
            ni_count += 1
        if flags & 2:
            tr_count += 1
        ef_ids = mol_to_excl_ids.get(d["molecule"], [])
        if ef_ids:
            excl_count += 1
        cd = [
            [
                comp_to_id[c["company"]],
                c["skuCount"],
                c["matValCr"],
                c["monthValCr"],
                c["sharePct"],
                c["growth"],
                c["firstDol"],
            ]
            for c in d["companyDetails"]
        ]
        compact_rows.append(
            [
                d["molecule"],
                d["matValCr"],
                d["monthValCr"],
                d["growth"],
                d["firstDol"],
                cd,
                flags,
                ef_ids,
            ]
        )

    synced_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    payload = {
        "periodDate": latest_period_iso,
        "syncedAt": synced_at,
        "companies": comp_set,
        "excludeFiles": excl_files,
        "rows": compact_rows,
    }

    data_js_path = os.path.join(REPO_DIR, "data.js")
    tmp_path = data_js_path + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        f.write("window.IMS_DATASET=")
        json.dump(payload, f, separators=(",", ":"))
        f.write(";\n")
    os.replace(tmp_path, data_js_path)

    search_row_count = write_search_index(progress_cb=progress_cb)

    elapsed = round(time.time() - t0, 1)
    summary = {
        "scope": scope,
        "syncedAt": synced_at,
        "periodDate": latest_period_iso,
        "elapsedSec": elapsed,
        "imsCount": len(compact_rows),
        "niCount": ni_count,
        "trackerCount": tr_count,
        "excludeFileCount": len(excl_files),
        "excludeFiles": excl_files,
        "excludeMatchedMolecules": excl_count,
        "searchRowCount": search_row_count,
    }
    if patent_count is not None:
        summary["patentCount"] = patent_count
    if sec_apps_count is not None:
        summary["secAppsCount"] = sec_apps_count
    if sec_mom_count is not None:
        summary["secMomCount"] = sec_mom_count
    _emit(progress_cb, "Sync complete.", 100)
    return summary


_PAT_MONTHS = {
    "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
    "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12,
    "JANUARY": 1, "FEBRUARY": 2, "MARCH": 3, "APRIL": 4, "JUNE": 6,
    "JULY": 7, "AUGUST": 8, "SEPTEMBER": 9, "OCTOBER": 10, "NOVEMBER": 11, "DECEMBER": 12,
}


def _clean_pat_str(v):
    if v is None:
        return ""
    return re.sub(r"\s+", " ", str(v)).strip()


def _extract_pat_dates(v):
    dates = []
    if v is None:
        return dates
    if isinstance(v, datetime):
        if 1980 <= v.year <= 2060:
            dates.append(v.strftime("%Y-%m-%d"))
        return dates
    s = str(v)

    for m in re.finditer(r"\b(19\d{2}|20\d{2})-(\d{1,2})-(\d{1,2})\b", s):
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            dates.append(f"{y:04d}-{mo:02d}-{d:02d}")

    for m in re.finditer(r"\b(\d{1,2})[\s\-/\.]+([A-Za-z]{3,9})[\s\-/\.,]+(19\d{2}|20\d{2})\b", s):
        d = int(m.group(1))
        mo = _PAT_MONTHS.get(m.group(2).upper())
        y = int(m.group(3))
        if mo and 1 <= d <= 31:
            dates.append(f"{y:04d}-{mo:02d}-{d:02d}")

    for m in re.finditer(r"\b([A-Za-z]{3,9})[\.\s]+(\d{1,2}),?\s+(19\d{2}|20\d{2})\b", s):
        mo = _PAT_MONTHS.get(m.group(1).upper())
        d = int(m.group(2))
        y = int(m.group(3))
        if mo and 1 <= d <= 31:
            dates.append(f"{y:04d}-{mo:02d}-{d:02d}")

    for m in re.finditer(r"\b(\d{1,2})[/\.](\d{1,2})[/\.](19\d{2}|20\d{2})\b", s):
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            dates.append(f"{y:04d}-{mo:02d}-{d:02d}")

    if not dates:
        for m in re.finditer(r"\b([A-Za-z]{3,9})[\s\-/]+(19\d{2}|20\d{2})\b", s):
            mo = _PAT_MONTHS.get(m.group(1).upper())
            y = int(m.group(2))
            if mo:
                dates.append(f"{y:04d}-{mo:02d}-01")

    if not dates:
        for m in re.finditer(r"\b(20[1-5]\d)\b", s):
            dates.append(f"{int(m.group(1)):04d}-01-01")

    return sorted(set(dates))


def _classify_pat_status(raw_status, latest_exp=""):
    t = (raw_status or "").lower()
    today = datetime.now().strftime("%Y-%m-%d")
    if not t:
        return "Unknown"
    if "no in" in t or "no granted in" in t or "no key patent" in t or "not found" in t:
        if "in force" in t or "granted;" in t:
            return "Granted / In Force"
        return "No IN Patent"
    if "in force" in t or ("granted" in t and "granted (expired)" not in t and "granted (lapsed)" not in t):
        if latest_exp and latest_exp < today:
            return "Expired"
        return "Granted / In Force"
    if "application" in t or "pending" in t or "filed" in t:
        return "Application / Pending"
    if "expired" in t:
        return "Expired"
    if "ceased" in t or "lapsed" in t:
        return "Ceased / Lapsed"
    if "refused" in t or "rejected" in t or "abandoned" in t or "withdrawn" in t:
        return "Refused / Withdrawn"
    if latest_exp:
        return "Expired" if latest_exp < today else "Granted / In Force"
    return "Other"


def scan_patents_folder(patent_dir=PATENT_DIR):
    if not os.path.isdir(patent_dir):
        return []
    records = []

    for path in list_excel_files(patent_dir):
        fname = os.path.basename(path)
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)

        if fname.lower() == "patents.xlsx":
            if "Sheet1" in wb.sheetnames:
                ws = wb["Sheet1"]
                for r in list(ws.iter_rows(values_only=True))[4:]:
                    if len(r) < 7:
                        continue
                    mol = _clean_pat_str(r[1])
                    if not mol or not any(r[i] is not None for i in range(2, min(8, len(r)))):
                        continue
                    therapy = _clean_pat_str(r[2])
                    indication = _clean_pat_str(r[3]) or therapy
                    pat_no = _clean_pat_str(r[4])
                    dates = sorted(set(_extract_pat_dates(r[5]) + _extract_pat_dates(r[6])))
                    early_exp = dates[0] if dates else ""
                    late_exp = dates[-1] if dates else ""
                    in_exp_str = _clean_pat_str(r[6])
                    status_text = in_exp_str if in_exp_str else pat_no
                    status_cat = _classify_pat_status(status_text, late_exp)
                    records.append({
                        "molecule": mol,
                        "indication": indication,
                        "status": status_text or status_cat,
                        "statusCat": status_cat,
                        "earlyExpiry": early_exp,
                        "lateExpiry": late_exp,
                        "source": "Patents.xlsx (Sheet1)",
                    })

            if "Sheet2" in wb.sheetnames:
                ws = wb["Sheet2"]
                cur = None
                s2_recs = []
                for r in list(ws.iter_rows(values_only=True))[2:]:
                    sr = r[1] if len(r) > 1 else None
                    prod = _clean_pat_str(r[2]) if len(r) > 2 else ""
                    comm = _clean_pat_str(r[3]) if len(r) > 3 else ""
                    in_pat = _clean_pat_str(r[4]) if len(r) > 4 else ""
                    exp_v = r[5] if len(r) > 5 else None
                    if sr is not None and prod:
                        if cur:
                            s2_recs.append(cur)
                        cur = {
                            "molecule": prod,
                            "indication": comm,
                            "status": in_pat,
                            "dates": sorted(set(_extract_pat_dates(exp_v) + _extract_pat_dates(in_pat))),
                        }
                    elif cur:
                        if comm and len(cur["indication"]) < 180:
                            cur["indication"] = (cur["indication"] + " " + comm).strip()
                        if in_pat:
                            cur["status"] = (cur["status"] + " | " + in_pat).strip(" |")
                        cur["dates"] = sorted(set(cur["dates"] + _extract_pat_dates(exp_v) + _extract_pat_dates(in_pat)))
                if cur:
                    s2_recs.append(cur)
                for rec in s2_recs:
                    ds = rec["dates"]
                    early_exp = ds[0] if ds else ""
                    late_exp = ds[-1] if ds else ""
                    st = rec["status"]
                    in_lines = [p.strip() for p in st.split("|") if "IN:" in p.upper() or "INDIA" in p.upper()]
                    st_clean = " | ".join(in_lines) if in_lines else st[:160]
                    records.append({
                        "molecule": rec["molecule"],
                        "indication": rec["indication"],
                        "status": st_clean or "Unknown",
                        "statusCat": _classify_pat_status(st_clean, late_exp),
                        "earlyExpiry": early_exp,
                        "lateExpiry": late_exp,
                        "source": "Patents.xlsx (Sheet2)",
                    })

            if "Sheet3" in wb.sheetnames:
                ws = wb["Sheet3"]
                for r in list(ws.iter_rows(values_only=True))[4:]:
                    if len(r) < 4:
                        continue
                    mol = _clean_pat_str(r[2])
                    if not mol:
                        continue
                    ind = _clean_pat_str(r[1])
                    st = _clean_pat_str(r[3])
                    ds = _extract_pat_dates(st)
                    early_exp = ds[0] if ds else ""
                    late_exp = ds[-1] if ds else ""
                    records.append({
                        "molecule": mol,
                        "indication": ind,
                        "status": st or "Unknown",
                        "statusCat": _classify_pat_status(st, late_exp),
                        "earlyExpiry": early_exp,
                        "lateExpiry": late_exp,
                        "source": "Patents.xlsx (Japan NAI)",
                    })

        elif "KRapproved_no IN" in wb.sheetnames:
            ark_dates = {}
            if "Ark patent detail" in wb.sheetnames:
                ws_ark = wb["Ark patent detail"]
                for r in list(ws_ark.iter_rows(values_only=True))[1:]:
                    if len(r) > 4 and r[1]:
                        key = _clean_pat_str(r[1]).upper()
                        ds = _extract_pat_dates(r[4])
                        if ds:
                            ark_dates[key] = sorted(set(ark_dates.get(key, []) + ds))
            for sname in ("KRapproved_no IN", "vaccines"):
                if sname not in wb.sheetnames:
                    continue
                ws = wb[sname]
                for r in list(ws.iter_rows(values_only=True))[1:]:
                    if len(r) < 6:
                        continue
                    mol = _clean_pat_str(r[0])
                    if not mol or not any(r[i] is not None for i in range(1, 6)):
                        continue
                    pat_in = _clean_pat_str(r[1])
                    ind = _clean_pat_str(r[5])
                    ds = sorted(set(_extract_pat_dates(pat_in) + ark_dates.get(mol.upper(), [])))
                    early_exp = ds[0] if ds else ""
                    late_exp = ds[-1] if ds else ""
                    records.append({
                        "molecule": mol,
                        "indication": ind,
                        "status": pat_in[:200] if pat_in else "Unknown",
                        "statusCat": _classify_pat_status(pat_in, late_exp),
                        "earlyExpiry": early_exp,
                        "lateExpiry": late_exp,
                        "source": f"Korea ({sname})",
                    })
        wb.close()

    return records


def write_patents_js():
    recs = scan_patents_folder(PATENT_DIR)
    payload = {
        "syncedAt": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "rows": recs,
    }
    tmp_path = PATENTS_JS_PATH + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        f.write("window.PATENTS_DATASET=")
        json.dump(payload, f, separators=(",", ":"))
        f.write(";\n")
    os.replace(tmp_path, PATENTS_JS_PATH)
    return len(recs)


def _clean_applicant_name(raw):
    s = _clean_pat_str(raw)
    if not s:
        return ""
    # Strip address after first comma (e.g. "Prosperity Drugs Pvt. Ltd. ,Plot No...")
    s = re.split(r"\s*,\s*", s, maxsplit=1)[0].strip()
    s = re.sub(r"^(?:M/[Ss]\.?\s+)+", "", s).strip()
    return s


def _norm_sec_mol_key(raw):
    s = _clean_pat_str(raw)
    # Remove repeated identical halves like "Resmetirom Tablets, Resmetirom Tablets"
    parts = [p.strip() for p in s.split(",") if p.strip()]
    if len(parts) >= 2 and parts[0].lower() == parts[1].lower():
        s = parts[0]
    key = re.sub(r"[^A-Z0-9+]+", " ", s.upper())
    key = re.sub(r"\s*\+\s*", " + ", key)
    key = re.sub(r"\s+", " ", key).strip()
    return key


def _clean_sec_mol_display(raw):
    s = _clean_pat_str(raw)
    # Fix PDF hyphen/line-wrap artifacts inside words like "Serr atiopeptidase" only minimally
    parts = [p.strip() for p in s.split(",") if p.strip()]
    if len(parts) >= 2 and parts[0].lower() == parts[1].lower():
        s = parts[0]
    return s


def _normalize_app_type(raw_type, fname=""):
    t = (raw_type or "").strip().upper()
    f = fname.upper()
    if "FDC" in t or (not t and "FDC" in f):
        return "FDC application"
    if "SND" in t or (not t and "SND" in f):
        return "SND application"
    if "ND" in t or "NEW DRUG" in t or (not t and f.startswith("ND")):
        return "ND application"
    return t.title() if t else "SEC application"


def _first_iso_date(v):
    ds = _extract_pat_dates(v)
    return ds[0] if ds else ""


def scan_sec_applications(sec_dir=SEC_APPS_DIR):
    if not os.path.isdir(sec_dir):
        return []

    raw_apps = []  # tuples of (mol_display, mol_key, app_type, applicant, sub_date, app_date, source)
    seen = set()

    def add_app(mol_raw, app_type, applicant_raw, sub_raw, app_raw, source):
        mol_disp = _clean_sec_mol_display(mol_raw)
        if not mol_disp or len(mol_disp) < 3:
            return
        mol_key = _norm_sec_mol_key(mol_disp)
        if not mol_key:
            return
        applicant = _clean_applicant_name(applicant_raw) or "Unknown"
        sub_dt = _first_iso_date(sub_raw)
        app_dt = _first_iso_date(app_raw)
        dedup_key = (mol_key, applicant.upper(), app_type, sub_dt)
        if dedup_key in seen:
            return
        seen.add(dedup_key)
        raw_apps.append((mol_disp, mol_key, app_type, applicant, sub_dt, app_dt, source))

    # 1. Scan latest PDF per prefix (FDC / ND / SND) using pdfplumber
    try:
        import pdfplumber
        pdf_files = sorted(
            f for f in os.listdir(sec_dir)
            if f.lower().endswith(".pdf") and not f.startswith("~$")
        )
        # Pick latest PDF per prefix (FDC 25-26, ND 25-26, SND 25-26) by mtime to avoid duplicate older snapshots
        by_group = {}
        for f in pdf_files:
            fu = f.upper()
            if fu.startswith("FDC"):
                grp = "FDC"
            elif fu.startswith("ND"):
                grp = "ND"
            elif fu.startswith("SND"):
                grp = "SND"
            else:
                grp = fu
            full = os.path.join(sec_dir, f)
            if grp not in by_group or os.path.getmtime(full) > os.path.getmtime(by_group[grp]):
                by_group[grp] = full

        for grp, pdf_path in by_group.items():
            fname = os.path.basename(pdf_path)
            app_type = _normalize_app_type(grp, fname)
            try:
                with pdfplumber.open(pdf_path) as pdf:
                    for page in pdf.pages:
                        tables = page.extract_tables() or []
                        for tbl in tables:
                            for row in tbl:
                                if not row or len(row) < 5:
                                    continue
                                c0 = _clean_pat_str(row[0])
                                if not c0 or c0.upper().startswith("S.NO"):
                                    continue
                                applicant = row[1]
                                drug = row[2]
                                sub_dt = row[4]
                                app_dt = row[5] if len(row) > 5 else ""
                                add_app(drug, app_type, applicant, sub_dt, app_dt, fname)
            except Exception:
                continue
    except ImportError:
        pass

    # 2. Scan DCGI Product data Excel file (all therapy sheets) + ND Sept 2025 + SND Approval Data
    for path in list_excel_files(sec_dir):
        fname = os.path.basename(path)
        fu = fname.upper()
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        except Exception:
            continue

        if "DCGI PRODUCT DATA" in fu:
            for sname in wb.sheetnames:
                if sname.strip().upper() == "SUMMARY":
                    continue
                ws = wb[sname]
                for r in list(ws.iter_rows(values_only=True))[4:]:
                    if len(r) < 10:
                        continue
                    drug = r[3]
                    if not drug:
                        continue
                    div = r[6]
                    firm = r[7]
                    sub_dt = r[9] or r[2]
                    app_dt = r[10] if len(r) > 10 else ""
                    add_app(drug, _normalize_app_type(div, fname), firm, sub_dt, app_dt, fname)

        elif fu.startswith("ND ") and "Table 1" in wb.sheetnames:
            ws = wb["Table 1"]
            for r in list(ws.iter_rows(values_only=True))[2:]:
                if len(r) >= 4 and r[0] is not None and r[2]:
                    add_app(r[2], "ND application", r[1], r[3], "", fname)

        elif "SND APPROVAL" in fu and "Sheet1" in wb.sheetnames:
            ws = wb["Sheet1"]
            for r in list(ws.iter_rows(values_only=True))[1:]:
                if len(r) >= 5 and r[4]:
                    add_app(r[4], "SND application", r[2], r[3], "", fname)

        wb.close()

    # Group by mol_key
    grouped = defaultdict(lambda: {
        "displayNames": [],
        "typeCounts": defaultdict(int),
        "applicants": [],
        "applicantSet": set(),
        "dates": [],
        "apps": [],
    })

    for (mol_disp, mol_key, app_type, applicant, sub_dt, app_dt, source) in raw_apps:
        g = grouped[mol_key]
        g["displayNames"].append(mol_disp)
        g["typeCounts"][app_type] += 1
        if applicant not in g["applicantSet"]:
            g["applicantSet"].add(applicant)
            g["applicants"].append(applicant)
        if sub_dt:
            g["dates"].append(sub_dt)
        g["apps"].append({
            "type": app_type,
            "applicant": applicant,
            "submitted": sub_dt,
            "approved": app_dt,
            "source": source,
        })

    out = []
    for mol_key, g in grouped.items():
        # Pick shortest/cleanest display name
        best_name = min(g["displayNames"], key=lambda x: (len(x), x))
        types_list = sorted(g["typeCounts"].items(), key=lambda x: (-x[1], x[0]))
        dates_sorted = sorted(g["dates"])
        g["apps"].sort(key=lambda x: x["submitted"] or "", reverse=True)
        out.append({
            "molecule": best_name,
            "normKey": mol_key.lower(),
            "types": [[t, cnt] for t, cnt in types_list],
            "appCount": len(g["apps"]),
            "applicants": g["applicants"],
            "firstSubmitted": dates_sorted[0] if dates_sorted else "",
            "latestSubmitted": dates_sorted[-1] if dates_sorted else "",
            "apps": g["apps"],
        })

    out.sort(key=lambda x: (x["latestSubmitted"] or "", x["appCount"]), reverse=True)
    return out


def write_sec_apps_js():
    recs = scan_sec_applications(SEC_APPS_DIR)
    payload = {
        "syncedAt": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "rows": recs,
    }
    tmp_path = SEC_APPS_JS_PATH + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        f.write("window.SEC_APPS_DATASET=")
        json.dump(payload, f, separators=(",", ":"))
        f.write(";\n")
    os.replace(tmp_path, SEC_APPS_JS_PATH)
    return len(recs)


def _parse_single_mom_pdf(pdf_path):
    """Parse one SEC MOM PDF and return list of dicts."""
    import pdfplumber

    fname = os.path.basename(pdf_path)
    items = []
    sec_name = ""
    date_iso = ""

    try:
        with pdfplumber.open(pdf_path) as pdf:
            if not pdf.pages:
                return []
            first_txt = pdf.pages[0].extract_text() or ""
            # Extract SEC committee name from "SEC (Dermatology & Allergy)"
            m_sec = re.search(r"SEC\s*\(([^)]+)\)", first_txt, re.IGNORECASE)
            if m_sec:
                sec_name = _clean_pat_str(m_sec.group(1))
            else:
                # Fallback from filename (strip date and copy suffixes)
                base = os.path.splitext(fname)[0]
                base = re.sub(r"\s*\(\d+\)", "", base)
                base = re.sub(r"\b\d{1,2}[./-]\d{1,2}[./-]\d{2,4}\b", "", base)
                sec_name = _clean_pat_str(base) or "SEC"

            # Extract meeting date from "held on 10.12.2026" (or filename fallback)
            m_dt = re.search(
                r"held\s+on\s+([0-9]{1,2}[./-][0-9]{1,2}[./-][0-9]{2,4}|[0-9]{1,2}\s+[A-Za-z]+\s+[0-9]{4})",
                first_txt,
                re.IGNORECASE,
            )
            if m_dt:
                ds = _extract_pat_dates(m_dt.group(1))
                date_iso = ds[0] if ds else ""
            if not date_iso:
                ds = _extract_pat_dates(first_txt[:350])
                date_iso = ds[0] if ds else ""
            if not date_iso:
                ds = _extract_pat_dates(fname)
                date_iso = ds[0] if ds else ""

            current_div = ""
            for page in pdf.pages:
                tables = page.extract_tables() or []
                for tbl in tables:
                    for row in tbl:
                        if not row:
                            continue
                        cells = [_clean_pat_str(c) for c in row]
                        non_empty = [c for c in cells if c]
                        if not non_empty:
                            continue
                        joined_up = " ".join(non_empty).upper()
                        if "FIRM NAME" in joined_up and "RECOMMENDATION" in joined_up:
                            continue
                        if len(non_empty) == 1 and ("DIVISION" in joined_up or len(non_empty[0]) < 45):
                            if "DIVISION" in joined_up:
                                current_div = non_empty[0]
                                continue

                        if len(cells) >= 4:
                            sno, drug, firm, rec = cells[0], cells[1], cells[2], cells[3]
                        elif len(cells) == 3:
                            sno, drug, firm, rec = "", cells[0], cells[1], cells[2]
                        else:
                            continue

                        # Continuation row from previous page (no sno and no firm)
                        if not sno and not firm and items:
                            if drug:
                                items[-1]["drug"] = (items[-1]["drug"] + " " + drug).strip()
                            if rec:
                                items[-1]["recommendation"] = (items[-1]["recommendation"] + " " + rec).strip()
                            continue

                        if not firm and not rec:
                            continue

                        items.append({
                            "date": date_iso,
                            "sec": sec_name,
                            "division": current_div,
                            "drug": drug,
                            "firm": firm,
                            "recommendation": rec,
                            "source": fname,
                        })
    except Exception:
        return []

    return items


def scan_sec_mom_folder(mom_dir=SEC_MOM_DIR):
    if not os.path.isdir(mom_dir):
        return []

    from concurrent.futures import ProcessPoolExecutor

    # Load mtime cache so unchanged PDFs aren't re-parsed on subsequent syncs
    cache = {}
    if os.path.exists(MOM_CACHE_PATH):
        try:
            with open(MOM_CACHE_PATH, "r", encoding="utf-8") as f:
                cache = json.load(f)
        except Exception:
            cache = {}

    pdf_paths = []
    for root, _, files in os.walk(mom_dir):
        for f in sorted(files):
            if f.startswith("~$") or not f.lower().endswith(".pdf"):
                continue
            pdf_paths.append(os.path.join(root, f))

    to_parse = []
    valid_keys = set()
    for p in pdf_paths:
        rel = os.path.relpath(p, mom_dir)
        mtime = round(os.path.getmtime(p), 2)
        valid_keys.add(rel)
        entry = cache.get(rel)
        if not entry or entry.get("mtime") != mtime:
            to_parse.append((rel, p, mtime))

    # Prune deleted PDFs from cache
    for k in list(cache.keys()):
        if k not in valid_keys:
            del cache[k]

    if to_parse:
        workers = max(1, min(6, (os.cpu_count() or 2)))
        with ProcessPoolExecutor(max_workers=workers) as ex:
            results = list(ex.map(_parse_single_mom_pdf, [x[1] for x in to_parse]))
        for (rel, _, mtime), items in zip(to_parse, results):
            cache[rel] = {"mtime": mtime, "items": items}
        try:
            with open(MOM_CACHE_PATH, "w", encoding="utf-8") as f:
                json.dump(cache, f, separators=(",", ":"))
        except Exception:
            pass

    all_items = []
    seen = set()
    for rel in sorted(valid_keys):
        for it in cache.get(rel, {}).get("items", []):
            # Skip leaked PDF header rows
            if it["firm"].strip().lower() == "name of firm" and it["recommendation"].strip().lower() == "recommendations":
                continue
            # Deduplicate duplicate PDF downloads like "(1).pdf"
            dkey = (it["date"], it["sec"].upper(), it["firm"].upper(), it["drug"][:80].upper(), it["recommendation"][:80].upper())
            if dkey in seen:
                continue
            seen.add(dkey)
            all_items.append(it)

    all_items.sort(key=lambda x: (x["date"] or "", x["sec"], x["firm"]), reverse=True)
    return all_items


_MOM_PREFIX_RE = re.compile(
    r"^(?:"
    r"F\.?\s*No\.?\s*:?\s*"
    r"|File\s*No\.?\s*:?\s*"
    r"|E-?Receipt\s*No\.?\s*:?\s*"
    r"|E\s*Comp\.?\s*No\.?\s*:?\s*"
    r"|Dated\s+\d{1,2}[./-]\d{1,2}[./-]\d{2,4}\s*"
    r"|Online\s+Submission\s*(?:\(\s*\d+\s*\))?\s*"
    r"|\(\s*(?:Form\s+MD-\d+|FDC|SND|ND|CT|BIO|BABE|GCT|IMP|MD|MED|CI|VET|r-?\s*DNA|E)[^)]*\)\s*"
    r"|(?:FDC|SND|ND|CT|BIO|BABE|GCT|IMP|MD|MED|CI|VET|r-?\s*DNA)(?:[/\-]\s*[A-Za-z0-9().]+(?:\s+\d{1,4})?)+(?:\s*-\s*eoffice)?\s*"
    r"|(?:FDC|SND|ND|CT|BIO|BABE|GCT|IMP|MD|MED|CI|VET)[/\-][0-9A-Za-z/\-()]+(?:\s*-\s*eoffice)?\s*"
    r"|E\s*-\s*\d{4,7}\s*"
    r"|\d{5,7}/\d{4}/[A-Z]+\s*"
    r"|\d{1,3}-\s*\d{1,4}/\d{4}-[A-Z]+\s*"
    r"|\d{4,6}\s*(?=[A-Z])"
    r"|and\s+(?=(?:FDC|SND|ND|CT|BIO|BABE)/)"
    r"|Fixed\s+Dose\s+Combination\s+of\s+"
    r"|FDC\s+of\s+"
    r")+",
    re.IGNORECASE,
)

_MOM_CUT_WORDS = (
    r"tablets?|capsules?|caps?\b|injections?|inj\b|solutions?|suspensions?|creams?|ointments?|gels?|lotions?|"
    r"sprays?|drops?|syrups?|powders?|inhalers?|inhalation|respules?|patches?|transdermal|suppositor(?:y|ies)|"
    r"emulsions?|infusions?|concentrates?|pre-?filled|film[\s-]*coated|bilayer(?:ed)?|chewable|uncoated|"
    r"dispersible|orally\s+disintegrating|extended[\s-]*release|sustained[\s-]*release|prolonged[\s-]*release|"
    r"delayed[\s-]*release|controlled[\s-]*release|modified[\s-]*release|topical|ophthalmic|nasal|vaginal|"
    r"rectal|sublingual|buccal|oral|intravenous|subcutaneous|intramuscular|intramammary|otic|liquid|"
    r"pressurised|dry\s+powder|metered\s+dose|sterile|lyophilized|aqueous|lipid|soluble|coated|"
    r"for\s+injection|for\s+infusion|for\s+oral|for\s+dogs|for\s+cows|for\s+cats|"
    r"phase\s+[iv1-4]|permission\s+to|update\s+to|clinical\s+trial|protocol|delivered\s+by|"
    r"susta\b|er\b|sr\b|pr\b|xr\b|cr\b|dr\b|mr\b"
)
_MOM_CUT_RE = re.compile(r"\b(?:" + _MOM_CUT_WORDS + r")\b.*", re.IGNORECASE)
_MOM_NUM_CUT_RE = re.compile(
    r"(?:\b\d+(?:[.,]\d+)?\s*(?:%|mg|mcg|ug|µg|g|gm|ml|l|iu|u|units?|million|billion|kcal|mmol|meq|kda|w/v|w/w|v/v)\b"
    r"|\b\d+(?:\.\d+)?\s*(?:/\s*\d|%|per\b|\s*,\s*\d)).*",
    re.IGNORECASE,
)
_MOM_PHARM_RE = re.compile(
    r"\b(?:I\.?\s*P\.?|B\.?\s*P\.?|U\.?\s*S\.?\s*P\.?|Ph\.?\s*Eur\.?|E\.?\s*P\.?|J\.?\s*P\.?|I\.?\s*H\.?)\b",
    re.IGNORECASE,
)
_MOM_SALT_WORDS = {
    "hydrochloride", "hcl", "dihydrochloride", "fumarate", "hemifumarate",
    "bisulphate", "bisulfate", "sulphate", "sulfate", "besylate", "besilate",
    "succinate", "tartrate", "maleate", "mesylate", "citrate", "phosphate",
    "acetate", "bromide", "chloride", "nitrate", "oxalate", "pamoate",
    "dihydrate", "monohydrate", "trihydrate", "hydrate", "anhydrous",
    "hemihydrate", "sesquihydrate", "trifenatate", "dipropionate", "propionate",
    "furoate", "valerate", "acetonide", "propanediol", "tromethamine",
    "meglumine", "benzoate", "tosylate", "lactate", "gluconate", "malate",
    "hyclate", "subnitrate", "calcium", "sodium", "potassium", "disodium",
    "dipotassium", "magnesium", "zinc", "as", "eq", "to", "equivalent",
    "per", "in", "with", "of", "the", "for", "and",
}
_MOM_INORGANIC_FIRST = {
    "calcium", "magnesium", "sodium", "potassium", "zinc", "aluminium",
    "aluminum", "iron", "ferrous", "ferric", "lithium", "silver", "copper",
    "barium", "bismuth",
}
_MOM_SYNONYMS = {
    "glycopyrrolate": "Glycopyrronium",
    "acetaminophen": "Paracetamol",
}
_MOM_BAD_AND_RIGHT = re.compile(
    r"^(?:pre-?filled|single|multi|other|its|their|the|in|for|with|infusion|injection|solution|"
    r"tablet|capsule|powder|suspension|cream|gel|ointment|pen|vial|syringe|cartridge|autoinjector|"
    r"additional|revised|subsequent|market|manufacture|import)\b",
    re.IGNORECASE,
)


def _mom_smart_title(s):
    words = s.split()
    out = []
    for w in words:
        if re.match(r"^[A-Z0-9]{2,}[-\dA-Z]*$", w) and any(ch.isdigit() for ch in w):
            out.append(w)
        elif w.upper() in {"HIV", "MMR", "HPV", "BCG", "COVID-19", "DNA", "RNA", "PFS", "SC", "IV", "IM", "MDI", "DPI", "HFO", "T4", "T3", "II", "III", "VIII", "IX", "B12", "D3", "K2", "IOL"}:
            out.append(w.upper())
        elif w.lower() in {"alfa", "beta", "gamma", "delta", "of", "and", "with", "in"}:
            out.append(w.lower())
        else:
            out.append(w[0].upper() + w[1:].lower() if w else w)
    res = " ".join(out)
    return res[0].upper() + res[1:] if res else res


def _clean_mom_component(comp):
    c = comp.strip(" ,;:-•·/()[]")
    if not c:
        return ""
    m_eq = re.search(r"\b(?:eq\.?|equivalent)\s+to\s+(.+)", c, re.IGNORECASE)
    if m_eq:
        c = m_eq.group(1).strip()
    # Handle CODE (INN) pattern e.g. JNJ-61186372 (amivantamab) or PB016 (Vedolizumab)
    m_code_inn = re.match(
        r"^[A-Z0-9]{2,}(?:[-\s]?\d+[A-Z0-9]*)+(?:\s+or\s+[A-Z0-9-]+)?\s*\(\s*([A-Za-z][A-Za-z\s-]{3,40})\s*(?:\)|$)",
        c,
    )
    if m_code_inn:
        cand = m_code_inn.group(1).strip()
        if not re.search(r"\b(?:mg|ml|mcg|iu|oral|topical|solution|injection|r-?dna|origin|er|sr)\b", cand, re.IGNORECASE):
            c = cand
    # Handle CODE / INN or INN / CODE
    m_slash = re.match(r"^([A-Z]{2,}[-\s]?\d[\w-]*)\s*/\s*([A-Za-z][A-Za-z\s-]{3,})$", c)
    if m_slash:
        c = m_slash.group(2).strip()
    m_slash2 = re.match(r"^([A-Za-z][A-Za-z\s-]{3,})\s*/\s*([A-Z]{2,}[-\s]?\d[\w-]*)$", c)
    if m_slash2:
        c = m_slash2.group(1).strip()
    c = re.sub(r"\([^)]*\)", " ", c)
    c = re.sub(r"\[[^\]]*\]", " ", c)
    c = re.sub(r"\{[^}]*\}", " ", c)
    c = _MOM_PHARM_RE.sub(" ", c)
    c = _MOM_NUM_CUT_RE.sub("", c)
    if "vaccine" not in c.lower():
        c = _MOM_CUT_RE.sub("", c)
    else:
        c = re.sub(r"\b(?:phase\s+[iv1-4]|permission\s+to|update\s+to|clinical\s+trial|protocol).*", "", c, flags=re.IGNORECASE)
    c = re.sub(r"\s+", " ", c).strip(" ,;:-•·/()[]®™")
    words = c.split()
    if words and words[0].lower() not in _MOM_INORGANIC_FIRST:
        while len(words) > 1 and words[-1].lower().strip(".,") in _MOM_SALT_WORDS:
            words.pop()
    c = " ".join(words).strip(" ,;:-•·/()[]®™")
    if not c or len(c) < 2:
        return ""
    low = c.lower()
    if low in _MOM_SYNONYMS:
        return _MOM_SYNONYMS[low]
    return _mom_smart_title(c)


def _extract_mom_molecule(drug_raw, rec_raw=""):
    """Extract (display_name, canonical_key) for active molecule or combination."""
    raw = (drug_raw or "").strip()
    if not raw and rec_raw:
        if re.match(r"^(?:FDC|SND|ND|CT|BIO|BABE|E-?\d)", rec_raw.strip(), re.IGNORECASE):
            raw = rec_raw.strip()
    if not raw:
        return "", ""
    low_raw = raw.lower()
    if low_raw in {"no.", "no", "s.no.", "sr. no.", "file no.", "drug"} or "name of vaccine" in low_raw or "name of drug" in low_raw:
        return "", ""
    s = re.sub(r"\[\s*(?:BIO|FDC|SND|ND|CT|GCT|BABE)/[^\]]+\]", " ", raw, flags=re.IGNORECASE)
    for _ in range(5):
        ns = _MOM_PREFIX_RE.sub("", s).strip(" ,;:-")
        if ns == s:
            break
        s = ns
    m_num = re.match(r"^1\.\s*(.+?)(?:\s+2\.\s+.*)?$", s)
    if m_num:
        s = m_num.group(1).strip()
    # Strip parenthetical strength blocks containing digits before splitting on +
    s_clean = re.sub(r"\([^)]*\d[^)]*\)", " ", s)
    s_clean = re.sub(r"\[[^\]]*\d[^\]]*\]", " ", s_clean)
    # Normalize ", and " / ",and " in non-vaccine combinations (e.g. Budesonide, Glycopyrronium,and Formoterol)
    if "vaccine" not in s_clean.lower() and re.search(r",\s*and\s+[A-Z]", s_clean):
        s_clean = re.sub(r",\s*and\s+", " + ", s_clean)
    parts = re.split(r"\s*\+\s*", s_clean)
    if len(parts) == 1 and "vaccine" not in s_clean.lower():
        # Split "DrugA / DrugB" when both sides are drug names (not sponsor codes)
        m_sl = re.match(r"^([A-Za-z][A-Za-z\s-]{3,35})\s*/\s*([A-Za-z][A-Za-z\s-]{3,35})(?:\b.*)?$", parts[0].strip())
        if m_sl and not re.search(r"\d", m_sl.group(1)) and not re.search(r"\d", m_sl.group(2)):
            parts = [m_sl.group(1), m_sl.group(2)]
        else:
            m_and = re.split(r"\s+and\s+(?=[A-Z][a-z]{3,})", parts[0])
            if len(m_and) > 1 and all(not _MOM_BAD_AND_RIGHT.match(p.strip()) for p in m_and[1:]):
                parts = m_and
    comps = []
    seen_k = set()
    for p in parts:
        cl = _clean_mom_component(p)
        if cl:
            k = re.sub(r"[^A-Z0-9]+", " ", cl.upper()).strip()
            if k and k not in seen_k:
                seen_k.add(k)
                comps.append((cl, k))
    if not comps:
        return "", ""
    disp = " + ".join(c[0] for c in comps)
    key = " + ".join(sorted(c[1] for c in comps))
    return disp, key


def write_sec_mom_js():
    recs = scan_sec_mom_folder(SEC_MOM_DIR)
    # Compact dictionary encoding for sec & molecule to keep sec_mom.js small
    sec_list = sorted({r["sec"] for r in recs if r["sec"]})
    sec_to_id = {s: i for i, s in enumerate(sec_list)}

    # Extract canonical molecule key & pick the cleanest/most frequent display name per key
    extracted = [_extract_mom_molecule(r["drug"], r["recommendation"]) for r in recs]
    disp_counts = defaultdict(Counter)
    for disp, key in extracted:
        if key:
            disp_counts[key][disp] += 1
    key_to_disp = {
        k: sorted(cnt.items(), key=lambda x: (-x[1], len(x[0]), x[0]))[0][0]
        for k, cnt in disp_counts.items()
    }
    mol_keys_sorted = sorted(key_to_disp.keys(), key=lambda k: key_to_disp[k].lower())
    mol_list = [key_to_disp[k] for k in mol_keys_sorted]
    key_to_mol_id = {k: i for i, k in enumerate(mol_keys_sorted)}

    compact = [
        [
            r["date"],
            sec_to_id.get(r["sec"], 0),
            r["division"],
            r["drug"],
            r["firm"],
            r["recommendation"],
            r["source"],
            key_to_mol_id.get(ext[1], -1),
        ]
        for r, ext in zip(recs, extracted)
    ]
    payload = {
        "syncedAt": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "secs": sec_list,
        "mols": mol_list,
        "rows": compact,
    }
    tmp_path = SEC_MOM_JS_PATH + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        f.write("window.SEC_MOM_DATASET=")
        json.dump(payload, f, separators=(",", ":"))
        f.write(";\n")
    os.replace(tmp_path, SEC_MOM_JS_PATH)
    return len(compact)


if __name__ == "__main__":
    import sys
    cli_scope = sys.argv[1] if len(sys.argv) > 1 else "all"
    res = run_sync(progress_cb=lambda msg, pct=None: print(f"[SYNC] {msg}", flush=True), scope=cli_scope)
    print(json.dumps(res, indent=2))
