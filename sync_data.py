import json
import os
import re
import sqlite3
import time
from collections import defaultdict
from datetime import datetime

import openpyxl

REPO_DIR = os.path.dirname(os.path.abspath(__file__))
MEASURE_DIR = r"D:\Opportunity Tauri\Sunil\Data\Opportunity\2 Measure"
EXCLUDE_DIR = r"D:\Opportunity Tauri\Sunil\Data\Opportunity\3 Exclude"
REPORT_DB_PATH = os.path.join(REPO_DIR, ".report_cache.db")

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


def scan_ims_total(ims_path, progress_cb=None):
    if not os.path.exists(ims_path):
        raise FileNotFoundError(f"IMS Total file not found: {ims_path}")

    if progress_cb:
        progress_cb(f"Scanning {os.path.basename(ims_path)} (full IPM + brand/pack report cache)...")

    if HAS_CALAMINE:
        wb = CalamineWorkbook.from_path(ims_path)
        rows_iter = iter(wb.get_sheet_by_name("DATA QRY").to_python())
        headers = next(rows_iter)
    else:
        wb = openpyxl.load_workbook(ims_path, read_only=True, data_only=True)
        ws = wb["DATA QRY"]
        rows_iter = ws.iter_rows(values_only=True)
        headers = list(next(rows_iter))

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

    for r in rows_iter:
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

    if progress_cb:
        progress_cb("Building SQLite Email Report cache...")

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


def match_exclude_files(ims_data, exclude_dir, progress_cb=None):
    files = list_excel_files(exclude_dir)
    file_display_names = [os.path.splitext(os.path.basename(p))[0] for p in files]

    file_records = {}
    file_token_to_rec_ids = {}

    for path, disp in zip(files, file_display_names):
        if progress_cb:
            progress_cb(f"Scanning 3 Exclude: {os.path.basename(path)}...")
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

    if progress_cb:
        progress_cb(f"Matching {len(ims_data):,} molecules against {len(files)} Exclude files...")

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


def run_sync(progress_cb=None):
    t0 = time.time()
    ims_path, ni_path, tracker_path = find_measure_files(MEASURE_DIR)

    latest_period_iso, ims_data = scan_ims_total(ims_path, progress_cb=progress_cb)

    if progress_cb:
        progress_cb("Scanning NI & Tracker molecule lists...")
    ni_set = scan_ni_molecules(ni_path)
    tracker_set = scan_tracker_molecules(tracker_path)

    excl_files, mol_to_excl_ids = match_exclude_files(ims_data, EXCLUDE_DIR, progress_cb=progress_cb)

    if progress_cb:
        progress_cb("Writing compact data.js...")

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

    elapsed = round(time.time() - t0, 1)
    summary = {
        "syncedAt": synced_at,
        "periodDate": latest_period_iso,
        "elapsedSec": elapsed,
        "imsCount": len(compact_rows),
        "niCount": ni_count,
        "trackerCount": tr_count,
        "excludeFileCount": len(excl_files),
        "excludeFiles": excl_files,
        "excludeMatchedMolecules": excl_count,
    }
    if progress_cb:
        progress_cb("Sync complete.")
    return summary


if __name__ == "__main__":
    res = run_sync(progress_cb=lambda msg: print(f"[SYNC] {msg}", flush=True))
    print(json.dumps(res, indent=2))
