import json
import os
import re
import time
from collections import defaultdict
from datetime import datetime

import openpyxl

REPO_DIR = os.path.dirname(os.path.abspath(__file__))
MEASURE_DIR = r"D:\Opportunity Tauri\Sunil\Data\Opportunity\2 Measure"
EXCLUDE_DIR = r"D:\Opportunity Tauri\Sunil\Data\Opportunity\3 Exclude"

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

    # Fallback discovery by sheet name if a file was renamed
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


def scan_ims_total(ims_path, progress_cb=None):
    if not os.path.exists(ims_path):
        raise FileNotFoundError(f"IMS Total file not found: {ims_path}")

    if progress_cb:
        progress_cb(f"Scanning {os.path.basename(ims_path)} (full IPM dataset)...")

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
    i_pck_lnch = col_idx["PCK-LNCH"]
    i_brd_lnch = col_idx["BRD-LNCH"]

    val_mat_cols = [
        (i, str(h).strip())
        for i, h in enumerate(headers)
        if h and str(h).strip().upper().startswith("VAL MAT ")
    ]
    val_mth_cols = [
        (i, str(h).strip())
        for i, h in enumerate(headers)
        if h and str(h).strip().upper().startswith("VAL MTH ")
    ]
    val_mat_cols.sort(key=lambda x: parse_period_from_header(x[1])[0])
    val_mth_cols.sort(key=lambda x: parse_period_from_header(x[1])[0])

    i_mat_cur, h_mat_cur = val_mat_cols[-1]
    i_mat_prev, _ = val_mat_cols[-2]
    i_mth_cur, _ = val_mth_cols[-1]
    latest_period_iso, _ = parse_period_from_header(h_mat_cur)

    mol_agg = defaultdict(
        lambda: {
            "matCur": 0.0,
            "matPrev": 0.0,
            "mthCur": 0.0,
            "firstDol": None,
            "comps": defaultdict(
                lambda: {
                    "matCur": 0.0,
                    "matPrev": 0.0,
                    "mthCur": 0.0,
                    "skuCount": 0,
                    "firstDol": None,
                }
            ),
        }
    )

    for r in rows_iter:
        mol = r[i_mol]
        if not mol:
            continue
        mol = str(mol).strip()
        comp = str(r[i_comp]).strip() if r[i_comp] else "UNKNOWN"
        mat_cur = float(r[i_mat_cur]) if isinstance(r[i_mat_cur], (int, float)) else 0.0
        mat_prev = float(r[i_mat_prev]) if isinstance(r[i_mat_prev], (int, float)) else 0.0
        mth_cur = float(r[i_mth_cur]) if isinstance(r[i_mth_cur], (int, float)) else 0.0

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

        ca = ma["comps"][comp]
        ca["matCur"] += mat_cur
        ca["matPrev"] += mat_prev
        ca["mthCur"] += mth_cur
        if mat_cur > 0:
            ca["skuCount"] += 1
            if row_dol and (ca["firstDol"] is None or row_dol < ca["firstDol"]):
                ca["firstDol"] = row_dol

    if not HAS_CALAMINE:
        wb.close()

    data = []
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
SKIP_SHEETS = {"SUMMARY", "FIND PIF", "FIND BRAND", "NAMES", "BACKUP NAMES", "PIVOT", "NPD-TRACKER", "DEVELOPMENT COST AND DCGI REGIS"}


def extract_exclude_records_from_file(path):
    fname = os.path.basename(path)
    records = []
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)

    # Specialized handling for multi-row grouped files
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

    # Generic auto-detection across all sheets (works for existing AND any newly added Excel files!)
    for sname in wb.sheetnames:
        if sname.strip().upper() in SKIP_SHEETS:
            continue
        ws = wb[sname]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue

        # Search first 10 rows for header row containing molecule/composition/generic/ingredient columns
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
            # Fallback for headerless sheets (e.g. PIF.xlsm Sheet1): scan string cells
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
