#!/usr/bin/env python3
"""
main.py - Student result generator (auto-detect subject names)

Key improvements:
- Detects subject names from input file headers (e.g., "English_TheoryTotal", "Math_TheoryObt", "Art_Grade")
  and uses that exact list when filling the template, preserving input order.
- Falls back to mapping.json subject_names only if detection fails.
- All other behavior preserved: group by Class+Section, rank per group, default template,
  outputs to output/<Class>/<Section>/, image insertion, LibreOffice PDF conversion.
"""

import json
import subprocess
import traceback
from pathlib import Path
from typing import Dict, Any, List, Tuple
from datetime import datetime
import re

import pandas as pd
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.worksheet.page import PageMargins
from openpyxl.utils import get_column_letter

# -------------------------
# Utilities
# -------------------------
def now():
    from datetime import datetime
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

def log(msg: str):
    print(f"[{now()}] {msg}")

def safe_number(x):
    if x is None:
        return None
    s = str(x).strip()
    if s == "" or s.upper() == "AB":
        return None
    try:
        return int(float(s))
    except Exception:
        return None

def write_cell(ws, addr: str, value):
    ws[addr] = value

def cell(col: str, row: int) -> str:
    return f"{col}{row}"

def convert_xlsx_to_pdf(xlsx_path: Path, out_dir: Path):
    try:
        cmd = [
            "libreoffice",
            "--headless",
            "--convert-to", "pdf",
            "--outdir", str(out_dir),
            str(xlsx_path)
        ]
        subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120)
    except Exception as e:
        raise RuntimeError(f"PDF conversion failed for {xlsx_path.name}: {e}")

# -------------------------
# Mapping load and template resolution (always default)
# -------------------------
def load_mapping(base: Path) -> Dict[str, Any]:
    cfg = base / "config" / "mapping.json"
    if not cfg.exists():
        raise FileNotFoundError("config/mapping.json not found.")
    return json.loads(cfg.read_text(encoding="utf-8"))

def resolve_template_for_class(mapping: Dict[str, Any], class_val: str, section_val: str) -> Path:
    base = Path.cwd()
    default = mapping.get("template_path", "templates/Result_Template.xlsx")
    return base / default

# -------------------------
# NEW: Infer subject names from dataframe columns
# -------------------------
_SUBJECT_SUFFIXES = [
    "_TheoryTotal", "_OralTotal", "_TheoryObt", "_OralObt", "_Grade"
]

def infer_subject_names_from_columns(columns: List[str]) -> List[str]:
    """
    Inspect the ordered list of dataframe columns (left-to-right) and return an ordered list
    of subject base names inferred from any column matching the suffix patterns above.
    Example: columns contain "English_TheoryTotal" and "English_TheoryObt" -> 'English' is inferred.
    Preserves first-seen order.
    """
    seen = []
    pattern = re.compile(r"^(.+?)_(" + "|".join(s.strip('_') for s in _SUBJECT_SUFFIXES) + r")$", re.IGNORECASE)
    for col in columns:
        if not isinstance(col, str):
            continue
        m = pattern.match(col.strip())
        if m:
            subj = m.group(1).strip()
            if subj not in seen:
                seen.append(subj)
    return seen

# -------------------------
# Subject analysis
# -------------------------
def analyze_subjects_from_df(df: pd.DataFrame, subject_names: List[str]) -> Dict[str, Dict[str, Any]]:
    cols = set(df.columns.astype(str))
    info = {}
    for subj in subject_names:
        grade_col = f"{subj}_Grade"
        th_total = f"{subj}_TheoryTotal"
        or_total = f"{subj}_OralTotal"
        th_obt = f"{subj}_TheoryObt"
        or_obt = f"{subj}_OralObt"
        grade_only = grade_col in cols
        info[subj] = {
            "grade_only": grade_only,
            "th_total_col": th_total if th_total in cols else None,
            "or_total_col": or_total if or_total in cols else None,
            "th_obt_col": th_obt if th_obt in cols else None,
            "or_obt_col": or_obt if or_obt in cols else None,
            "grade_col": grade_col if grade_col in cols else None
        }
    return info

# -------------------------
# Ranking (per group: Class+Section)
# -------------------------
def compute_ranks_for_group(df_group: pd.DataFrame, subj_info: Dict[str, Any], subject_names: List[str]) -> Dict[int, Dict[str, Any]]:
    scores = []
    for idx, row in df_group.iterrows():
        total_obt = 0
        total_max = 0
        for subj in subject_names:
            info = subj_info.get(subj, {})
            if info.get("grade_only"):
                continue
            tt = safe_number(row.get(info.get("th_total_col"))) if info.get("th_total_col") else None
            ot = safe_number(row.get(info.get("or_total_col"))) if info.get("or_total_col") else None
            to = safe_number(row.get(info.get("th_obt_col"))) if info.get("th_obt_col") else None
            oo = safe_number(row.get(info.get("or_obt_col"))) if info.get("or_obt_col") else None
            if tt:
                total_max += tt
            if ot:
                total_max += ot
            total_obt += (to or 0) + (oo or 0)
        pct = round((total_obt / total_max) * 100, 2) if total_max > 0 else 0.0
        scores.append((idx, pct, total_obt))
    sorted_scores = sorted(scores, key=lambda x: (x[1], x[2]), reverse=True)
    ranks = {}
    last = None
    cur_rank = 0
    for i, (orig_idx, pct, tot) in enumerate(sorted_scores, start=1):
        score = (pct, tot)
        if score != last:
            cur_rank = i
            last = score
        ranks[orig_idx] = {"rank": cur_rank, "percentage": pct, "total_obtained": tot}
    return ranks

# -------------------------
# Fill a student's template
# -------------------------
def fill_template_for_student(mapping: Dict[str, Any], class_override: Dict[str, Any], template_path: Path,
                              student_row: Dict[str, Any], subj_info: Dict[str, Any], subject_names: List[str],
                              index: int, out_base: Path, convert_pdf: bool) -> Tuple[bool, str]:
    """
    Returns (success_flag, message)
    """
    try:
        wb = load_workbook(filename=str(template_path))
        ws = wb.active

        # merged mapping (base + class override)
        m = mapping.copy()
        if class_override:
            m.update(class_override)

        # basic fields
        if m.get("student_name"):
            write_cell(ws, m["student_name"], student_row.get("Name",""))
        if m.get("roll_no"):
            write_cell(ws, m["roll_no"], student_row.get("Roll",""))
        if m.get("class"):
            write_cell(ws, m["class"], student_row.get("Class",""))
        if m.get("section"):
            write_cell(ws, m["section"], student_row.get("Section",""))

        subj_cfg = m["subjects"]
        start_row = int(subj_cfg["start_row"])
        end_row = int(subj_cfg["end_row"])

        grand_total_theory = 0
        grand_total_oral = 0
        grand_obt_theory = 0
        grand_obt_oral = 0

        for i, rownum in enumerate(range(start_row, end_row + 1)):
            if i >= len(subject_names):
                break
            subj = subject_names[i]
            info = subj_info.get(subj, {})
            sc = subj_cfg["subject_col"]
            th_total_c = subj_cfg["theory_total_col"]
            or_total_c = subj_cfg["oral_total_col"]
            th_obt_c = subj_cfg["theory_obt_col"]
            or_obt_c = subj_cfg["oral_obt_col"]
            tot_c = subj_cfg["total_col"]

            # write subject name (this will now be the actual subject name inferred from input)
            write_cell(ws, cell(sc, rownum), subj)

            if info.get("grade_only"):
                grade_col = info.get("grade_col")
                grade_val = student_row.get(grade_col, "") if grade_col else student_row.get(f"{subj}_Grade","")
                write_cell(ws, cell(tot_c, rownum), grade_val)
                continue

            th_total_val = safe_number(student_row.get(info.get("th_total_col"))) if info.get("th_total_col") else None
            or_total_val = safe_number(student_row.get(info.get("or_total_col"))) if info.get("or_total_col") else None
            th_obt_val = safe_number(student_row.get(info.get("th_obt_col"))) if info.get("th_obt_col") else None
            or_obt_val = safe_number(student_row.get(info.get("or_obt_col"))) if info.get("or_obt_col") else None

            if th_total_val is not None:
                write_cell(ws, cell(th_total_c, rownum), th_total_val)
                grand_total_theory += th_total_val
            if or_total_val is not None:
                write_cell(ws, cell(or_total_c, rownum), or_total_val)
                grand_total_oral += or_total_val

            if th_obt_val is not None:
                write_cell(ws, cell(th_obt_c, rownum), th_obt_val)
                grand_obt_theory += th_obt_val
            else:
                write_cell(ws, cell(th_obt_c, rownum), "AB")

            if or_obt_val is not None:
                write_cell(ws, cell(or_obt_c, rownum), or_obt_val)
                grand_obt_oral += or_obt_val
            else:
                write_cell(ws, cell(or_obt_c, rownum), "AB")

            tot_val = (th_obt_val or 0) + (or_obt_val or 0)
            write_cell(ws, cell(tot_c, rownum), tot_val)

        # summary fields
        total_obtained = grand_obt_theory + grand_obt_oral
        max_total = grand_total_theory + grand_total_oral
        pct = round((total_obtained / max_total) * 100, 2) if max_total > 0 else 0.0

        if m.get("total_theory"):
            write_cell(ws, m["total_theory"], grand_total_theory)
        if m.get("total_oral"):
            write_cell(ws, m["total_oral"], grand_total_oral)
        if m.get("obtained_theory"):
            write_cell(ws, m["obtained_theory"], grand_obt_theory)
        if m.get("obtained_oral"):
            write_cell(ws, m["obtained_oral"], grand_obt_oral)
        if m.get("total_obtained"):
            write_cell(ws, m["total_obtained"], total_obtained)
        if m.get("percentage"):
            ws[m["percentage"]] = pct
            ws[m["percentage"]].number_format = "0.00"

        # rank
        if m.get("rank") and student_row.get("__computed_rank") is not None:
            write_cell(ws, m["rank"], student_row.get("__computed_rank"))

        # page setup & images
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.5, bottom=0.5)
        try:
            logo_path = Path("templates/logo.png")
            stamp_path = Path("templates/stamp.png")
            if logo_path.exists():
                ws.add_image(XLImage(str(logo_path)), "A1")
            if stamp_path.exists():
                ws.add_image(XLImage(str(stamp_path)), "E31")
        except Exception as e:
            log(f"Warning: image insertion failed for student {student_row.get('Name')} - {e}")

        # save to output/Class/Section/
        cls = student_row.get("Class","UnknownClass")
        sec = student_row.get("Section","UnknownSection")
        out_dir = out_base / str(cls) / str(sec)
        out_dir.mkdir(parents=True, exist_ok=True)
        name_for_file = (student_row.get("Name") or f"student_{index}").replace(" ", "_")
        roll = str(student_row.get("Roll", index))
        out_xlsx = out_dir / f"{roll}_{name_for_file}.xlsx"
        wb.save(str(out_xlsx))

        # convert to PDF but don't fail the whole job on PDF errors
        if convert_pdf:
            try:
                convert_xlsx_to_pdf(out_xlsx, out_dir)
            except Exception as e:
                log(f"Warning: PDF conversion failed for {out_xlsx.name}: {e}")

        return True, f"Saved: {out_xlsx}"

    except Exception as e:
        tb = traceback.format_exc()
        return False, f"Error writing student {student_row.get('Name','?')}: {e}\n{tb}"

# -------------------------
# Main flow
# -------------------------
def main():
    global out_base  # used inside fill function
    base = Path.cwd()
    try:
        mapping = load_mapping(base)
    except Exception as e:
        log(f"Fatal: could not load mapping.json: {e}")
        return

    input_dir = base / "input"
    out_base = base / mapping.get("output_dir", "output")
    out_base.mkdir(parents=True, exist_ok=True)

    # find input files (process all)
    input_files = sorted(list(input_dir.glob("students*.xlsx")) + list(input_dir.glob("students*.csv")))
    if not input_files:
        log("❌ No input files found in input/ (students*.xlsx or students*.csv).")
        return

    overall_summary = {
        "files_processed": 0,
        "groups_processed": 0,
        "students_written": 0,
        "errors": []
    }

    for input_file in input_files:
        overall_summary["files_processed"] += 1
        log(f"Processing input file: {input_file.name}")
        try:
            if input_file.suffix.lower() in (".xlsx", ".xls"):
                df = pd.read_excel(input_file, dtype=object)
            else:
                df = pd.read_csv(input_file, dtype=object)
            df.columns = [str(c) for c in df.columns]
        except Exception as e:
            tb = traceback.format_exc()
            overall_summary["errors"].append(f"Failed to read {input_file.name}: {e}\n{tb}")
            log(f"Error: failed to read {input_file.name}: {e}")
            continue

        # validate required columns (Class and Section)
        if "Class" not in df.columns or "Section" not in df.columns:
            msg = f"Input {input_file.name} missing 'Class' or 'Section' column."
            overall_summary["errors"].append(msg)
            log("Error: " + msg)
            continue

        # Attempt to infer subject names from the input file headers (preferred).
        inferred_subjects = infer_subject_names_from_columns(df.columns.tolist())
        if inferred_subjects:
            log(f"  Inferred subjects (from file): {inferred_subjects}")
        else:
            log("  No subjects inferred from file headers; using mapping.json subject_names (fallback).")

        # group by Class+Section
        grouped = df.groupby(["Class","Section"], dropna=False)
        for (cls_val, sec_val), group_df in grouped:
            overall_summary["groups_processed"] += 1
            try:
                group_df = group_df.copy()
                log(f"  Group: Class={cls_val} Section={sec_val} rows={len(group_df)}")

                class_overrides = mapping.get("overrides", {}).get(str(cls_val), {})
                template_path = resolve_template_for_class(mapping, str(cls_val), str(sec_val))
                if not template_path.exists():
                    log(f"  Warning: default template not found at {template_path}. Skipping this group.")
                    overall_summary["errors"].append(f"Template not found for group {cls_val}-{sec_val}: {template_path}")
                    continue

                # Choose subject_names: inferred (global for file) -> per-class override -> mapping base
                subject_names = inferred_subjects if inferred_subjects else class_overrides.get("subject_names", mapping.get("subject_names", []))
                # If class override exists and inferred_subjects non-empty, prefer inferred_subjects (they reflect actual file)

                if not subject_names:
                    log(f"  Warning: no subject names determined for group {cls_val}-{sec_val}; skipping.")
                    overall_summary["errors"].append(f"No subject names for group {cls_val}-{sec_val}")
                    continue

                subj_info = analyze_subjects_from_df(group_df, subject_names)
                ranks = compute_ranks_for_group(group_df, subj_info, subject_names)

                convert_pdf = bool(mapping.get("convert_to_pdf", True))

                # per-student processing in this group
                for idx, row in group_df.iterrows():
                    try:
                        student_row = {k: ("" if pd.isna(v) else v) for k, v in row.items()}
                        if idx in ranks:
                            student_row["__computed_rank"] = ranks[idx]["rank"]
                            student_row["__computed_percentage"] = ranks[idx]["percentage"]
                        else:
                            student_row["__computed_rank"] = None

                        ok, msg = fill_template_for_student(mapping, class_overrides, template_path, student_row, subj_info, subject_names, idx+1, out_base, convert_pdf)
                        if ok:
                            overall_summary["students_written"] += 1
                            log(f"    {msg}")
                        else:
                            overall_summary["errors"].append(msg)
                            log(f"    ERROR: {msg}")
                    except Exception as e:
                        tb = traceback.format_exc()
                        overall_summary["errors"].append(f"Unexpected error for student row {idx} in {cls_val}-{sec_val}: {e}\n{tb}")
                        log(f"    Unexpected error for student row {idx}: {e}")
                        continue

            except Exception as e:
                tb = traceback.format_exc()
                overall_summary["errors"].append(f"Group-level error for {cls_val}-{sec_val}: {e}\n{tb}")
                log(f"  ERROR processing group {cls_val}-{sec_val}: {e}")
                continue

    # Summary
    log("Processing complete.")
    log(f"Files processed: {overall_summary['files_processed']}")
    log(f"Groups processed: {overall_summary['groups_processed']}")
    log(f"Student files written: {overall_summary['students_written']}")
    if overall_summary["errors"]:
        log("Errors encountered:")
        for e in overall_summary["errors"]:
            print(e)
    else:
        log("No errors encountered.")

if __name__ == "__main__":
    main()
