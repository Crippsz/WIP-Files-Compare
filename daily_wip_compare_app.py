#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Daily WIP compare app.

- Finds "first docs" (MMS) by presence of headers: Product Description + Ticket Number
- Finds "second file" (PRMS) by presence of sheet: WIP Bin MovementDetails 11
- Imports Work Order for both MMS and PRMS
- Outputs 6 tabs: MMS Files, PRMS File, MMS vs PRMS, Summary, Unmatched MMS WIPS, Unmatched PRMS
"""

import os
import re
import argparse
import math
from datetime import datetime
import pandas as pd

try:
    import xlsxwriter  # noqa: F401
except ModuleNotFoundError:
    raise SystemExit("XlsxWriter is required. Install with:  py -m pip install XlsxWriter")

DEFAULT_SECOND_SHEET_NAME = "WIP Bin MovementDetails 11"
DEFAULT_OUTPUT_FILE = "compiled_output_daily.xlsx"
FIRST_DOC_REQUIRED = ["Product Description", "Ticket Number"]
FIRST_DOC_OPTIONAL = ["Work Order"]
SECOND_DOC_COLUMNS = ["Product Description", "Lot Desc", "Transaction code", "Work Order"]
ALIASES = {
    "Product Description": [
        "Product Description", "Product", "Prod Desc", "Prod Description",
        "Item Description", "Material Description"
    ],
    "Ticket Number": [
        "Ticket Number", "Ticket", "Ticket No", "Ticket #", "TicketNum", "TicketNumber"
    ],
    "Lot Desc": [
        "Lot Desc", "Lot Description", "Lot Desc.", "Lot", "Lot Description/Number"
    ],
    "Transaction code": [
        "Transaction code", "Transaction Code", "Trans code", "Trans Code",
        "TX Code", "Transaction"
    ],
    "Work Order": [
        "Work Order", "Work Ordered", "Workorder", "Work-Order",
        "WO", "WO No", "WO Number",
        "Work Order No", "Work Order #", "Work Order Number",
        "Order No", "Order Number",
        "MO", "MO No", "MO Number", "Manufacturing Order",
        "Job", "Job No", "Job Number",
        "TransactionReference", "'TransactionReference", "Transaction Reference", "'Transaction Reference",
    ],
}


def normalize_header(col) -> str:
    if col is None:
        return ""
    c = str(col)
    c = re.sub(r"^'+", "", c)
    c = c.strip().strip('"').strip("'")
    c = re.sub(r"\s+", " ", c)
    return c.lower()


def find_columns(df: pd.DataFrame, wanted_cols):
    norm_map = {actual: normalize_header(actual) for actual in df.columns}
    inverse = {}
    for actual, normed in norm_map.items():
        inverse.setdefault(normed, []).append(actual)

    def try_resolve_one(target_name):
        t_norm = normalize_header(target_name)
        if t_norm in inverse:
            return inverse[t_norm][0]
        t_simple = re.sub(r"[\s\-_]+", "", t_norm)
        for k in inverse.keys():
            if re.sub(r"[\s\-_]+", "", k) == t_simple:
                return inverse[k][0]
        for alias in ALIASES.get(target_name, []):
            a_norm = normalize_header(alias)
            if a_norm in inverse:
                return inverse[a_norm][0]
            a_simple = re.sub(r"[\s\-_]+", "", a_norm)
            for k in inverse.keys():
                if re.sub(r"[\s\-_]+", "", k) == a_simple:
                    return inverse[k][0]
        return None

    result = {}
    for w in wanted_cols:
        resolved = try_resolve_one(w)
        if resolved is not None:
            result[w] = resolved
    return result


def extract_firstdoc_from_workbook(path):
    out = []
    try:
        xls = pd.ExcelFile(path, engine="openpyxl")
    except Exception:
        return out

    for sheet in xls.sheet_names:
        try:
            df = pd.read_excel(path, sheet_name=sheet, engine="openpyxl")
            if df.empty:
                continue
            mapping_req = find_columns(df, FIRST_DOC_REQUIRED)
            if len(mapping_req) == len(FIRST_DOC_REQUIRED):
                mapping_opt = find_columns(df, FIRST_DOC_OPTIONAL)
                cols_actual = [mapping_req[c] for c in FIRST_DOC_REQUIRED]
                for col in FIRST_DOC_OPTIONAL:
                    if col in mapping_opt:
                        cols_actual.append(mapping_opt[col])
                    else:
                        df[col] = pd.NA
                        cols_actual.append(col)
                sub = df[cols_actual].copy()
                sub.columns = FIRST_DOC_REQUIRED + FIRST_DOC_OPTIONAL
                out.append((sub, os.path.basename(path), sheet))
        except Exception:
            continue
    return out


def find_candidate_second_files(files, sheet_name):
    cands = []
    for f in files:
        try:
            xls = pd.ExcelFile(f, engine="openpyxl")
            if sheet_name in xls.sheet_names:
                cands.append(f)
        except Exception:
            pass
    return cands


def extract_baseline(path, sheet_name):
    try:
        df = pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl")
    except Exception:
        return pd.DataFrame(columns=SECOND_DOC_COLUMNS), os.path.basename(path), sheet_name
    mapping = find_columns(df, SECOND_DOC_COLUMNS)
    cols_actual = []
    for col in SECOND_DOC_COLUMNS:
        if col in mapping:
            cols_actual.append(mapping[col])
        else:
            df[col] = pd.NA
            cols_actual.append(col)
    sub = df[cols_actual].copy()
    sub.columns = SECOND_DOC_COLUMNS
    return sub, os.path.basename(path), sheet_name


def ticket_last5(x):
    if pd.isna(x):
        return None
    s = re.sub(r"\D", "", str(x))
    if not s:
        return None
    return s[-5:] if len(s) >= 5 else s.zfill(5)


def lot_last5(x):
    if pd.isna(x):
        return None
    nums = re.findall(r"(\d+)", str(x))
    if not nums:
        return None
    tail = nums[-1]
    return tail[-5:] if len(tail) >= 5 else tail.zfill(5)


def digits_only(x):
    if pd.isna(x):
        return ""
    return re.sub(r"\D", "", str(x))


def normalize_wo(x):
    if pd.isna(x):
        return None
    s = str(x).strip()
    s = re.sub(r"^'+", "", s)
    if s == "":
        return None
    s = s.lower()
    s = re.sub(r"[ \-]+", "", s)
    return s


def normalize_desc(x):
    if pd.isna(x):
        return None
    s = str(x).strip()
    s = re.sub(r"^'+", "", s)
    if s == "":
        return None
    s = s.lower()
    s = re.sub(r"\s+", " ", s)
    return s


def calc_col_widths(df: pd.DataFrame, min_width=10, max_width=60, padding=1.2):
    widths = []
    for col in df.columns:
        max_len = len(str(col))
        if len(df):
            series = df[col]
            def cell_len(v):
                if pd.isna(v):
                    return 0
                text = str(v)
                return max((len(line) for line in text.splitlines()), default=0)
            series_max = series.map(cell_len).max()
            if pd.notna(series_max):
                max_len = max(max_len, int(series_max))
        width = max(min_width, min(int(math.ceil(max_len * padding)), max_width))
        widths.append(width)
    return widths


def build_outputs(input_dir, output_file, second_sheet_name, keep_traceability=True):
    files = [
        os.path.join(input_dir, f)
        for f in os.listdir(input_dir)
        if f.lower().endswith(".xlsx") and not f.startswith("~$")
           and os.path.isfile(os.path.join(input_dir, f))
    ]

    firstdoc_items = []
    for f in files:
        firstdoc_items.extend(extract_firstdoc_from_workbook(f))

    if firstdoc_items:
        frames_all = []
        for df, src_file, src_sheet in firstdoc_items:
            temp = df.copy()
            if keep_traceability:
                temp["__source_file"] = src_file
                temp["__sheet"] = src_sheet
            frames_all.append(temp)
        first_view_all = pd.concat(frames_all, ignore_index=True)
    else:
        first_view_all = pd.DataFrame(columns=FIRST_DOC_REQUIRED + FIRST_DOC_OPTIONAL)

    if not first_view_all.empty:
        first_view = first_view_all.copy()
        first_view["_digits"] = first_view["Ticket Number"].apply(digits_only)
        first_view = first_view[first_view["_digits"].str.fullmatch(r"\d{5}", na=False)]
        first_view.drop(columns="_digits", inplace=True)
    else:
        first_view = first_view_all.copy()

    baseline_df = pd.DataFrame(columns=SECOND_DOC_COLUMNS)
    baseline_src_file, baseline_src_sheet = None, None
    cands = find_candidate_second_files(files, second_sheet_name)
    if cands:
        cands.sort(key=lambda x: os.path.getmtime(x), reverse=True)
        chosen = cands[0]
        baseline_df, baseline_src_file, baseline_src_sheet = extract_baseline(chosen, second_sheet_name)

    if baseline_src_file is not None:
        baseline_df["__source_file"] = baseline_src_file
        baseline_df["__sheet"] = baseline_src_sheet

    ticket_vs = first_view.copy()
    if not ticket_vs.empty:
        ticket_vs["Ticket_Last5"] = ticket_vs["Ticket Number"].apply(ticket_last5)

    base_calc = baseline_df.copy()
    if not base_calc.empty:
        base_calc["Lot_Last5"] = base_calc["Lot Desc"].apply(lot_last5)

    matched_baseline_indices = set()
    lookup = (
        {row["Lot_Last5"]: idx for idx, row in base_calc.dropna(subset=["Lot_Last5"]).iterrows()}
        if not base_calc.empty else {}
    )

    matches, lots, prods, txcodes, workorders = [], [], [], [], []
    for t in ticket_vs.get("Ticket_Last5", []):
        if t in lookup:
            i = lookup[t]
            matched_baseline_indices.add(i)
            matches.append(True)
            lots.append(base_calc.at[i, "Lot Desc"])
            prods.append(base_calc.at[i, "Product Description"])
            txcodes.append(base_calc.at[i, "Transaction code"] if "Transaction code" in base_calc.columns else None)
            workorders.append(base_calc.at[i, "Work Order"] if "Work Order" in base_calc.columns else None)
        else:
            matches.append(False)
            lots.append(None)
            prods.append(None)
            txcodes.append(None)
            workorders.append(None)

    if not ticket_vs.empty:
        ticket_vs["Match_to_Baseline"] = matches
        ticket_vs["Matched Lot Desc"] = lots
        ticket_vs["Matched Product Description"] = prods
        ticket_vs["Matched Transaction code"] = txcodes
        ticket_vs["Matched Work Order"] = workorders
        ticket_vs["__baseline_source_file"] = baseline_src_file
        ticket_vs["__baseline_sheet"] = baseline_src_sheet
        unmatched_mms = ticket_vs[~ticket_vs["Match_to_Baseline"]].copy()
    else:
        ticket_vs = pd.DataFrame(columns=list(first_view.columns) + [
            "Ticket_Last5", "Match_to_Baseline",
            "Matched Lot Desc", "Matched Product Description", "Matched Transaction code", "Matched Work Order",
            "__baseline_source_file", "__baseline_sheet"
        ])
        unmatched_mms = ticket_vs.copy()

    if not baseline_df.empty:
        prms_unmatched_by_ticket = baseline_df.loc[~baseline_df.index.isin(matched_baseline_indices)].copy()
    else:
        prms_unmatched_by_ticket = pd.DataFrame(columns=list(baseline_df.columns))

    if not first_view_all.empty:
        mms_desc_norm_set = set(first_view_all["Product Description"].map(normalize_desc).dropna().unique().tolist())
        mms_wo_norm_set = set(first_view_all["Work Order"].map(normalize_wo).dropna().unique().tolist())
    else:
        mms_desc_norm_set = set()
        mms_wo_norm_set = set()

    if not prms_unmatched_by_ticket.empty and mms_desc_norm_set and mms_wo_norm_set:
        prms_unmatched_by_ticket["_desc_norm"] = prms_unmatched_by_ticket["Product Description"].map(normalize_desc)
        prms_unmatched_by_ticket["_wo_norm"] = prms_unmatched_by_ticket["Work Order"].map(normalize_wo)
        unmatched_prms = prms_unmatched_by_ticket[
            prms_unmatched_by_ticket["_desc_norm"].isin(mms_desc_norm_set)
            & prms_unmatched_by_ticket["_wo_norm"].isin(mms_wo_norm_set)
        ].copy()
        unmatched_prms.drop(columns=["_desc_norm", "_wo_norm"], inplace=True, errors="ignore")
    else:
        unmatched_prms = pd.DataFrame(columns=list(baseline_df.columns))

    total = len(ticket_vs)
    matched = int(ticket_vs["Match_to_Baseline"].sum()) if total else 0
    summary = pd.DataFrame({
        "Metric": [
            "Total MMS Files",
            "Matched MMS to PRMS",
            "Unmatched MMS",
            "Unmatched PRMS",
            "Build Time"
        ],
        "Value": [
            total,
            matched,
            len(unmatched_mms),
            len(unmatched_prms),
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ]
    })

    with pd.ExcelWriter(output_file, engine="xlsxwriter") as writer:
        first_view_all.to_excel(writer, sheet_name="MMS Files", index=False)
        baseline_df.to_excel(writer, sheet_name="PRMS File", index=False)
        ticket_vs.to_excel(writer, sheet_name="MMS vs PRMS", index=False)
        summary.to_excel(writer, sheet_name="Summary", index=False)
        unmatched_mms.to_excel(writer, sheet_name="Unmatched MMS WIPS", index=False)
        unmatched_prms.to_excel(writer, sheet_name="Unmatched PRMS", index=False)

        for df, sheet in [
            (first_view_all, "MMS Files"),
            (baseline_df, "PRMS File"),
            (ticket_vs, "MMS vs PRMS"),
            (summary, "Summary"),
            (unmatched_mms, "Unmatched MMS WIPS"),
            (unmatched_prms, "Unmatched PRMS"),
        ]:
            ws = writer.sheets[sheet]
            widths = calc_col_widths(df, min_width=10, max_width=60, padding=1.2)
            for col_idx, width in enumerate(widths):
                ws.set_column(col_idx, col_idx, width)
            nrows, ncols = (len(df), len(df.columns))
            if ncols > 0:
                ws.freeze_panes(1, 0)
                ws.autofilter(0, 0, max(nrows, 1), ncols - 1)

    return output_file


def parse_args():
    parser = argparse.ArgumentParser(description="Build WIP comparison workbook (daily).")
    parser.add_argument("-i", "--input-dir", default=".", help="Folder containing source .xlsx files")
    parser.add_argument("-o", "--output-file", default=DEFAULT_OUTPUT_FILE, help="Output workbook path")
    parser.add_argument("-s", "--second-sheet-name", default=DEFAULT_SECOND_SHEET_NAME, help="Sheet name used to identify PRMS files")
    parser.add_argument("--no-trace", action="store_true", help="Skip trace columns in output")
    parser.add_argument("--gui", action="store_true", help="Launch a simple GUI for selecting input/output")
    return parser.parse_args()


def run_cli():
    args = parse_args()
    if args.gui:
        run_gui()
        return
    output_file = build_outputs(
        input_dir=args.input_dir,
        output_file=args.output_file,
        second_sheet_name=args.second_sheet_name,
        keep_traceability=not args.no_trace,
    )
    print(f"Done. Wrote {output_file}")


def run_gui():
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
    except ImportError:
        raise SystemExit("Tkinter is not available in this Python environment.")

    root = tk.Tk()
    root.title("Daily WIP Compare")
    root.resizable(False, False)

    def choose_input_dir():
        selected = filedialog.askdirectory(title="Select input folder")
        if selected:
            input_dir_var.set(selected)

    def choose_output_file():
        selected = filedialog.asksaveasfilename(
            title="Save output workbook",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*")],
            initialfile=DEFAULT_OUTPUT_FILE,
        )
        if selected:
            output_file_var.set(selected)

    def run_action():
        input_dir = input_dir_var.get().strip()
        output_file = output_file_var.get().strip()
        sheet_name = sheet_name_var.get().strip() or DEFAULT_SECOND_SHEET_NAME
        if not input_dir or not os.path.isdir(input_dir):
            messagebox.showerror("Input folder required", "Please select a valid input folder.")
            return
        if not output_file:
            messagebox.showerror("Output file required", "Please select a valid output file path.")
            return
        try:
            result = build_outputs(input_dir, output_file, sheet_name)
            messagebox.showinfo("Success", f"Wrote {result}")
        except Exception as exc:
            messagebox.showerror("Error", f"Failed to build workbook:\n{exc}")

    input_dir_var = tk.StringVar(value=os.getcwd())
    output_file_var = tk.StringVar(value=os.path.join(os.getcwd(), DEFAULT_OUTPUT_FILE))
    sheet_name_var = tk.StringVar(value=DEFAULT_SECOND_SHEET_NAME)

    frame = tk.Frame(root, padx=12, pady=12)
    frame.grid(row=0, column=0, sticky="nsew")

    tk.Label(frame, text="Input folder:").grid(row=0, column=0, sticky="w")
    tk.Entry(frame, textvariable=input_dir_var, width=50).grid(row=1, column=0, columnspan=2, sticky="we", padx=(0, 4))
    tk.Button(frame, text="Browse…", command=choose_input_dir).grid(row=1, column=2)

    tk.Label(frame, text="Output workbook:").grid(row=2, column=0, sticky="w", pady=(10, 0))
    tk.Entry(frame, textvariable=output_file_var, width=50).grid(row=3, column=0, columnspan=2, sticky="we", padx=(0, 4))
    tk.Button(frame, text="Browse…", command=choose_output_file).grid(row=3, column=2)

    tk.Label(frame, text="PRMS sheet name:").grid(row=4, column=0, sticky="w", pady=(10, 0))
    tk.Entry(frame, textvariable=sheet_name_var, width=50).grid(row=5, column=0, columnspan=3, sticky="we")

    tk.Button(frame, text="Build workbook", command=run_action, width=40).grid(row=6, column=0, columnspan=3, pady=(14, 0))

    root.mainloop()


if __name__ == "__main__":
    run_cli()
