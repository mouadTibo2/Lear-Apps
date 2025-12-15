import ttkbootstrap as tb
from ttkbootstrap.constants import *
from tkinter import X, BOTH, LEFT, TOP, BOTTOM, Y
from tkinter import Toplevel, ttk, filedialog, messagebox
import threading
import pandas as pd
import os
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment
import numpy as np
import time
import math
import re
import datetime as dt
from tkinter import VERTICAL, HORIZONTAL
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment
from tkinter import StringVar
import os, re
import pandas as pd
from openpyxl.chart import ScatterChart, Reference, Series
from openpyxl.chart.axis import DateAxis
from openpyxl.utils.datetime import to_excel
from tkinter import filedialog
import matplotlib.pyplot as plt

# ------------------main processes -------------------------------------------------------------------------
# create required Sheets 
def create_sheet(filepath_output):
    try:
        workbook = load_workbook(filename=filepath_output)
    except FileNotFoundError:
        workbook = Workbook()  # Create a new workbook faster
    workbook.save(filepath_output)
    print("\nSheets created successfully!")
# read data for treatement 
def read_sheets(df):
  #print(df)
  # Gamme data        
  Gamme_df = df.get("Gamme data", pd.DataFrame())
  Gamme_df = Gamme_df.dropna(axis=1, how="all")
  # backflush data
  backflush_df = df.get("Backflush data", pd.DataFrame())
  # "Transaction data",
  transaction_df = df.get("Transaction data", pd.DataFrame())
  # cost data
  Cost_df = df.get("Cost data", pd.DataFrame())
  return Gamme_df, backflush_df, transaction_df, Cost_df
# create ucs
def create_UCS(df_cleaned):
    # Identify Deriv/Subassy columns safely
    deriv_columns = [
        col for col in df_cleaned.columns
        if str(col).startswith("Deriv/Subassy") and str(col).strip() != "" and not str(col).startswith("Unnamed")
    ]
        # Define functions for creating each specific DataFrame
    def process_bobin(df):
        #remove "I" and "S" from wire
        df = df[(df["Type"].str.strip() != "I") & (df["Type"].str.strip() != "S")]
        df_bob = pd.DataFrame({
            "Type": "Wire",
            "Deriv/Subassy": df["Deriv/Subassy"],
            "Wire/Tube/Splice": df["Wire/Tube/Splice"],
            "length": pd.to_numeric(df["length"], errors="coerce") / 1000
        })
        df_bob = df_bob.dropna(subset=["Wire/Tube/Splice", "length"])
        df_bob = df_bob[df_bob["Wire/Tube/Splice"].str.strip() != ""]
        return df_bob

    def process_termA(df):
        df_termA = pd.DataFrame({
            "Type": "Terminal A",
            "Deriv/Subassy": df["Deriv/Subassy"],
            "Term A": df["Term A"],
            "Quantity": 1
        })
        df_termA = df_termA.dropna(subset=["Term A"])
        df_termA = df_termA[df_termA["Term A"].str.strip() != ""]
        return df_termA

    def process_termB(df):
        df_termB = pd.DataFrame({
            "Type": "Terminal B",
            "Deriv/Subassy": df["Deriv/Subassy"],
            "Term B": df["Term B"],
            "Quantity": 1
        })
        df_termB = df_termB.dropna(subset=["Term B"])
        df_termB = df_termB[df_termB["Term B"].str.strip() != ""]
        return df_termB

    def process_sealA(df):
        df_sealA = pd.DataFrame({
            "Type": "Seal A",
            "Deriv/Subassy": df["Deriv/Subassy"],
            "Seal A": df["Seal A"],
            "Quantity": 1
        })
        df_sealA = df_sealA.dropna(subset=["Seal A"])
        df_sealA = df_sealA[df_sealA["Seal A"].str.strip() != ""]
        return df_sealA

    def process_sealB(df):
        df_sealB = pd.DataFrame({
            "Type": "Seal B",
            "Deriv/Subassy": df["Deriv/Subassy"],
            "Seal B": df["Seal B"],
            "Quantity": 1
        })
        df_sealB = df_sealB.dropna(subset=["Seal B"])
        df_sealB = df_sealB[df_sealB["Seal B"].str.strip() != ""]
        return df_sealB
    
    print(f"[create_UCS] Melting {len(df_cleaned)} rows across {len(deriv_columns)} columns")

    # Melt the Deriv/Subassy columns
    id_vars = [col for col in df_cleaned.columns if col not in deriv_columns]
    df_melted = pd.melt(
        df_cleaned,
        id_vars=id_vars,
        value_vars=deriv_columns,
        var_name="Deriv/Subassy_Var",
        value_name="Deriv/Subassy"
    ).dropna(subset=["Deriv/Subassy"])

    # Safe wrapper for processing functions
    def safe_process(func, df, name):
        try:
            return func(df)
        except KeyError as e:
            print(f"[{name}] Skipped due to missing column: {e}")
            return pd.DataFrame()

    # Process each part
    bobin_data_f = safe_process(process_bobin, df_melted, "bobin")
    termA_data_f = safe_process(process_termA, df_melted, "termA")
    termB_data_f = safe_process(process_termB, df_melted, "termB")
    sealA_data_f = safe_process(process_sealA, df_melted, "sealA")
    sealB_data_f = safe_process(process_sealB, df_melted, "sealB")

    # Combine all parts
    Types = pd.concat([df["Type"] for df in [bobin_data_f, termA_data_f, termB_data_f, sealA_data_f, sealB_data_f] if not df.empty], ignore_index=True)
    Deriv_Subassy = pd.concat([df["Deriv/Subassy"] for df in [bobin_data_f, termA_data_f, termB_data_f, sealA_data_f, sealB_data_f] if not df.empty], ignore_index=True)
    composant = pd.concat([
        bobin_data_f.get("Wire/Tube/Splice", pd.Series(dtype=str)).astype(str),
        termA_data_f.get("Term A", pd.Series(dtype=str)).astype(str),
        termB_data_f.get("Term B", pd.Series(dtype=str)).astype(str),
        sealA_data_f.get("Seal A", pd.Series(dtype=str)).astype(str),
        sealB_data_f.get("Seal B", pd.Series(dtype=str)).astype(str)
    ], ignore_index=True)
    length_quantity = pd.concat([
        bobin_data_f.get("length", pd.Series(dtype=float)),
        termA_data_f.get("Quantity", pd.Series(dtype=int)),
        termB_data_f.get("Quantity", pd.Series(dtype=int)),
        sealA_data_f.get("Quantity", pd.Series(dtype=int)),
        sealB_data_f.get("Quantity", pd.Series(dtype=int))
    ], ignore_index=True)

    final_data_f = pd.DataFrame({
        "Type": Types,
        "Deriv/Subassy": Deriv_Subassy,
        "Composant": composant,
        "Length/Quantity": length_quantity
    })

    return final_data_f
# treatement
def treatement_v1(backflush_df, transaction_df, Cost_df, ucs_df, dollar_value):
    # --- Helper to clean and convert numeric-looking fields ---
    def clean_numeric(s):
        return (
            s.astype(str)
             .str.strip()
             .str.replace(",", "", regex=False)
             .str.replace(" ", "", regex=False)
             .str.replace(r"^\((.*)\)$", r"-\1", regex=True)
             .pipe(pd.to_numeric, errors="coerce")
             .fillna(0)
        )

    # === 1. Clean core input DataFrames ===
    bf = backflush_df[["Item Number", "Quantity Completed"]].copy()
    tx = transaction_df[["Item Number", "Loc Qty Change"]].copy()

    bf["Item Number"] = bf["Item Number"].astype(str).str.strip().str.upper()
    tx["Item Number"] = tx["Item Number"].astype(str).str.strip().str.upper()

    ucs = ucs_df.copy()
    ucs["Deriv/Subassy"] = ucs["Deriv/Subassy"].astype(str).str.strip().str.upper()
    ucs["Type"] = ucs["Type"].astype(str).str.strip()
    ucs.loc[ucs["Type"].isin(["Terminal A", "Terminal B"]), "Type"] = "Terminal"
    ucs.loc[ucs["Type"].isin(["Seal A", "Seal B"]), "Type"] = "Seal"

    # Convert numerics
    bf["Quantity Completed"] = clean_numeric(bf["Quantity Completed"])
    tx["Loc Qty Change"] = clean_numeric(tx["Loc Qty Change"])

    # === 2. Aggregate backflush & transaction ===
    sum_bf = bf.groupby("Item Number", as_index=False).agg(
        backflush_value=("Quantity Completed", "sum")
    )
    sum_tx = tx.groupby("Item Number", as_index=False).agg(
        transaction=("Loc Qty Change", "sum")
    )

    # === 3. Merge UCS with backflush totals ===
    ucs_bf = (
        pd.merge(
            ucs, sum_bf,
            left_on="Deriv/Subassy",
            right_on="Item Number",
            how="left"
        ).drop(columns=["Item Number"])
    )
    ucs_bf["backflush_value"] = clean_numeric(ucs_bf["backflush_value"])
    if "Length/Quantity" in ucs_bf.columns:
        ucs_bf["Length/Quantity"] = clean_numeric(ucs_bf["Length/Quantity"])
        length_qty = ucs_bf["Length/Quantity"]
    else:
        length_qty = 1

    ucs_bf["Composant"] = ucs_bf["Composant"].astype(str).str.strip().str.upper()

    # Weighted backflush coefficient
    ucs_bf["backflush_coef"] = (
        ucs_bf["backflush_value"] * length_qty
    ).fillna(0)

    # === 4. Aggregate by Composant ===
    comp_agg = (
        ucs_bf.groupby(["Type", "Composant"], as_index=False)
              .agg(backflush_coef=("backflush_coef", "sum"))
    )

    # === 5. Merge with transaction totals ===
    result = pd.merge(
        comp_agg, sum_tx,
        left_on="Composant",
        right_on="Item Number",
        how="left"
    ).drop(columns=["Item Number"])
    result["transaction"] = result["transaction"].fillna(0)

    # === 6. Calculate GAP ===
    # Round both transaction and backflush_coef to 2 decimals to avoid floating residue
    result["transaction"] = result["transaction"].round(2)
    result["backflush_coef"] = result["backflush_coef"].round(2)
    result["GAP"] = (result["transaction"] + result["backflush_coef"]).round(2)
    result["GAP"] = result["GAP"].fillna(0)
    # === 7. Clean & integrate Cost_df ===
    cost_cols = {col.lower().strip(): col for col in Cost_df.columns}
    if "item number" in cost_cols and "cost total" in cost_cols:
        cost_df_norm = Cost_df.copy()
        cost_df_norm.rename(
            columns={
                cost_cols["item number"]: "Item Number",
                cost_cols["cost total"]: "Prix DH"
            },
            inplace=True
        )
        # Force uppercase after trimming spaces
        cost_df_norm["Item Number"] = (
            cost_df_norm["Item Number"]
                .astype(str)
                .str.strip()
                .str.upper()
        )

        # Do the same for result's Composant before merging
        # Clean and normalize data ===
        result["Composant"] = (
            result["Composant"]
            .astype(str)
            .str.strip()
            .str.upper()
        )

        # Keep numeric precision for Prix DH
        cost_df_norm["Prix DH"] = pd.to_numeric(
            cost_df_norm["Prix DH"], errors="coerce"
        ).fillna(0)

        # Full-precision division (same as Excel internally)
        cost_df_norm["Prix Dollar"] = cost_df_norm["Prix DH"] / dollar_value

        #  Merge and cleanup ===
        result = pd.merge(
            result,
            cost_df_norm,
            left_on="Composant",
            right_on="Item Number",
            how="left"
        ).drop(columns=["Item Number"])

        # Ensure numeric precision after merge
        result["Prix DH"] = pd.to_numeric(result["Prix DH"], errors="coerce").fillna(0)
        result["Prix Dollar"] = pd.to_numeric(result["Prix Dollar"], errors="coerce").fillna(0)

        #  Excel-like display format (no fake zeros, no chopped digits) ===
        pd.set_option(
            "display.float_format",
            lambda x: ('%f' % x).rstrip('0').rstrip('.')
        )

        #  Filter unwanted composants ===
        result = result.loc[
            ~result["Composant"].isin(["*---POE---", "NO TERMINAL_"])
        ].reset_index(drop=True)

        # Final column ordering ===
        result = result[[
            "Type", "Composant", "Prix DH", "Prix Dollar",
            "backflush_coef", "transaction", "GAP"
        ]]

        return result, ucs_bf
#export to week master 
def append_to_master_days(df_day, out_dir, day_str, master_name="All_Days_Results.xlsx"):
    os.makedirs(out_dir, exist_ok=True)
    master_csv = os.path.join(out_dir, "_All_Days_Results_data.csv")
    master_xlsx = os.path.join(out_dir, master_name)

    base_cols = ["Type", "Composant", "Prix DH", "Prix Dollar",
                 "backflush_coef", "transaction", "GAP"]
    expected_metrics = ["backflush_coef", "transaction", "GAP"]

    # Warn BEFORE dropping
    unexpected_cols = [c for c in df_day.columns if c not in base_cols]
    if unexpected_cols:
        print(f"Warning: Dropping unexpected columns in df_day: {unexpected_cols}")

    df_day = df_day[[c for c in df_day.columns if c in base_cols]]
    for col in base_cols:
        if col not in df_day.columns:
            df_day[col] = "" if col in ["Type", "Composant"] else 0
    df_day = df_day[["Type", "Composant", "Prix DH", "Prix Dollar"] + expected_metrics]

    # Round day metrics before merge
    for col in expected_metrics + ["Prix DH", "Prix Dollar"]:
        if col in df_day.columns:
            df_day[col] = pd.to_numeric(df_day[col], errors="coerce").round(2)

    # Load master CSV if exists
    if os.path.exists(master_csv):
        master_df = pd.read_csv(master_csv, sep=";")
    else:
        master_df = pd.DataFrame(columns=["Type", "Composant", "Prix DH", "Prix Dollar"])

    # Drop previous columns for this day if re‑running
    master_df = master_df.drop(columns=[c for c in master_df.columns if c.endswith(f"_{day_str}")],
                               errors="ignore")

    valid_prefixes = ["backflush_coef_", "transaction_", "GAP_"]
    valid_static = ["Type", "Composant", "Prix DH", "Prix Dollar", "Total GAP", "Total Prix"]
    master_df = master_df[[c for c in master_df.columns
                           if c in valid_static or any(c.startswith(p) for p in valid_prefixes)]]

    # Rename metrics with day suffix
    df_merge = df_day.rename(columns={
        "backflush_coef": f"backflush_coef_{day_str}",
        "transaction": f"transaction_{day_str}",
        "GAP": f"GAP_{day_str}"
    })

    # Keys for merge
    merge_keys = ["Type", "Composant"]
    for k in merge_keys:
        master_df[k] = master_df.get(k, "").astype(str).str.strip()
        df_merge[k] = df_merge[k].astype(str).str.strip()

    master_df = master_df.drop_duplicates(subset=merge_keys)
    df_merge = df_merge.drop_duplicates(subset=merge_keys)

    # Round pricing columns in both
    for col in ["Prix DH", "Prix Dollar"]:
        if col in df_merge.columns:
            df_merge[col] = pd.to_numeric(df_merge[col], errors="coerce").round(2)
        if col in master_df.columns:
            master_df[col] = pd.to_numeric(master_df[col], errors="coerce").round(2)

    # Merge
    merged_df = pd.merge(
        master_df,
        df_merge[merge_keys + ["Prix DH", "Prix Dollar",
                               f"backflush_coef_{day_str}",
                               f"transaction_{day_str}",
                               f"GAP_{day_str}"]],
        on=merge_keys, how="outer",
        suffixes=("", "_new")
    )

    # Combine _new columns
    for col in ["Prix DH", "Prix Dollar",
                f"backflush_coef_{day_str}",
                f"transaction_{day_str}",
                f"GAP_{day_str}"]:
        new_col = f"{col}_new"
        if new_col in merged_df.columns:
            merged_df[col] = merged_df[col].combine_first(merged_df[new_col])
            merged_df.drop(columns=[new_col], inplace=True)

    # Convert all numeric and round to 2 decimals
    for col in merged_df.columns:
        if col not in merge_keys:
            merged_df[col] = pd.to_numeric(merged_df[col], errors="coerce").fillna(0).round(2)

    # Calculate totals, rounded to 2 decimals
    gap_cols = [c for c in merged_df.columns if c.startswith("GAP_")]
    merged_df["Total GAP"] = merged_df[gap_cols].sum(axis=1).round(2)
    merged_df["Total Prix"] = (merged_df["Total GAP"] * merged_df["Prix Dollar"]).round(2)

    # Save CSV with 2-decimal floats
    merged_df.to_csv(master_csv, sep=";", index=False, float_format="%.2f")

    # ===== Build Excel =====
    wb = Workbook()
    ws = wb.active
    ws.title = "All Days"

    header_row1 = ["UCS", None, None, None, "Total", None]
    header_row2 = ["Type", "Composant", "Prix DH", "Prix Dollar", "Total GAP", "Total Prix"]

    def is_valid_suffix(s):
        return re.fullmatch(r"\d{2}-\d{2}-\d{2}", s) is not None

    day_suffixes = sorted({
        c.split("_", 1)[1]
        for c in merged_df.columns
        if any(c.startswith(p) for p in valid_prefixes) and is_valid_suffix(c.split("_", 1)[1])
    })

    for suffix in day_suffixes:
        header_row1.extend([suffix, None, None])
        header_row2.extend(["backflush_coef", "transaction", "GAP"])

    ws.append(header_row1)
    ws.append(header_row2)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
    ws.merge_cells(start_row=1, start_column=5, end_row=1, end_column=6)

    col_start = 7
    for _ in day_suffixes:
        ws.merge_cells(start_row=1, start_column=col_start, end_row=1, end_column=col_start+2)
        col_start += 3

    # Populate rows
    for _, row in merged_df.iterrows():
        data_row = [
            row["Type"], row["Composant"],
            row["Prix DH"], row["Prix Dollar"],
            row["Total GAP"], row["Total Prix"]
        ]
        for suffix in day_suffixes:
            data_row.extend([
                row.get(f"backflush_coef_{suffix}", 0),
                row.get(f"transaction_{suffix}", 0),
                row.get(f"GAP_{suffix}", 0)
            ])
        ws.append(data_row)

    # Style headers
    bold_center = Font(bold=True)
    align_center = Alignment(horizontal="center", vertical="center")
    for r in (1, 2):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = bold_center
            cell.alignment = align_center

    # Freeze panes
    ws.freeze_panes = "G3"

    # Set number formats
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            header_value = ws.cell(row=2, column=cell.column).value
            if header_value in ["Prix DH", "Prix Dollar", "Total Prix"]:
                if isinstance(cell.value, (int, float)):
                    cell.number_format = "0.00"
            elif isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.00"

    wb.save(master_xlsx)
    return master_xlsx
# --- exportation process
def export_results(writer, Gamme_df, backflush_df, transaction_df, Cost_df, ucs_df, gap_df, ucs_bf,target_date=None, dollar_value=None):
  # Gamme data
  #Gamme_df.to_excel(writer, sheet_name="Gamme data", index=False)
  # gap
  gap_df.to_excel(writer, sheet_name="Gap data", index=False)
  # UCS backfluch
  ucs_bf.to_excel(writer, sheet_name="Ucs bf data", index=False)
  #ucs_df.to_excel(writer, sheet_name="Ucs data", index=False)
  # Backflush data
  #backflush_df.to_excel(writer, sheet_name="Backflush data", index=False)
  # transaction data 
  #transaction_df.to_excel(writer, sheet_name="Transaction data", index=False)
  # Cost data
  #Cost_df.to_excel(writer, sheet_name="Cost data", index=False)
# process timer
def print_processing(interval=10):
  while not stop_processing:
      print("\tProcessing...")
      time.sleep(interval)
# ----------------- main interface -----------------------------------------------------------------------------
# -------------- interface processes -----------------------
# main process
def run_main_process(df, filename, filepath, target_date=None, dollar_value=None):
    global stop_processing

    if df is None:
        print("No data provided from the interface. Cannot proceed.")
        return

    # Build joined filename: filename_targetDate.xlsx
    if target_date:
        # Remove extension if user typed it
        base = os.path.splitext(filename)[0]
        filename = f"{base}_{target_date}.xlsx"
    else:
        if not filename.lower().endswith(".xlsx"):
            filename += ".xlsx"

    # Output directory is exactly what the user selected
    output_dir = filepath or ""
    if output_dir and not os.path.isdir(output_dir):
        os.makedirs(output_dir, exist_ok=True)

    filepath_output = os.path.join(output_dir, filename) if output_dir else filename

    # Initialize workbook/sheet
    create_sheet(filepath_output)

    # Start "processing..." indicator
    stop_processing = False
    processing_thread = threading.Thread(target=print_processing, daemon=True)
    processing_thread.start()

    try:
        # Read & process
        Gamme_df, backflush_df, transaction_df, Cost_df = read_sheets(df)
        ucs_df = create_UCS(Gamme_df)
        gap_df, ucs_bf = treatement_v1(backflush_df, transaction_df, Cost_df, ucs_df, dollar_value)

        # Write results
        with pd.ExcelWriter(filepath_output, engine="openpyxl", mode="w") as writer:
            try:
                export_results(
                    writer, Gamme_df, backflush_df, transaction_df,
                    Cost_df, ucs_df, gap_df, ucs_bf,
                    target_date=target_date, dollar_value=dollar_value
                )
            except TypeError:
                export_results(
                    writer, Gamme_df, backflush_df, transaction_df,
                    Cost_df, ucs_df, gap_df, ucs_bf
                )

        append_to_master_days(gap_df, output_dir, target_date)
        print(f"Export complete: {filepath_output}")

    except Exception as e:
        print(f"Processing failed: {e}")
        import traceback
        traceback.print_exc()
        raise
    finally:
        stop_processing = True
        try:
            processing_thread.join(timeout=1.0)
        except Exception:
            pass
# # Create a modal Toplevel with an indeterminate spinner.
def create_loading_modal(root):
    modal = Toplevel(root)
    modal.title("Please wait…")
    
    # Define the desired modal dimensions
    width, height = 300, 100

    # Get the screen dimensions using the root window
    screen_width = root.winfo_screenwidth()
    screen_height = root.winfo_screenheight()

    # Calculate coordinates to center the modal
    x = (screen_width - width) // 2
    y = (screen_height - height) // 2

    # Set the geometry of the modal (width x height + x_offset + y_offset)
    modal.geometry(f"{width}x{height}+{x}+{y}")
    modal.resizable(False, False)
    modal.transient(root)      # Make sure it stays above the main window
    modal.grab_set()           # Make the modal window modal
    modal.protocol("WM_DELETE_WINDOW", lambda: None)  # Disable manual closing

    # Create and start the indeterminate progress bar
    from tkinter import ttk
    ttk.Label(modal, text="Processing, please wait…", anchor="center").pack(pady=(20, 5))
    pb = ttk.Progressbar(modal, mode="indeterminate")
    pb.pack(fill="x", padx=20, pady=(0, 20))
    pb.start(10)  # update interval in ms

    return modal
# Monitor the worker thread and destroy the modal when done.
def monitor_thread(thread, modal):
    if thread.is_alive():
        modal.after(100, monitor_thread, thread, modal)
    else:
        modal.destroy()
        messagebox.showinfo("Process Completed",
                            "Proceed with the next step!!!.\n")
# global store
df_holder = {}
def make_unique(headers):
    seen, out = {}, []
    for h in headers:
        cnt = seen.get(h, 0)
        key = h if cnt == 0 else f"{h}_{cnt}"
        seen[h] = cnt + 1
        out.append(key)
    return out
# insert data
def insert_excel(page, sheet_key):
    path = filedialog.askopenfilename(
        title=f"Select file for {sheet_key}",
        filetypes=[("Excel/CSV", "*.xlsx *.xls *.csv")]
    )
    if not path:
        messagebox.showinfo("Cancelled", "No file selected. Please try again.")
        return

    try:
        ext = os.path.splitext(path)[1].lower()
        per = getattr(page, "page_size", 50)
        preview_rows = max(per * 10, 1)  # show first 10 pages

        existing = df_holder.get(sheet_key, pd.DataFrame())

        # ----- Loading label -----
        if not hasattr(page, "loading_label"):
            page.loading_label = tb.Label(page, text="", bootstyle="info")
            page.loading_label.pack(fill=X, pady=5)

        def show_loading(text):
            page.loading_label.config(text=text)
            page.loading_label.update_idletasks()

        def hide_loading():
            page.loading_label.config(text="")

        # --- UI update helpers ---
        def _set_preview(df_preview, msg=None):
            def _apply():
                if msg:
                    show_loading(msg)
                page.accumulated_data = df_preview
                page.update_treeview()
            page.after(0, _apply)

        def _set_full(df_full, success_msg):
            def _apply():
                hide_loading()
                page.accumulated_data = df_full
                page.update_treeview()
                messagebox.showinfo("Success", success_msg)
            page.after(0, _apply)

        # --- read small preview ---
        if ext in (".xlsx", ".xls"):
            preview = pd.read_excel(
                path,
                dtype=str,
                engine="openpyxl",
                nrows=preview_rows
            )
        elif ext == ".csv":
            # match full-load settings for delimiter & encoding
            preview = pd.read_csv(path, delimiter=";", engine="python", dtype=str, encoding="latin1")
            pd.set_option('future.no_silent_downcasting', True)  # Enable new behavior
            preview.replace({",": None}, regex=True, inplace=True)
            preview = preview.dropna(axis=1, how="all")
        else:
            raise ValueError(f"Unsupported: {ext}")


        preview_combined = pd.concat([existing, preview], ignore_index=True) if not existing.empty else preview
        _set_preview(preview_combined, msg="Loading full file in background…")

        # --- background full load ---
        def _load_full():
            try:
                if ext in (".xlsx", ".xls"):
                    full = pd.read_excel(path, dtype=str, engine="openpyxl")
                elif ext == ".csv":
                    full = pd.read_csv(path, delimiter =";", dtype=str, low_memory=False, encoding="latin1")

                combined_full = pd.concat([existing, full], ignore_index=True) if not existing.empty else full
                df_holder[sheet_key] = combined_full
                _set_full(combined_full, success_msg=f"Loaded {len(full)} rows into {sheet_key}")
            except Exception as e:
                page.after(0, lambda: messagebox.showerror("Error", f"Failed to load full file: {e}"))
                page.after(0, hide_loading)

        threading.Thread(target=_load_full, daemon=True).start()

    except Exception as e:
        messagebox.showerror("Error", f"Failed to load preview: {e}")
Pages_title = [
        "Home",
        "Gamme data",
        "Backflush data",
        "Transaction data",
        "Cost data",
        "Graph creation"
]
# ----------------- GUI interface --------------------------------------------------------------------------
class MainApp(tb.Window):
    def __init__(self):
        super().__init__(themename="cosmo")
        self.title("Transaction interface")
        self.geometry("1000x800")
        self.minsize(900, 500)

        self.pages = {}
        self.current_page = tb.StringVar(value="Home")

        self.create_widgets()
        self.build_pages()
        self.show_page("Home")
    def create_widgets(self):
      # Top bar (no changes)
      top = tb.Frame(self, padding=10)
      top.pack(fill=X, side=TOP)
      tb.Label(top, text="Transaction analysis", font=("Segoe UI",14,"bold")).pack(side=LEFT)
      tb.Label(top, textvariable=self.current_page, bootstyle=INFO).pack(side=RIGHT)

      # Main split
      main = tb.Frame(self)
      main.pack(fill=BOTH, expand=YES)

      # Sidebar (no changes)
      sidebar = tb.Frame(main, padding=10, bootstyle="secondary")
      sidebar.pack(side=LEFT, fill=Y)
      for page in Pages_title:
          tb.Button(sidebar, text=page, width=18, bootstyle="light",
                    command=lambda p=page: self.show_page(p)
          ).pack(pady=4)

      # CONTENT: remove default padding here
      self.content = tb.Frame(main)    # ← removed padding=10
      self.content.pack(side=LEFT, fill=BOTH, expand=YES)
    # make sure tkcalendar is installed: pip install tkcalendar
    def build_pages(self):
        for page in Pages_title:
            frame = tb.Frame(self.content)

            tb.Label(frame, text=page, font=("Segoe UI", 12, "bold")).pack()

            if page == "Home":
                bf = tb.Frame(frame)
                bf.pack(fill=tb.X, pady=(100, 10))

                today = dt.date.today()

                # --- Target date & Dollar value ---
                meta_frame = tb.Frame(frame)
                meta_frame.pack(fill=tb.X, pady=(5, 10), padx=(20, 10))

                # Target date
                tb.Label(
                    meta_frame, text="Target date (dd-mm-yy):", font=("Arial", 10, "bold")
                ).pack(side=LEFT, padx=(0, 8))

                frame.target_date_var = StringVar(value=today.strftime("%d-%m-%y"))
                frame.target_date_entry = tb.Entry(
                    meta_frame, width=12, textvariable=frame.target_date_var
                )
                frame.target_date_entry.pack(side=LEFT, padx=(0, 20))

                # Dollar current value
                tb.Label(
                    meta_frame, text="Dollar value:", font=("Arial", 10, "bold")
                ).pack(side=LEFT, padx=(0, 8))

                frame.dollar_var = StringVar(value="")
                frame.dollar_entry = tb.Entry(
                    meta_frame, width=12, textvariable=frame.dollar_var
                )
                frame.dollar_entry.pack(side=LEFT)

                # --- Output file fields ---
                input_frame = tb.Frame(frame)
                input_frame.pack(fill=tb.X, pady=(10, 0))

                tb.Label(
                    input_frame,
                    text="Output File Name:",
                    font=("Arial", 10, "bold")
                ).pack(anchor="w", pady=(5, 0), padx=(25, 10))
                frame.filename_entry = tb.Entry(input_frame, width=50)
                frame.filename_entry.pack(fill="x", pady=(5, 10), padx=(20, 10))

                # File path
                path_frame = tb.Frame(input_frame)
                path_frame.pack(fill=tb.X)

                tb.Label(
                    path_frame,
                    text="Output File Path:", font=("Arial", 10, "bold")
                ).pack(anchor="w", pady=(5, 10), padx=(25, 0))

                entry_frame = tb.Frame(path_frame)
                entry_frame.pack(fill=tb.X, pady=(5, 10))

                frame.filepath_entry = tb.Entry(entry_frame, width=42)
                frame.filepath_entry.pack(side=LEFT, pady=(5, 10), padx=(20, 20))

                tb.Button(
                    entry_frame,
                    text="Browse…",
                    bootstyle=SECONDARY,
                    command=self.browse_filepath
                ).pack(side=LEFT, padx=5)

                # Action buttons
                for label, key in [
                    ("Delete old data", "DELETE"),
                    ("Generate my output", "START"),
                    ("Open Output", "OPEN")
                ]:
                    style = DANGER if key == "DELETE" else (PRIMARY if key == "START" else INFO)
                    tb.Button(
                        bf, text=label, bootstyle=style,
                        command=lambda a=key: self.handle_action(a, "Home")
                    ).pack(side=LEFT, expand=True, padx=5)
            
            elif page == "Graph creation":

                bf = tb.Frame(frame)
                bf.pack(fill=tb.X, pady=(100, 10))

                # --- composant reference ---
                meta_frame = tb.Frame(frame)
                meta_frame.pack(fill=tb.X, pady=(5, 10), padx=(20, 10))

                tb.Label(
                    meta_frame, text="Entre part:", font=("Arial", 10, "bold")
                ).pack(anchor="w", padx=(0, 12), pady=(0, 5))

                # Store composant_var on self
                self.composant_var = StringVar(value="")
                composant_entry = tb.Entry(
                    meta_frame, width=50, textvariable=self.composant_var
                )
                composant_entry.pack(anchor="w", pady=(0, 10))

                # --- File selection for graph source ---
                file_frame = tb.Frame(frame)
                file_frame.pack(fill=tb.X, pady=(10, 10), padx=(20, 10))

                tb.Label(
                    file_frame, text="Select source file:", font=("Arial", 10, "bold")
                ).pack(anchor="w", pady=(0, 5))

                # Store on self so all methods can access it
                self.source_file_var = StringVar(value="")

                source_entry = tb.Entry(
                    file_frame, width=50, textvariable=self.source_file_var
                )
                source_entry.pack(side=LEFT, padx=(0, 5))

                tb.Button(
                    file_frame,
                    text="Browse",
                    bootstyle=PRIMARY,
                    command=self.browse_source_file
                ).pack(side=LEFT)

                # --- Create graph button ---
                tb.Button(
                    frame,
                    text="Create my graph",
                    bootstyle=SECONDARY,
                    command=self.create_graph
                ).pack(pady=(50, 10), anchor="center")
            
            else:
                # Treeview + scrollbars
                frame.accumulated_data = pd.DataFrame()
                frame.page_index = 0
                frame.page_size = 50
                frame.max_cols = 20  # show at most 20 columns

                tree = tb.Treeview(frame, bootstyle=INFO, show="headings")
                tree.pack(fill=BOTH, expand=YES)

                vsb = tb.Scrollbar(frame, orient=VERTICAL, command=tree.yview)
                vsb.pack(side="right", fill="y")

                hsb = tb.Scrollbar(frame, orient=HORIZONTAL, command=tree.xview)
                hsb.pack(side="bottom", fill="x")

                tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
                frame.tree = tree

                # updater with paging + 10-page limit, only first max_cols columns visible
                def _updater(f=frame):
                    df = f.accumulated_data
                    per = f.page_size

                    # Calculate total pages but cap to 10
                    pages = min(max(math.ceil(len(df) / per), 1), 10)

                    # Truncate DataFrame to max allowed pages
                    df = df.iloc[:pages * per]

                    # Ensure current index is within bounds
                    idx = min(f.page_index, pages - 1)

                    subset = df.iloc[idx * per: min((idx + 1) * per, len(df))]

                    # Only show up to max_cols columns
                    all_cols = list(subset.columns)
                    visible_cols = all_cols[:getattr(f, "max_cols", 10)]

                    t = f.tree
                    t.delete(*t.get_children())
                    t["columns"] = visible_cols

                    for c in visible_cols:
                        t.heading(c, text=c)
                        t.column(c, width=100, anchor="w", stretch=True)

                    for _, row in subset.iterrows():
                        t.insert("", "end", values=[row.get(c, "") for c in visible_cols])

                    hidden = max(len(all_cols) - len(visible_cols), 0)
                    if hidden > 0:
                        f.page_label.config(
                            text=f"Page {idx + 1}/{pages}  •  Showing {len(visible_cols)} of {len(all_cols)} columns"
                        )
                    else:
                        f.page_label.config(text=f"Page {idx + 1}/{pages}")

                    f.page_index = idx

                frame.update_treeview = _updater

                # pagination controls
                nav = tb.Frame(frame, padding=5)
                nav.pack(fill=X)
                tb.Button(
                    nav, text="« Prev", bootstyle=LIGHT,
                    command=lambda f=frame: self.change_page(f, -1)
                ).pack(side=LEFT, padx=5)
                frame.page_label = tb.Label(nav, text="Page 1/1")
                frame.page_label.pack(side=LEFT, padx=10)
                tb.Button(
                    nav, text="Next »", bootstyle=LIGHT,
                    command=lambda f=frame: self.change_page(f, 1)
                ).pack(side=LEFT, padx=5)

                # Insert/Delete buttons
                bf = tb.Frame(frame, padding=(0, 20))
                bf.pack(fill=X)
                tb.Button(
                    bf, text="Insert", bootstyle=SUCCESS,
                    command=lambda p=page: self.insert_data(p)
                ).pack(side=LEFT, expand=True, padx=5)
                tb.Button(
                    bf, text="Delete", bootstyle=DANGER,
                    command=lambda p=page: self.delete_thispage_data(p)
                ).pack(side=LEFT, expand=True, padx=5)

            self.pages[page] = frame  
    # show pages
    def show_page(self, name):
        self.current_page.set(name)
        for f in self.pages.values():
            f.pack_forget()
        self.pages[name].pack(fill=BOTH, expand=YES)
    #create_graph
    def create_graph(self):
        file_path = self.source_file_var.get().strip()
        composant_val = self.composant_var.get().strip()

        if not composant_val:
            messagebox.showerror("Error", "Please Enter a part.")
            return
        if not file_path:
            messagebox.showerror("Error", "Please select a CSV file first.")
            return

        try:
            # Read CSV with semicolon delimiter
            df = pd.read_csv(file_path, delimiter=';')
            print(df.head())

            # Filter by composant if provided
            if composant_val:
                df = df[df['Composant'] == composant_val]

            if df.empty:
                messagebox.showwarning("No Data", "No matching data found for that part.")
                return

            # Select GAP columns
            gap_cols = [col for col in df.columns if col.startswith("GAP_")]
            if not gap_cols:
                messagebox.showerror("Error", "No GAP columns found in the file.")
                return

            # Aggregate if multiple rows match
            gap_values = df[gap_cols].mean()

            # Calculate stats
            min_gap = gap_values.min()
            max_gap = gap_values.max()
            positive_days = (gap_values > 0).sum()
            negative_days = (gap_values < 0).sum()
            sum_gap = gap_values.sum()

            # Print stats in console
            print(f"Minimum GAP value: {min_gap}")
            print(f"Maximum GAP value: {max_gap}")
            print(f"Positive GAP days: {positive_days}")
            print(f"Negative GAP days: {negative_days}")
            print(f"Sum of GAP values: {sum_gap}")

            # Extract dates from column names
            dates = [col.replace("GAP_", "") for col in gap_cols]

            # Create figure with 2 subplots: line chart + pie chart
            fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 5))

            # --- Line chart ---
            ax1.plot(dates, gap_values, marker='o', label='GAP Value')
            ax1.set_title(
                f"GAP over time for {composant_val or 'All'}\n"
                f"Min: {min_gap} | Max: {max_gap} | Sum: {sum_gap}"
            )
            ax1.set_xlabel("Date")
            ax1.set_ylabel("GAP Value")
            ax1.grid(True)
            ax1.legend()

            # --- Pie chart ---
            labels = ['Positive Days', 'Negative Days']
            sizes = [positive_days, negative_days]
            colors = ['#4CAF50', '#F44336']
            explode = (0.05, 0.05)

            def autopct_count(pct):
                total = sum(sizes)
                if total == 0:
                    return ''
                count = int(round(pct * total / 100.0))
                return f'{count} days'

            if sum(sizes) > 0:
                ax2.pie(
                    sizes,
                    labels=labels,
                    autopct=autopct_count,
                    startangle=90,
                    colors=colors,
                    explode=explode
                )
            else:
                ax2.pie([1], colors=['#CCCCCC'])
                ax2.text(0, 0, 'No positive or negative days',
                        ha='center', va='center', fontsize=10)

            ax2.set_title("Positive vs Negative GAP Days")

        except Exception as e:
            messagebox.showerror("Error", f"Failed to read or plot file:\n{e}")
            return  # stop here if error

        # Always show the figure if no error
        plt.tight_layout()
        plt.show()
        # source_file
    def browse_source_file(self):
        file_path = filedialog.askopenfilename(
            title="Select data file for graph",
            filetypes=[("CSV Files", "*.csv"), ("Excel Files", "*.xlsx;*.xls"), ("All Files", "*.*")]
        )
        if file_path:
            self.source_file_var.set(file_path)

    def change_page(self, frame, delta):
        total = len(frame.accumulated_data)
        per   = frame.page_size
        pages = max(math.ceil(total/per),1)
        frame.page_index = max(0, min(frame.page_index+delta, pages-1))
        frame.update_treeview()

    def browse_filepath(self):
        """Open a directory‐picker and set the filepath_entry."""
        selected = filedialog.askdirectory(
            title="Select Output Folder"
        )
        if selected:
            # optionally ensure trailing slash or backslash
            self.pages["Home"].filepath_entry.delete(0, "end")
            self.pages["Home"].filepath_entry.insert(0, selected)

    def handle_action(self, action, page_name):
        if action=="DELETE" and page_name=="Home":
            self.delete_old_data()
        elif action=="START":
            self.start_analysis()
        elif action=="OPEN":
            self.open_output()
    # --- your ELT stubs ---
    def delete_old_data(self):
        df_holder.clear()
        for pg in Pages_title:
            if pg!="Home":
                f = self.pages[pg]
                f.accumulated_data = pd.DataFrame()
                f.update_treeview()
        messagebox.showinfo("Deleted", "All data cleared.")

    def delete_thispage_data(self, page_name):
        df_holder.pop(page_name, None)
        f = self.pages[page_name]
        f.accumulated_data = pd.DataFrame()
        f.update_treeview()
        messagebox.showinfo("Deleted", f"Cleared {page_name}")

    def insert_data(self, page_name):
        insert_excel(self.pages[page_name], page_name)
    # run main process
    def run_main_process(df, filename, filepath, target_date=None, dollar_value=None):
        global stop_processing

        if df is None:
            print("No data provided from the interface. Cannot proceed.")
            return

        # --- Ensure .xlsx extension ---
        if not filename.endswith(".xlsx"):
            filename += ".xlsx"

        # --- Normalize / default date ---
        if not target_date:
            target_date = dt.date.today().strftime("%d-%m-%y")

        # --- Build output dir: <filepath>/<target_date> ---
        if filepath:
            output_dir = os.path.join(filepath, target_date)
        else:
            output_dir = target_date  # save in current working dir/date folder

        os.makedirs(output_dir, exist_ok=True)

        # --- Final path ---
        filepath_output = os.path.join(output_dir, filename)

        # Initialize workbook/sheet
        create_sheet(filepath_output)

        # Start processing indicator
        stop_processing = False
        processing_thread = threading.Thread(target=print_processing, daemon=True)
        processing_thread.start()

        try:
            # Read data from holder/dict
            Gamme_df, backflush_df, transaction_df, Cost_df = read_sheets(df)
            ucs_df = create_UCS(Gamme_df)

            gap_df, ucs_bf = treatement_v1(
                backflush_df, transaction_df, Cost_df, ucs_df, dollar_value
            )

            # Write results
            with pd.ExcelWriter(filepath_output, engine="openpyxl", mode="w") as writer:
                try:
                    export_results(
                        writer,
                        Gamme_df,
                        backflush_df,
                        transaction_df,
                        Cost_df,
                        ucs_df,
                        gap_df,
                        ucs_bf,
                        target_date=target_date,
                        dollar_value=dollar_value
                    )
                except TypeError:
                    export_results(
                        writer,
                        Gamme_df,
                        backflush_df,
                        transaction_df,
                        Cost_df,
                        ucs_df,
                        gap_df,
                        ucs_bf
                    )

            print(f"Export complete: {filepath_output}")

        except Exception as e:
            print(f"Processing failed: {e}")
            import traceback
            traceback.print_exc()
            raise

        finally:
            stop_processing = True
            try:
                processing_thread.join(timeout=1.0)
            except Exception:
                pass
    # open output
    def open_output(self):
        print("Opening output…")
        home_page = self.pages["Home"]

        filename = home_page.filename_entry.get().strip()
        filepath = home_page.filepath_entry.get().strip()
        user_date = home_page.target_date_var.get().strip()

        # Basic presence check
        if not (filename and filepath and user_date):
            messagebox.showerror(
                "Error",
                "Please specify filename, filepath, and date first!\n"
                "Finish steps before opening the output file."
            )
            return

        # Validate and normalize the date from input
        try:
            date_obj = dt.datetime.strptime(user_date, "%d-%m-%y")
            normalized_date = date_obj.strftime("%d-%m-%y")  # consistent formatting
        except ValueError:
            messagebox.showerror(
                "Invalid Date",
                "Please enter the date in dd-mm-yy format (e.g., 14-08-25)."
            )
            return

        # Merge filename + date
        base = os.path.splitext(filename)[0]
        final_filename = f"{base}_{normalized_date}.xlsx"

        # Build the full path directly in the chosen folder
        output_file = os.path.abspath(os.path.join(filepath, final_filename))
        print(f"[open_output] Full path: {output_file}")

        # Try to open the file if it exists
        if os.path.exists(output_file):
            try:
                os.startfile(output_file)  # Works on Windows
            except Exception as e:
                print(f"[open_output] os.startfile failed: {e}")
                messagebox.showerror("Error", f"Failed to open file:\n{output_file}")
        else:
            messagebox.showerror(
                "Error",
                f"Output file not found at:\n{output_file}\nPlease generate it first!"
            )
    # start analysis
    def start_analysis(self):
        print("Starting analysis…")

        # Required datasets
        required_keys = {
            "Gamme data",
            "Backflush data",
            "Transaction data",
            "Cost data"
        }

        # Grab Home page values
        home = self.pages["Home"]
        filename = home.filename_entry.get().strip()
        filepath = home.filepath_entry.get().strip()
        date_str = home.target_date_var.get().strip()    # must not be empty
        usd_str = home.dollar_var.get().strip()          # must not be empty

        # Check for missing datasets
        missing = required_keys - set(df_holder.keys())
        if missing:
            messagebox.showwarning(
                "Missing Data",
                "Please insert the following before proceeding:\n" +
                "\n".join(sorted(missing))
            )
            return

        # Validate output settings
        if not filename or not filepath:
            messagebox.showwarning(
                "Output Not Defined",
                "Please enter both an output file name and path on the Home page."
            )
            return

        # 🔹 New strict checks
        if not date_str:
            messagebox.showwarning(
                "Missing Date",
                "Please enter the target date in dd-mm-yy format before starting analysis."
            )
            return

        if not usd_str:
            messagebox.showwarning(
                "Missing Dollar Value",
                "Please enter the USD conversion rate before starting analysis."
            )
            return

        # Validate and normalize date (dd-mm-yy)
        try:
            date_str_norm = dt.datetime.strptime(date_str, "%d-%m-%y").strftime("%d-%m-%y")
        except ValueError:
            messagebox.showwarning(
                "Invalid Date",
                "Please enter the target date in dd-mm-yy format (e.g., 14-08-25)."
            )
            return

        # Parse dollar value
        usd_value = usd_str.replace(" ", "").replace(",", ".")
        try:
            usd_value = float(usd_value)
        except ValueError:
            messagebox.showwarning(
                "Invalid Dollar Value",
                "Please enter a valid number (e.g., 10, 10.5, or 10,50)."
            )
            return

        print("All prerequisites met. Launching analysis…")

        # Prepare dict for processing
        df_dict = {k: df_holder[k] for k in required_keys}

        # Spawn the worker
        worker = threading.Thread(
            target=run_main_process,
            args=(df_dict, filename, filepath),
            kwargs=dict(target_date=date_str_norm, dollar_value=usd_value),
            daemon=True
        )

        # Show modal, start thread, and monitor
        loading = create_loading_modal(self)
        worker.start()
        loading.after(100, lambda: monitor_thread(worker, loading))

# main
if __name__ == "__main__":
    app = MainApp()
    app.mainloop()