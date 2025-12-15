import ttkbootstrap as tb
from ttkbootstrap.constants import *
from tkinter import X, BOTH, LEFT, TOP, BOTTOM, Y
from tkinter import Toplevel, ttk, filedialog, messagebox
import threading
import pandas as pd
import os
from openpyxl import Workbook, load_workbook
import numpy as np
import time
import math
import re
import datetime as dt
from tkinter import VERTICAL, HORIZONTAL
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment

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
  #derivative data
  Derivative_df = df.get("Derivative data", pd.DataFrame())
  # backflush data
  backflush_df = df.get("BackFlush data", pd.DataFrame())
  # consummed data
  consummed_df = df.get("Consumed data", pd.DataFrame())
  # similarities data
  Similarities_df = df.get("Similarities data", pd.DataFrame())
  return Derivative_df, backflush_df, consummed_df, Similarities_df
# treatement
def treatement_v1(deriv_df, backflush_df, consumed_df):
    def clean_numeric(s):
        s = (
            s.astype(str)
             .str.strip()
             .str.replace(",", "", regex=False)
             .str.replace(" ", "", regex=False)
             .str.replace(r"^\((.*)\)$", r"-\1", regex=True)
        )
        return pd.to_numeric(s, errors="coerce").fillna(0)

    # Select and rename
    deriv_required = [
        "Deriv/Subassy", "INT_FAMILY", "Circuit Number", "EPN(Wire/Tube/Splice)",
        "Terminal", "Terminal.1", "Seal", "Seal.1", "Length"
    ]
    derivative_df = deriv_df[deriv_required].copy()
    derivative_df = derivative_df.rename(columns={
        "EPN(Wire/Tube/Splice)": "Wire",
        "Terminal": "Terminal A",
        "Terminal.1": "Terminal B",
        "Seal": "Seal A",
        "Seal.1": "Seal B"
    })

    # Clean join keys
    derivative_df["Deriv/Subassy"] = derivative_df["Deriv/Subassy"].astype(str).str.strip()
    backflush_df["Item Number"] = backflush_df["Item Number"].astype(str).str.strip()

    # Numeric conversions
    if "Quantity Completed" in backflush_df.columns:
        backflush_df["Quantity Completed"] = clean_numeric(backflush_df["Quantity Completed"])
    if "Bundle Quantity" in consumed_df.columns:
        consumed_df["Bundle Quantity"] = clean_numeric(consumed_df["Bundle Quantity"])

    # Backflush summary
    bf_summary = backflush_df.groupby("Item Number", as_index=False)["Quantity Completed"].sum()

    # Merge
    new_deriv = pd.merge(
        derivative_df,
        bf_summary,
        left_on="Deriv/Subassy",
        right_on="Item Number",
        how="left"
    )
    
    # Leadset derivative
    new_deriv["Leadset"] = (
        new_deriv["INT_FAMILY"].astype(str).fillna("") +
        new_deriv["Circuit Number"].astype(str).fillna("")
    ).str.strip().str.upper()
    
    #Sum of new_deriv by Leadset
    sum_new_deriv = new_deriv.groupby("Leadset", as_index=False)["Quantity Completed"].sum()

    # Merge back: keep sum from sum_new_deriv + all columns from new_deriv except Leadset & Quantity Completed
    merged_new_deriv = pd.merge(
        sum_new_deriv,
        new_deriv.drop(columns=["Quantity Completed"]),
        left_on="Leadset",
        right_on="Leadset",  # it's dropped so we need to keep it if you want alignment
        how="left"
    )

    # Leadset consummed
    consumed_df["Leadset"] = (
        consumed_df["Family"].astype(str).fillna("") +
        consumed_df["Circuit Number"].astype(str).fillna("")
    ).str.strip().str.upper()

    # unique derive 
    sum_deriv = merged_new_deriv.drop_duplicates(subset=["Leadset"])
    # 
    sum_cons = consumed_df.groupby("Leadset", as_index=False)["Bundle Quantity"].sum()

    # Merge to gap_df
    gap_df = pd.merge(
        sum_deriv,
        sum_cons,
        on="Leadset",
        how="left"
    ).rename(columns={
        "Quantity Completed": "backflush",
        "Bundle Quantity": "consumed"
    })

    # Coerce numerics
    gap_df["backflush"] = clean_numeric(gap_df["backflush"])
    gap_df["consumed"] = clean_numeric(gap_df["consumed"])
    gap_df["GAP"] = gap_df["backflush"] - gap_df["consumed"]

    # Ensure Length is in meters
    gap_df["Length"] = clean_numeric(gap_df["Length"]) / 1000
    gap_df = gap_df.rename(columns={"Length": "Length (m)"})

    # Final column order
    gap_df = gap_df[[
        "Wire", "Terminal A", "Terminal B", "Seal A", "Seal B",
        "Length (m)", "Leadset", "backflush", "consumed", "GAP"
    ]]

    return gap_df
#export to week master 
def append_to_master(df_week, similarities, out_dir, week, master_name="All_Weeks_Results.xlsx"):
    # Normalize paths
    out_dir = out_dir or "."
    os.makedirs(out_dir, exist_ok=True)
    week_num = str(week).zfill(2)
    master_xlsx = os.path.join(out_dir, master_name)
    master_csv = os.path.join(out_dir, "_All_Weeks_Results_data.csv")

    # Descriptive columns
    desc_cols = ["Wire", "Terminal A", "Terminal B", "Seal A", "Seal B", "Length (m)", "Configuration Group"]
    for c in desc_cols:
        if c not in df_week.columns and c != "Configuration Group":
            df_week[c] = None

    # Ensure numeric columns
    for col in ["backflush", "consumed", "GAP"]:
        if col not in df_week.columns:
            df_week[col] = 0
        df_week[col] = pd.to_numeric(df_week[col], errors="coerce").fillna(0)

    if "Leadset" not in df_week.columns:
        raise ValueError("df_week must contain 'Leadset' column.")

    # Assign Configuration Group from similarities
    sim_map = similarities.set_index("Merged Circuit")["Configuration Group"].to_dict()
    df_week["Configuration Group"] = df_week["Leadset"].map(sim_map).fillna("Unique")

    # First non-null helper
    def first_non_null(s):
        s = s.dropna()
        return s.iloc[0] if not s.empty else None

    # Aggregate this week's data
    agg_dict = {"backflush": "sum", "consumed": "sum", "GAP": "sum"}
    agg_dict.update({col: first_non_null for col in desc_cols})
    week_agg = df_week.groupby("Leadset", as_index=False).agg(agg_dict)

    # Load or initialize master CSV
    if os.path.exists(master_csv):
        master = pd.read_csv(master_csv, sep=";")
        for c in master.columns:
            if c not in ["Leadset"] + desc_cols:
                master[c] = pd.to_numeric(master[c], errors="coerce")
    else:
        master = week_agg[["Leadset"] + desc_cols].copy()

    # Merge and update descriptions
    master = master.merge(
        week_agg[["Leadset"] + desc_cols],
        how="outer", on="Leadset", suffixes=("", "_new")
    )
    for c in desc_cols:
        if f"{c}_new" in master.columns:
            master[c] = master[c].where(master[c].notna() & (master[c] != ""), master[f"{c}_new"])
            master.drop(columns=[f"{c}_new"], inplace=True)

    # Inject this week's triple
    bf_col = f"backflush_W{week_num}"
    cs_col = f"consumed_W{week_num}"
    gp_col = f"GAP_W{week_num}"
    master[bf_col] = master["Leadset"].map(dict(zip(week_agg["Leadset"], week_agg["backflush"]))).fillna(0)
    master[cs_col] = master["Leadset"].map(dict(zip(week_agg["Leadset"], week_agg["consumed"]))).fillna(0)
    master[gp_col] = master["Leadset"].map(dict(zip(week_agg["Leadset"], week_agg["GAP"]))).fillna(0)

    for c in (bf_col, cs_col, gp_col):
        master[c] = pd.to_numeric(master[c], errors="coerce").fillna(0)

    # Recompute ALL totals
    bf_cols = [c for c in master.columns if c.startswith("backflush_W")]
    cs_cols = [c for c in master.columns if c.startswith("consumed_W")]
    gp_cols = [c for c in master.columns if c.startswith("GAP_W")]
    master["All backflush"] = master[bf_cols].sum(axis=1, min_count=1).fillna(0)
    master["All Consumed"] = master[cs_cols].sum(axis=1, min_count=1).fillna(0)
    master["Total GAP"] = master[gp_cols].sum(axis=1, min_count=1).fillna(0)

    # Save flat store
    master.to_csv(master_csv, sep=";", index=False)

    # ===== Build Excel with all weeks =====
    week_nums = sorted({c.split("_W")[1] for c in master.columns if "_W" in c}, key=lambda x: int(x))

    # Column order
    data_cols = desc_cols + ["Leadset", "All backflush", "All Consumed", "Total GAP"]
    for w in week_nums:
        data_cols += [f"backflush_W{w}", f"consumed_W{w}", f"GAP_W{w}"]

    # Header rows
    level0 = [""] * len(desc_cols + ["Leadset"]) + ["ALL"] * 3
    level1 = desc_cols + ["Leadset"] + ["All backflush", "All Consumed", "Total GAP"]
    for w in week_nums:
        level0 += [f"WEEK {w}"] * 3
        level1 += ["backflush", "consumed", "GAP"]

    # Create workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "All Weeks"

    # Write headers
    for i, val in enumerate(level0, start=1):
        ws.cell(row=1, column=i, value=val if val else None)
    for i, val in enumerate(level1, start=1):
        ws.cell(row=2, column=i, value=val)

    # Merge ALL and WEEK headers
    def merge_group(label):
        count = level0.count(label)
        if count > 1:
            first = level0.index(label) + 1
            last = first + count - 1
            ws.merge_cells(start_row=1, start_column=first, end_row=1, end_column=last)

    merge_group("ALL")
    for w in week_nums:
        merge_group(f"WEEK {w}")

    # Style headers
    font = Font(bold=True)
    align = Alignment(horizontal="center", vertical="center")
    for r in (1, 2):
        for c in range(1, len(level0) + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = font
            cell.alignment = align

    # Fill missing columns
    for c in data_cols:
        if c not in master.columns:
            master[c] = "" if c in desc_cols + ["Leadset"] else 0

    # Write data
    for row in master[data_cols].itertuples(index=False, name=None):
        ws.append(row)

    # Freeze panes to first WEEK column
    first_week_col = level0.index("WEEK " + week_nums[0]) + 1 if week_nums else len(desc_cols) + 8
    ws.freeze_panes = ws.cell(row=3, column=first_week_col)

    wb.save(master_xlsx)
    return master_xlsx
# --- exportation process
def export_results(writer, Derivative_df, backflush_df, consummed_df, back_vs_con_df):
  back_vs_con_df.to_excel(writer, sheet_name="GAP", index=False)
  # export Derivative
  #Derivative_df.to_excel(writer, sheet_name="Derivative data", index=False)
  # export consummed
  #consummed_df.to_excel(writer, sheet_name="Consummed data", index=False)
  # export backflush
  #backflush_df.to_excel(writer, sheet_name="Backflush data", index=False)
#show to the user that the programme is still running
def print_processing(interval=10):
  while not stop_processing:
      print("\tProcessing...")
      time.sleep(interval)
# ----------------- main interface -----------------------------------------------------------------------------
# -------------- interface processes -----------------------
# main process
def run_main_process(df, filename, filepath, week):
    global stop_processing

    if df is None:
        print("No data provided from the interface. Cannot proceed.")
        return

    week = str(week).zfill(2)

    if not filename.endswith(".xlsx"):
        filename += ".xlsx"
    if f"_W{week}" not in filename:
        filename = filename.replace(".xlsx", f"_W{week}.xlsx")

    filepath_output = os.path.join(filepath, filename) if filepath else filename

    if filepath and not os.path.isdir(filepath):
        os.makedirs(filepath, exist_ok=True)

    create_sheet(filepath_output)  # keep your existing initialization

    stop_processing = False
    processing_thread = threading.Thread(target=print_processing, daemon=True)
    processing_thread.start()

    try:
        Derivative_df, backflush_df, consummed_df, Similarities_df = read_sheets(df)
        back_vs_con_df = treatement_v1(Derivative_df, backflush_df, consummed_df)

        # Use openpyxl for writing
        with pd.ExcelWriter(filepath_output, engine="openpyxl", mode="w") as writer:
            export_results(writer, Derivative_df, backflush_df, consummed_df, back_vs_con_df)

        append_to_master(back_vs_con_df, Similarities_df, filepath, week)

    except Exception as e:
        print(f"Processing failed: {e}")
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
        import os, threading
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
            preview = pd.read_excel(path, dtype=str, engine="openpyxl", nrows=preview_rows)
        elif ext == ".csv":
            preview = pd.read_csv(path, dtype=str, nrows=preview_rows, low_memory=False)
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
                    full = pd.read_csv(path, dtype=str, low_memory=False)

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
    "Derivative data",
    "Consumed data",
    "BackFlush data",
    "Similarities data"
]
# ----------------- GUI interface --------------------------------------------------------------------------
class MainApp(tb.Window):
    def __init__(self):
        super().__init__(themename="cosmo")
        self.title("BackFlush VS Consumed")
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
      tb.Label(top, text="BackFlush VS Consumed", font=("Segoe UI",14,"bold")).pack(side=LEFT)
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

    def build_pages(self):

       for page in Pages_title:
        frame = tb.Frame(self.content)

        # Header right at the top
        tb.Label(frame, text=page, font=("Segoe UI", 12, "bold")).pack()

        if page == "Home":
            # shrink the vertical padding
            bf = tb.Frame(frame)
            bf.pack(fill=X, pady=(100, 10))

            # --- NEW: ISO Week selection at the very top ---
            import datetime as dt
            today = dt.date.today()
            _, iso_week, _ = today.isocalendar()

            week_frame = tb.Frame(frame)
            week_frame.pack(fill=X, pady=(5, 10), padx=(20, 10))

            tb.Label(
                week_frame,
                text="Week (1–53):      ",
                font=("Arial", 10, "bold")
            ).pack(side=LEFT)

            frame.week_combo = tb.Combobox(
                week_frame,
                width=5,
                values=[f"{i:02d}" for i in range(1, 54)],
                state="readonly"
            )
            frame.week_combo.set(f"{iso_week:02d}")
            frame.week_combo.pack(side=LEFT, padx=(5, 0))

            # --- Output file fields ---
            input_frame = tb.Frame(frame)
            input_frame.pack(fill=X, pady=(10, 0))

            # Filename
            tb.Label(
                input_frame,
                text="Output File Name:",
                font=("Arial", 10, "bold")
            ).pack(anchor="w", pady=(5, 0), padx=(25, 10))
            frame.filename_entry = tb.Entry(input_frame, width=50)
            frame.filename_entry.pack(fill="x", pady=(5, 10), padx=(20, 10))

            # File path
            path_frame = tb.Frame(input_frame)
            path_frame.pack(fill=X)

            tb.Label(
                path_frame,
                text="Output File Path:", font=("Arial", 10, "bold")
            ).pack(anchor="w", pady=(5, 10), padx=(25, 0))

            # Entry and Browse side by side
            entry_frame = tb.Frame(path_frame)
            entry_frame.pack(fill=X, pady=(5, 10))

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

        else:
            # Treeview + scrollbars
            frame.accumulated_data = pd.DataFrame()
            frame.page_index = 0
            frame.page_size = 50

            # one Treeview (hide the #0 column) + scrollbars
            tree = tb.Treeview(frame, bootstyle=INFO, show="headings")
            tree.pack(fill=BOTH, expand=YES)

            vsb = tb.Scrollbar(frame, orient=VERTICAL, command=tree.yview)
            vsb.pack(side="right", fill="y")

            hsb = tb.Scrollbar(frame, orient=HORIZONTAL, command=tree.xview)
            hsb.pack(side="bottom", fill="x")

            tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
            frame.tree = tree

            # updater with paging + 10-page limit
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

                t = f.tree
                t.delete(*t.get_children())
                t["columns"] = list(subset.columns)
                for c in subset.columns:
                    t.heading(c, text=c)
                    t.column(c, width=100, anchor="w", stretch=True)
                for _, row in subset.iterrows():
                    t.insert("", "end", values=list(row))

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
    
    def show_page(self, name):
        self.current_page.set(name)
        for f in self.pages.values():
            f.pack_forget()
        self.pages[name].pack(fill=BOTH, expand=YES)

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
    
    def open_output(self):
        print("Opening output…")
        # Collect inputs
        home = self.pages["Home"]
        filename = home.filename_entry.get().strip()
        filepath = home.filepath_entry.get().strip()
        week = home.week_combo.get().strip()  # Expecting a week input field

        # Validation
        if not filename or not filepath or not week:
            messagebox.showerror(
                "Error",
                "Please specify filename, filepath, and week number first!\n"
                "Finish all required steps before opening the output file."
            )
            return

        # Normalize week format
        week = week.zfill(2)

        # Apply your generation logic to match the exact file name
        if not filename.endswith(".xlsx"):
            filename += ".xlsx"
        if f"_W{week}" not in filename:
            filename = filename.replace(".xlsx", f"_W{week}.xlsx")

        output_file = os.path.join(filepath, filename)

        # Ensure directory exists (so user gets an immediate folder ready if missing)
        os.makedirs(filepath, exist_ok=True)

        # Open if exists
        if os.path.exists(output_file):
            os.startfile(output_file)
        else:
            messagebox.showerror(
                "Error",
                f"Output file not found at:\n{output_file}\nPlease generate it first!"
            )
    #
    def start_analysis(self):
        print("Starting analysis…")
        # the exact sheets your pipeline needs
        required_keys = {
            "Derivative data",
            "Consumed data",
            "BackFlush data",
            "Similarities data"
        }

        # grab the Home page's entries
        home = self.pages["Home"]
        filename = home.filename_entry.get().strip()
        filepath = home.filepath_entry.get().strip()
        week = home.week_combo.get().strip()  # <-- NEW: get week from Home page

        # check for missing datasets
        missing = required_keys - set(df_holder.keys())
        if missing:
            messagebox.showwarning(
                "Missing Data",
                f"Please insert the following before proceeding:\n" +
                "\n".join(sorted(missing))
            )
            return

        # check for valid output settings
        if not filename or not filepath:
            messagebox.showwarning(
                "Output Not Defined",
                "Please enter both an output file name and path on the Home page."
            )
            return

        # check that week is provided
        if not week:
            messagebox.showwarning(
                "Week Not Defined",
                "Please select the week number on the Home page."
            )
            return

        print("All prerequisites met. Launching analysis…")

        # prepare the dict you’ll pass to your main routine
        df_dict = {k: df_holder[k] for k in required_keys}

        # spawn the worker with week included
        worker = threading.Thread(
            target=run_main_process,    # your actual processing function
            args=(df_dict, filename, filepath, week),  # <-- pass week here
            daemon=True
        )

        # show modal, start thread, and monitor
        loading = create_loading_modal(self)
        worker.start()
        loading.after(100, lambda: monitor_thread(worker, loading))
# main
if __name__ == "__main__":
    app = MainApp()
    app.mainloop()