import ttkbootstrap as tb
from ttkbootstrap.constants import *
from tkinter import X, BOTH, LEFT, TOP, BOTTOM, Y
from tkinter import Toplevel, ttk, filedialog, messagebox
import threading
import pandas as pd
import os
from openpyxl import Workbook, load_workbook
import numpy as np
import re
import time
import math
from tkinter import VERTICAL, HORIZONTAL
from openpyxl.utils import get_column_letter
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from pandas.api.types import CategoricalDtype

# ------------------main processes -------------------------------------------------------------------------
# create required Sheets 
def create_sheet(filepath_output):
    try:
        workbook = load_workbook(filename=filepath_output)
    except FileNotFoundError:
        workbook = Workbook()  # Create a new workbook faster
    workbook.save(filepath_output)
    print("\nSheets created successfully!")
# data_base_process_df(data_base_raw)
def data_base_process_df(data_base_raw):
    fam_proj_cols = ["project & family","project", "Int Fami"]
    machine_proces_cols = ["Machine", "process"]
    
    # Extract and drop duplicates
    fam_proj = (
        data_base_raw[fam_proj_cols]
        .drop_duplicates(subset=fam_proj_cols)
        .reset_index(drop=True)
    )
    machine_proces = (
        data_base_raw[machine_proces_cols]
        .drop_duplicates(subset=["Machine"])
        .reset_index(drop=True)
    )

    # Convert all string columns to uppercase
    fam_proj = fam_proj.apply(lambda col: col.str.upper() if col.dtype == "object" else col)
    machine_proces = machine_proces.apply(lambda col: col.str.upper() if col.dtype == "object" else col)
    return fam_proj, machine_proces
# stock_process_df(stock_raw)
def stock_process_df(stock_raw, fam_proj, machine_proces):
    stock_raw = stock_raw.fillna("")
    # Normalize Status
    stock_raw["Status"] = np.where(
        stock_raw["Status"].isin(["SUPPLIER", "TRANSIT"]),
        "IN RACK",
        stock_raw["Status"]
    )
    stock_raw["Fam"] = stock_raw["Fam"].str.upper()
    stock_raw["Cut.Mch"] = stock_raw["Cut.Mch"].str.upper()
    df = (
        stock_raw
        .merge(machine_proces, left_on="Cut.Mch", right_on="Machine", how="left")
        .drop(columns="Machine")
        .merge(fam_proj, left_on="Fam",right_on="Int Fami",  how="left")
        .drop(columns="Int Fami")
    )
    # Parse Effdate once as datetime64
    df['Effdate'] = pd.to_datetime(
        df['Effdate'].astype(str).str.strip(),
        dayfirst=True,
        errors='coerce'
    )
    df['Effdate'] = df['Effdate'].dt.normalize()
    return df
# project date process structure
def process_project_date_data(project_date_raw):
    if project_date_raw.shape[1] < 2:
        return pd.DataFrame(columns=["Project_name","Old_date"])

    df = project_date_raw.iloc[:, :2].copy()
    df.columns = ["Project_name", "Old_date"]

    df["Project_name"] = df["Project_name"].str.upper()
    return df
#insert total per project 
def insert_project_totals(df):
    parts = []
    # Identify numeric metric columns (everything after the first three)
    metric_cols = df.columns[3:]

    # Group in original order by 'project'
    for proj, group in df.groupby('project', sort=False):
        parts.append(group)

        # Sum each metric column
        sums = group[metric_cols].sum()

        # Build a subtotal row: you can replace "Total" with proj or leave blank
        total_row = pd.DataFrame(
            [[
                proj,                   # project
                'Total',                # project & family (or proj)
                '',                     # int Fam blank
                *sums.values            # each metric sum
            ]],
            columns=df.columns
        )
        parts.append(total_row)

    # Concatenate everything, reset the row index
    return pd.concat(parts, ignore_index=True)
# rapport porocess
def rapport_process(stock_df, fam_proj, machine_proces, project_date_df):
	# ——————————————————————————————————————
	# 1. Select, rename, merge & flag old prints
	# ——————————————————————————————————————
	df = stock_df[[
			"project & family", "project", "Cut.Mch", "Circuit", "Fam", "Label Nbr",
			"Effdate", "process", "Status", "Qty"
	]].copy()
	df = df.rename(columns={"Fam": "int Fam"})
	df = df.merge(
			project_date_df[['Project_name', 'Old_date']],
			left_on='project & family', right_on='Project_name',
			how='left'
	)
	df['Effdate'] = pd.to_datetime(df['Effdate'],
																	dayfirst=True, errors='coerce').dt.normalize()
	df['Old_date'] = (pd.to_datetime(df['Old_date'].astype(str).str.strip(),
																		dayfirst=True, errors='coerce')
														.dt.normalize())
	mask = (
			df['Effdate'].notna() &
			df['Old_date'].notna() &
			(df['Effdate'] < df['Old_date']) &
			(df['Status'] == 'PRINTED')
	)
	df['flag_old_printed'] = False
	df.loc[mask, 'flag_old_printed'] = True

	df['Qty'] = pd.to_numeric(df['Qty'], errors='coerce').fillna(0).astype(int)
	df['Effdate']  = df['Effdate'].dt.strftime('%d/%m/%Y')
	df['Old_date'] = df['Old_date'].dt.strftime('%d/%m/%Y')
	df.drop(columns=['Project_name'], inplace=True)
	
	old_pr_df = df.copy()
	# 2) Drop "Label Nbr" from the backup to make your processed version
	processed_df = old_pr_df.drop(columns="Label Nbr")

	# ——————————————————————————————————————
	# 2. Summarize & pivot
	# ——————————————————————————————————————
	wide = (
		processed_df
			.groupby(
					["project & family", "project", "int Fam", "process"],
					as_index=False
			)
			.apply(lambda grp: pd.Series({
					"IN RACK":     grp.loc[grp['Status'] == 'IN RACK',  'Qty'].sum(),
					"PRINTED":     grp.loc[grp['Status'] == 'PRINTED',  'Qty'].sum(),
					"OLD PRINTED": grp.loc[grp['flag_old_printed'],     'Qty'].sum()
			}))
			.reset_index(drop=True)
    )
	wide = wide.swaplevel(0, 1, axis=1)
	wide = wide.sort_index(axis=1, level=0)

	# Reorder metrics within each process
	metrics = ["IN RACK", "PRINTED", "OLD PRINTED"]
	new_cols = [
			(proc, metric)
			for proc in wide.columns.levels[0]
			for metric in metrics
	]
	wide = wide.reindex(columns=pd.MultiIndex.from_tuples(new_cols))

	# ——————————————————————————————————————
	# 3. Reset index & order rows by fam_proj["project & family"]
	# ——————————————————————————————————————
	wide = wide.reset_index()
	project_order = (
			fam_proj["project & family"]
				.dropna()
				.drop_duplicates()
				.tolist()
	)
	cat_type = CategoricalDtype(categories=project_order, ordered=True)
	wide["project & family"] = wide["project & family"].astype(cat_type)
	wide = wide.sort_values("project & family").reset_index(drop=True)
	wide["project & family"] = wide["project & family"].astype(str)

	# Insert per-project subtotal rows
	wide = insert_project_totals(wide)

	# ——————————————————————————————————————
	# 4. Build final MultiIndex on columns for display
	# ——————————————————————————————————————
	tuples = []
	for col in wide.columns:
			if isinstance(col, str):
					tuples.append((col, ""))
			else:
					proc, metric = col
					tuples.append((proc.upper(), metric.title().replace("_", " ")))
	wide.columns = pd.MultiIndex.from_tuples(tuples)
	return wide, old_pr_df
# read data for treatement 
def read_sheets(df):
  #print(df)
  # Get all data"
  data_base_raw = df.get("Data base data", pd.DataFrame())
  fam_proj ,machine_proces = data_base_process_df(data_base_raw)
  # poject_date
  poject_date_raw = df.get("Project date data", pd.DataFrame())
  poject_date_df = process_project_date_data(poject_date_raw)
  # stock data
  stock_raw = df.get("Stock data", pd.DataFrame())
  stock_df = stock_process_df(stock_raw, fam_proj, machine_proces)
  return  data_base_raw, stock_raw, stock_df, poject_date_df, fam_proj ,machine_proces 
# --- exportation process
def export_results(writer,
                   data_base_df,
                   stock_df,
                   project_date_df,
                   rapport_df,
                   old_printed,
                   stock_raw):

	# 1) Write the MultiIndex header DataFrame
	rapport_df.to_excel(
			writer,
			sheet_name="rapport",
			index=True,
			index_label=rapport_df.index.names
	)
	ws = writer.sheets["rapport"]

	# 2) Remove the stray empty row that pandas sometimes inserts
	for r in range(1, ws.max_row + 1):
			if all(ws.cell(r, c).value is None for c in range(1, ws.max_column + 1)):
					ws.delete_rows(r)
					break

	# 3) Unmerge everything so we can rebuild merges cleanly
	for m in list(ws.merged_cells.ranges):
			ws.unmerge_cells(str(m))

	# 4) Hide index cols and freeze panes below header
	n_idx = len(rapport_df.index.names)
	for c in range(1, n_idx + 1):
			ws.column_dimensions[get_column_letter(c)].hidden = True
	ws.freeze_panes = get_column_letter(n_idx + 1) + "3"

	# 5) Determine data-column bounds
	first_data = n_idx + 1
	last_data  = first_data + rapport_df.shape[1] - 1

	# 6) Build merge ranges for row 1
	merges = []
	cur_label = None
	start_col = first_data
	for col in range(first_data, last_data + 1):
			label = ws.cell(1, col).value or ""
			if label != cur_label:
					# close out previous block
					if cur_label and col - 1 > start_col:
							merges.append((start_col, col - 1))
					cur_label = label
					start_col = col

	# final block
	if cur_label and last_data > start_col:
			merges.append((start_col, last_data))

	# 7) Apply merges on row 1
	for (c1, c2) in merges:
			ws.merge_cells(
					start_row=1, start_column=c1,
					end_row  =1, end_column  =c2
			)

	# 8) Auto-center every merged header in row 1
	for m in ws.merged_cells.ranges:
			if m.min_row == 1:
					cell = ws.cell(m.min_row, m.min_col)
					cell.alignment = Alignment(horizontal="center", vertical="center")

	# 9) Style both header rows & set widths
	header_fill = PatternFill(fill_type="solid", start_color="D3D3D3")
	header_font = Font(bold=True)
	for row in (1, 2):
			for col in range(first_data, last_data + 1):
					c = ws.cell(row, col)
					c.fill      = header_fill
					c.font      = header_font
					c.alignment = Alignment(horizontal="center", vertical="center")

	for col in range(first_data, last_data + 1):
			ws.column_dimensions[get_column_letter(col)].width = 12

	# 10) Color “Old Printed” red & “Total” rows green
	old_printed_cols = []
	pf_col = None
	for col in range(first_data, last_data + 1):
			top = str(ws.cell(1, col).value or "").strip().lower()
			sub = str(ws.cell(2, col).value or "").strip().lower()
			if sub == "old printed":
					old_printed_cols.append(col)
			if top == "project & fam" or top == "project & family":
					pf_col = col

	red_font   = Font(color="FF0000")
	green_fill = PatternFill(fill_type="solid", start_color="C6EFCE")

	# red “Old Printed”
	for c in old_printed_cols:
			for r in range(3, ws.max_row + 1):
					ws.cell(r, c).font = red_font

	# green “Total” rows
	if pf_col:
			for r in range(3, ws.max_row + 1):
					if str(ws.cell(r, pf_col).value).strip().lower() == "total":
							for c in range(1, ws.max_column + 1):
									ws.cell(r, c).fill = green_fill

	#  Export the other sheets
	# 1) Drop all “IN RACK” rows
	old_printed = old_printed.loc[old_printed["Status"] != "IN RACK"].copy()

	# 2) Wherever flag_old_printed is True, set Status → “Old Printed”
	mask = old_printed["flag_old_printed"] == True
	old_printed.loc[mask, "Status"] = "OLD PRINTED"
	old_printed.to_excel(writer, sheet_name="Stock Old Printed", index=False)

	stock_copy = stock_df.copy()
	stock_copy["Effdate"] = (
			pd.to_datetime(stock_copy["Effdate"], errors="coerce")
				.dt.strftime("%d/%m/%Y")
	)
	stock_copy.to_excel(writer, sheet_name="Stock data", index=False)

	proj_copy = project_date_df.copy()
	proj_copy["Old_date"] = (
			pd.to_datetime(proj_copy["Old_date"], errors="coerce")
				.dt.strftime("%d/%m/%Y")
	)
	proj_copy.to_excel(writer, sheet_name="Project Date data", index=False)

	data_base_df.to_excel(writer, sheet_name="Data base", index=False)
# process timer
def print_processing(interval=10):
  while not stop_processing:
      print("\tProcessing...")
      time.sleep(interval)
# ----------------- main interface -----------------------------------------------------------------------------
# -------------- interface processes -----------------------
def run_main_process(df, filename, filepath):
  global stop_processing
  # change_working_directory()  # Uncomment if needed
  if df is None:
      print("No data provided from the interface. Cannot proceed.")
      return

  # Ensure filename has correct extension
  if not filename.endswith(".xlsx"):
      filename += ".xlsx"

  # Create full output path
  filepath_output = os.path.join(filepath, filename) if filepath else filename
  create_sheet(filepath_output)
  # Start a background thread to print processing status
  stop_processing = False
  processing_thread = threading.Thread(target=print_processing)
  processing_thread.start()
  # importing data process

  # Read the Excel file
  data_base_df, stock_raw, stock_df, poject_date_df, fam_proj, machine_proces  = read_sheets(df)
  # traitememnt
  rapport_df, old_printed = rapport_process(stock_df, fam_proj, machine_proces, poject_date_df)
  # Write all results
  with pd.ExcelWriter(filepath_output, engine="openpyxl") as writer:
      export_results(writer, data_base_df, stock_df, poject_date_df, rapport_df, old_printed, stock_raw) 
  stop_processing = True
  print("End of processing!!!")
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
# strûcture prn
def structure_prn(prn_data):
    #print(prn_data)
    # Make a copy of the input DataFrame to work on
    clean_stock_results = prn_data.copy()

    # Drop rows with indices
    df_clean = clean_stock_results
    
    # Filter rows where "Status" contains specific values
    df_filtered = df_clean[df_clean["Status"].isin(["IN RACK", "SUPPLIER", "PRINTED", "TRANSIT"])]
    
    # Replace cells that contain only whitespace with NA
    df_filtered = df_filtered.replace(r'^\s*$', pd.NA, regex=True)
    
    # Drop rows that are completely empty
    df_final = df_filtered.dropna(how='all').reset_index(drop=True)
    #print(df_final)
    return df_final
# insert data
def insert_excel(page, sheet_key):
    path = filedialog.askopenfilename(
        title=f"Select file for {sheet_key}",
        filetypes=[("Excel/CSV/PRN", "*.xlsx *.xls *.csv *.prn")]
    )
    if not path:
        messagebox.showinfo("Cancelled", "No file selected. Please try again.")
        return
    try:
        ext = os.path.splitext(path)[1].lower()
        if ext in (".xlsx", ".xls"):
          new_df = pd.read_excel(path, dtype=str)
        elif ext == ".prn":
            positions = [0, 9, 28, 32, 40, 50, 59, 68, 85, 91, 96, 106, 140]
            colspecs = [(positions[i], positions[i+1]) for i in range(len(positions)-1)]
            df_full = pd.read_fwf(
                path,
                colspecs=colspecs,
                header=None,
                dtype=str,
                keep_default_na=False,
                na_filter=False
            )
            df_full = df_full.iloc[3:].reset_index(drop=True)
            raw_header = df_full.iloc[0].tolist()
            unique_header = make_unique(raw_header)
            df_full.columns = unique_header
            new_df = df_full.iloc[1:].reset_index(drop=True)
            new_df = structure_prn(new_df)
        else:
            raise ValueError(f"Unsupported: {ext}")

        df_holder[sheet_key] = pd.concat(
            [df_holder.get(sheet_key, pd.DataFrame()), new_df],
            ignore_index=True
        )
        page.accumulated_data = df_holder[sheet_key]
        page.update_treeview()
        messagebox.showinfo("Success", f"Loaded {len(new_df)} rows into {sheet_key}")

    except Exception as e:
        messagebox.showerror("Error", f"Failed to load: {e}")

Pages_title = [
    "Home",
    "Data base data",
    "Stock data",
    "Project date data"
]
# ----------------- GUI interface --------------------------------------------------------------------------
class MainApp(tb.Window):
    def __init__(self):
        super().__init__(themename="cosmo")
        self.title("Stock Rapport")
        self.geometry("1000x600")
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
      tb.Label(top, text="Stock Rapport", font=("Segoe UI",14,"bold")).pack(side=LEFT)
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
            tb.Label(frame, text=page, font=("Segoe UI",12,"bold"))\
              .pack()

            if page == "Home":
              # shrink the vertical padding
              bf = tb.Frame(frame)
              bf.pack(fill=X, pady=(100,10))

              # --- new input fields for output file ---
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


              for label, key in [
                  ("Delete old data","DELETE"),
                  ("Generate Rapport","START"),
                  ("Open Output","OPEN")
              ]:
                  style = DANGER if key=="DELETE" else (PRIMARY if key=="START" else INFO)
                  tb.Button(bf, text=label, bootstyle=style,
                            command=lambda a=key: self.handle_action(a,"Home")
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

              # updater with paging
              def _updater(f=frame):
                  df = f.accumulated_data
                  total = len(df)
                  per   = f.page_size
                  pages = max(math.ceil(total/per), 1)
                  idx   = f.page_index
                  subset = df.iloc[idx*per : min((idx+1)*per, total)]

                  t = f.tree
                  t.delete(*t.get_children())
                  t["columns"] = list(subset.columns)
                  for c in subset.columns:
                      t.heading(c, text=c)
                      t.column(c, width=100, anchor="w", stretch=True)
                  for _, row in subset.iterrows():
                      t.insert("", "end", values=list(row))
                  f.page_label.config(text=f"Page {idx+1}/{pages}")

              frame.update_treeview = _updater

              # pagination controls
              nav = tb.Frame(frame, padding=5)
              nav.pack(fill=X)
              tb.Button(nav, text="« Prev", bootstyle=LIGHT,
                        command=lambda f=frame: self.change_page(f, -1)
              ).pack(side=LEFT, padx=5)
              frame.page_label = tb.Label(nav, text="Page 1/1")
              frame.page_label.pack(side=LEFT, padx=10)
              tb.Button(nav, text="Next »", bootstyle=LIGHT,
                        command=lambda f=frame: self.change_page(f, 1)
              ).pack(side=LEFT, padx=5)

              # Insert/Delete buttons
              bf = tb.Frame(frame, padding=(0,20))
              bf.pack(fill=X)
              tb.Button(bf, text="Insert", bootstyle=SUCCESS,
                        command=lambda p=page: self.insert_data(p)
              ).pack(side=LEFT, expand=True, padx=5)
              tb.Button(bf, text="Delete", bootstyle=DANGER,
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
        home_page = self.pages["Home"]
        filename = home_page.filename_entry.get().strip()
        filepath = home_page.filepath_entry.get().strip()
        if not (filename and filepath):
            messagebox.showerror(
                "Error",
                "Please specify a filename and filepath first!\nFinish steps 2 and 3 before opening the output file."
            )
            return
        output_file = os.path.join(filepath, f"{filename}.xlsx")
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
        "Data base data",
        "Stock data",
        "Project date data"
        }

        # grab the Home page's entries
        home = self.pages["Home"]
        filename = home.filename_entry.get().strip()
        filepath = home.filepath_entry.get().strip()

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

        print("All prerequisites met. Launching analysis…")

        # prepare the dict you’ll pass to your main routine
        df_dict = {k: df_holder[k] for k in required_keys}

        # spawn the worker
        worker = threading.Thread(
            target=run_main_process,    # your actual processing function
            args=(df_dict, filename, filepath),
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