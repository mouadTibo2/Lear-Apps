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

#----------------------------- Main processes ----------------------- 
stop_processing = False
pd.set_option('future.no_silent_downcasting', True)
# create required Sheets 
def create_sheet(filepath_output):
    try:
        workbook = load_workbook(filename=filepath_output)
    except FileNotFoundError:
        workbook = Workbook()  # Create a new workbook faster
    sheets_to_create = ["Treatment data", "Derivative data", "Old Logistic data", "New Logistic data", "Stock data", "Derivative dynamic", "Stock dynamic"]
    for sheet in sheets_to_create:
        if sheet not in workbook.sheetnames:
            workbook.create_sheet(title=sheet)
    workbook.save(filepath_output)
    print("\nSheets created successfully!")
###### processing function
# clean_derivative_process function
def clean_derivative_process(
    derivative_df,
    logistic_df,
    old_logistic_df,
    backflush_df):
    # Copy & filter out any Cutting Machine containing "500"
    df = derivative_df.copy().loc[~derivative_df["Cutting Machine"].astype(str).str.contains("500", case=False, na=False)]

    #Build leadset column & move it to the front
    df["leadset"] = df["INT_FAMILY"].astype(str) + df["Circuit Number"].astype(str)
    cols = ["leadset"] + [c for c in df.columns if c != "leadset"]
    df = df[cols]
    print(logistic_df.columns)
    # Merge in New Plan, Old Plan, and Backflush
    df = (
        df
        # New Plan
        .merge(
            logistic_df[["EPN", "QTY"]],
            left_on="Deriv/Subassy", right_on="EPN", how="left"
        )
        .rename(columns={"QTY": "New Plan"})
        .drop(columns="EPN")
        # Old Plan
        .merge(
            old_logistic_df[["EPN", "QTY"]],
            left_on="Deriv/Subassy", right_on="EPN", how="left"
        )
        .rename(columns={"QTY": "Old Plan"})
        .drop(columns="EPN")
        # Backflush
        .merge(
            backflush_df[["EPN", "backflush"]],
            left_on="Deriv/Subassy", right_on="EPN", how="left"
        )
        .drop(columns="EPN")
    )

    # Ensure numeric ints, filling NaNs with 0
    for col in ["New Plan", "Old Plan", "backflush"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)

    # Vectorized comments
    df["Comment Plan"] = np.where(
        df["New Plan"] > df["Old Plan"],
        "Variation plan",
        ""
    )
    df["old plan vs backflush"] = np.where(
        df["backflush"] > df["Old Plan"],
        "Over consumption",
        ""
    )

    # Select final columns
    result_columns = [
        "leadset", "Deriv/Subassy", "Circuit Number",
        "Cutting Machine", "INT_FAMILY",
        "New Plan", "Old Plan", "backflush",
        "Comment Plan", "old plan vs backflush"
    ]
    result_df = df[result_columns]

    # 7) Build pivot summary over New Plan & Old Plan
    clean_derivative_pivot_df = (
        df
        .groupby("leadset", as_index=False)
        .agg({
            "New Plan":                "sum",    # total new plan
            "backflush":              "sum",     # backflush
            "Comment Plan":            "first",  # e.g. “Variation plan”
            "old plan vs backflush":   "first"   # e.g. “Over consumption”
        })
    )

    return result_df, clean_derivative_pivot_df
# clean stock process
def clean_stock_process(stock_df):
    # Make a copy of the input DataFrame to work on
    clean_stock_results = stock_df.copy()
    clean_stock_results = clean_stock_results.fillna("")
    # Create a new column "leadset" by concatenating "Fam" and "Circuit"
    df_final = clean_stock_results.assign(leadset=clean_stock_results["Fam"].astype(str) + clean_stock_results["Circuit"].astype(str))
    
    # Reorder columns so that "leadset" appears first
    cols = list(df_final.columns)
    if "leadset" in cols:
        cols.remove("leadset")
        cols.insert(0, "leadset")
    df_final = df_final[cols]
    
    # Update "Status" values
    df_final["Status"] = df_final["Status"].replace({"SUPPLIER": "IN RACK", "TRANSIT": "IN RACK"})
    
    # Ensure "Qty" is numeric
    df_final["Qty"] = pd.to_numeric(df_final["Qty"], errors="coerce")
    
    # Create a pivot table that aggregates the "Qty" values
    clean_stock_pivot_df = df_final.pivot_table(
        index="leadset",
        columns="Status",
        values="Qty",
        aggfunc="sum"
    ).fillna(0).astype(int).reset_index()
    
    # Add a new column "Total" summing "PRINTED" and "IN RACK" columns if present
    clean_stock_pivot_df["Total"] = clean_stock_pivot_df.filter(items=["PRINTED", "IN RACK"]).sum(axis=1, min_count=1)

    return df_final, clean_stock_pivot_df# merge_pivot_dataframes function
# merge pivote df
def merge_pivot_dataframes(clean_derivative_pivot_df, clean_stock_pivot_df):
    # Outer‐merge on leadset
    merged_df = clean_derivative_pivot_df.merge(
        clean_stock_pivot_df, on="leadset", how="outer"
    )

    # Drop any “Total” column
    if "Total" in merged_df:
        merged_df.drop(columns="Total", inplace=True)

    # Rename IN RACK → Stock
    if "IN RACK" in merged_df:
        merged_df.rename(columns={"IN RACK": "Stock"}, inplace=True)

    # Fill & cast ONLY numeric columns
    #    Here we select true numeric dtype columns
    numeric_cols = merged_df.select_dtypes(include="number").columns
    merged_df[numeric_cols] = (
        merged_df[numeric_cols]
        .fillna(0)
        .astype(int)
    )

    # Compute Gap = Stock – New Plan
    if {"Stock", "New Plan"}.issubset(merged_df.columns):
        merged_df["Gap"] = merged_df["Stock"] - merged_df["New Plan"]

    # Reorder to your desired result columns
    result_cols = [
        "leadset", "New Plan", "PRINTED", 
        "Stock", "Gap", "backflush", 
        "Comment Plan", "old plan vs backflush"
    ]
    # drop anything not present
    result_cols = [c for c in result_cols if c in merged_df.columns]
    merged_df = merged_df[result_cols]

    return merged_df
# export required sheets
def export_results(writer, treatment_df, clean_derivative_df, clean_derivative_pivot_df, logistic_df, old_logistic_df, clean_stock_df, clean_stock_pivot_df):
    treatment_df.to_excel(writer, sheet_name="Treatment data", index=False)
    # Export the clean_derivative_df to a new sheet named "Derivative data"
    clean_derivative_df.to_excel(writer, sheet_name="Derivative data", index=False)
    clean_derivative_pivot_df.to_excel(writer, sheet_name="Derivative dynamic", index=False)
    # Export the logistic_df to a new sheet named "Logistic data"
    logistic_df.to_excel(writer, sheet_name="New Logistic data", index=False)
    old_logistic_df.to_excel(writer, sheet_name="Old Logistic data", index=False)
    # Export the clean_stock_df to a new sheet named "Stock data"
    clean_stock_df.to_excel(writer, sheet_name="Stock data", index=False)
    clean_stock_pivot_df.to_excel(writer, sheet_name="Stock dynamic", index=False)
# process logistic
def process_logistic_data(logistic_df):
    if logistic_df.empty:
        return logistic_df

    # Ensure the DataFrame has at least two columns.
    if len(logistic_df.columns) < 2:
        # Optionally, you might want to handle this case differently.
        return logistic_df
    # Create a copy of the first two columns.
    new_logistic_df = logistic_df.iloc[:, :2].copy()
    new_logistic_df.columns = ["EPN", "QTY"]
    return new_logistic_df
# backflush process
def process_backflush_data(backflush_raw):
    if backflush_raw.empty:
        return backflush_raw
    # Ensure the DataFrame has at least two columns.
    if len(backflush_raw.columns) < 2:
        # Optionally, you might want to handle this case differently.
        return backflush_raw
    # Create a copy of the first two columns.
    backflush_df = backflush_raw.iloc[:, :2].copy()
    backflush_df.columns = ["EPN", "backflush"]
    return backflush_df
#show to the user that the programme is still running
def print_processing(interval=10):
  while not stop_processing:
      print("\tProcessing...")
      time.sleep(interval)
# read sheet necessary
def read_sheets(df):
  #print(df)
  # Get all data"
  derivative_df = df.get("Derivative data", pd.DataFrame())[["Deriv/Subassy", "Circuit Number", "Cutting Machine", "INT_FAMILY"]]
  
  # logistic_df
  logistic_df_raw = df.get("New Logistic data", pd.DataFrame())
  print(logistic_df_raw.columns)
  logistic_df = process_logistic_data(logistic_df_raw)
  print(logistic_df.columns)
  # stock data
  stock_df = df.get("Stock data", pd.DataFrame())

  # old_logistic_df
  old_logistic_df_raw = df.get("Old Logistic data", pd.DataFrame())
  #print(old_logistic_df_raw.columns)
  old_logistic_df = process_logistic_data(old_logistic_df_raw)
  #print(old_logistic_df.columns)
  # backflush_df
  backflush_raw = df.get("Backflush data", pd.DataFrame())
  backflush_df = process_backflush_data(backflush_raw)

  return logistic_df, derivative_df, stock_df, old_logistic_df, backflush_df
#--------- iterface actions -------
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
  logistic_df, derivative_df, stock_df, old_logistic_df, backflush_df = read_sheets(df)
  # shap the data
  clean_stock_df, clean_stock_pivot_df = clean_stock_process(stock_df)
  #print(logistic_df.columns)
  clean_derivative_df, clean_derivative_pivot_df = clean_derivative_process(derivative_df, logistic_df, old_logistic_df, backflush_df)
  # print input info in the terminal
  print(f"\n{len(derivative_df)} deriv rows imported successfully!\n")
  print(f"\n{len(stock_df)} Stock rows imported successfully!\n")
  print(f"\n{len(logistic_df)} New Logistic rows imported successfully!\n")
  print(f"\n{len(old_logistic_df)} Old Logistic rows imported successfully!\n")
  print(f"\n{len(backflush_df)} backflush rows imported successfully!\n")

  # Process Data
  treatment_df = merge_pivot_dataframes(clean_derivative_pivot_df, clean_stock_pivot_df)
  # Write all results
  with pd.ExcelWriter(filepath_output, engine="xlsxwriter", mode="w") as writer:
      export_results(writer, treatment_df,clean_derivative_df, clean_derivative_pivot_df, logistic_df, old_logistic_df, clean_stock_df, clean_stock_pivot_df) 
  # Stop processing thread
  stop_processing = True
  processing_thread.join()
  print("\nAll data exported successfully with iterative results!")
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
        elif ext == ".csv":
           new_df = pd.read_csv(
                path,
                delimiter=";",
                quotechar='"',
                header=0,
                skipinitialspace=False,
                decimal=".",
                thousands=" ",
                dtype=str
            )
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
    "Derivative data",
    "Stock data",
    "New Logistic data",
    "Old Logistic data",
    "Backflush data"
]

class MainApp(tb.Window):
    def __init__(self):
        super().__init__(themename="cosmo")
        self.title("Analyse Besoin")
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
      tb.Label(top, text="Analyse Besoin", font=("Segoe UI",14,"bold")).pack(side=LEFT)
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
                  ("Start Analysis","START"),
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
        "Derivative data",
        "Stock data",
        "New Logistic data",
        "Old Logistic data",
        "Backflush data"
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



if __name__ == "__main__":
    app = MainApp()
    app.mainloop()