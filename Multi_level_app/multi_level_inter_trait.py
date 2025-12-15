import ttkbootstrap as tb
from ttkbootstrap.constants import *
from tkinter import Toplevel, ttk, filedialog, messagebox
import threading
import pandas as pd
import os
from openpyxl import Workbook, load_workbook
import numpy as np
import re
import time
import math
from tkinter import filedialog, BOTH, YES, VERTICAL, HORIZONTAL, BOTTOM, Y, END
####################################################################################################################
stop_processing = False

## file reading writing
# check file statue closed/open 
def is_file_closed(file_path):
    # If the file does not exist, consider it "closed"
    if not os.path.exists(file_path):
        return True
    try:
        # Try to open the file in append mode (which will fail if the file is locked)
        with open(file_path, "a", encoding="utf-8"):
            pass
        return True
    except IOError as e:
        print(f"IOError while checking file: {e}")
        return False
#  clear excel file
def clear_excel(file_path):
    # Overwrite the Excel file with an empty DataFrame
    pd.DataFrame().to_excel(file_path, index=False)
    print(f"\n'{file_path}' has been emptied!")
# clean stock
def clean_stock_process(stock_df):
    #print(stock_df)
    # Make a copy of the input DataFrame to work on
    clean_stock_results = stock_df.copy()

    # Drop rows with indices
    df_clean = clean_stock_results
    
    # Filter rows where "Status" contains specific values
    df_final = df_clean[df_clean["Status"].isin(["IN RACK", "SUPPLIER", "PRINTED", "TRANSIT"])]

    #print(df_final)
    # Create a new column "leadset" by concatenating "Fam" and "Circuit"
    df_final = df_final.assign(leadset=df_final["Fam"].astype(str) + df_final["Circuit"].astype(str))
    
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
    # uppercase
    for col in df_final.columns:
        if col == "Circuit":
            df_final[col] = df_final[col].astype(str).str.upper()

    # Create a pivot table that aggregates the "Qty" values
    clean_stock_pivot_df = df_final.pivot_table(
        index="Circuit",
        columns="Status",
        values="Qty",
        aggfunc="sum"
    ).fillna(0).astype(int).reset_index()
    
    # Add a new column "Total" summing "PRINTED" and "IN RACK" columns if present
    clean_stock_pivot_df["Total"] = clean_stock_pivot_df.filter(items=["PRINTED", "IN RACK"]).sum(axis=1, min_count=1)

    return df_final, clean_stock_pivot_df# merge_pivot_dataframes function
#clean derivative
def clean_derivative_process(derivative_df, logistic_df):
    clean_derivative_df = derivative_df.copy()
    
    # Filter out rows where "Cutting Machine" contains "500"
    df_filtered = clean_derivative_df.copy()
    
    # Create a new column "leadset" by concatenating "INT_FAMILY" and "Circuit Number"
    df_filtered.loc[:, "leadset"] = df_filtered["INT_FAMILY"].astype(str) + df_filtered["Circuit Number"].astype(str)
    
    # Reorder columns so that "leadset" is the first column
    cols = list(df_filtered.columns)
    if "leadset" in cols:
        cols.remove("leadset")
        cols.insert(0, "leadset")
    df_filtered = df_filtered[cols]

    # Clean up any leading/trailing spaces in your join‐keys
    df_filtered['Deriv/Subassy'] = df_filtered['Deriv/Subassy'].str.strip()
    logistic_df['EPN'] = logistic_df['EPN'].str.strip()

    # Now do the merge (no extra space around the dot!):
    df_filter_plan = df_filtered.merge(
        logistic_df[['EPN', 'QTY']],
        left_on='Deriv/Subassy',
        right_on='EPN',
        how='left'
    )

    # Rename QTY to Plan and drop the redundant EPN column
    df_filter_plan.rename(columns={"QTY": "Plan"}, inplace=True)
    df_filter_plan.drop(columns=["EPN"], inplace=True)
    # fill emply plan columns with the 0 as a value
    df_filter_plan["Plan"] = df_filter_plan["Plan"].fillna("0")
    # Convert "Plan" column to numeric, coercing errors to NaN
    df_filter_plan["Plan"] = pd.to_numeric(df_filter_plan["Plan"], errors="coerce")

    # Create a pivot table that aggregates the "Plan" values
    clean_derivative_pivot_df = df_filter_plan.pivot_table(
        index="Circuit Number",
        values="Plan",
        aggfunc="sum"  # Summing values for duplicate groups
    ).fillna(0).astype(int).reset_index()
    
    return df_filter_plan, clean_derivative_pivot_df
# delete all sheet if exist 
def create_sheet(filepath_output, list_grouped_df):
    try:
        workbook = load_workbook(filename=filepath_output)
    except:
        print(f"\n\tError: '{filepath_output}' might be corrupted.\n\tPlease delete the '{filepath_output}' and create a new one with the same name")
        return
    sheets_to_create = [ "Initial Data", "Circuit","Affected data", "Logistic Data", "Engeneering Data", "Derivative Data" , "Derivative Dynamic",
                        "Stock Data","Stock Dynamic", "Sous Fils", "Sous Fils and Circuit", "Explosion Brut", "To Rotary"]

    # "Initial Data", "Logistic Data", "Engeneering Data", "Derivative Data" , "Derivative Dynamic",
    # "Stock Data","Stock Dynamic", "Sous Fils", "Sous Fils et composant", "To Rotary"
    
    # Iterate through list of DataFrames
    for col_name, df in list_grouped_df.items():
        sheets_to_create.append(col_name)
    # Delete specified sheets if they exist
    for sheet in sheets_to_create:
        if sheet not in workbook.sheetnames:
            workbook.create_sheet(title=sheet)              
    workbook.save(filepath_output)
    workbook.close()
    print("\nSheet created successfully!")
# Function to process logistic data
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
# Function to process engineering data
def process_engeneering_data(engeneering_df):
    if engeneering_df.empty:
        return engeneering_df

    if len(engeneering_df.columns) < 1:
        return engeneering_df

    # Select the first column while preserving the DataFrame shape.
    new_engeneering_df = engeneering_df.iloc[:, [0]].copy()
    new_engeneering_df.columns = ["Subassemblies"]
    return new_engeneering_df
#read necessary sheets
def read_sheets(df):
    #print(df)
    # Get "Père et Fils data"
    data_f = df.get("Gamme data", pd.DataFrame())
    #print(data_f)
    # Get "Derivative data"
    # Safely grab each DataFrame (or empty if missing)
    CU_deriv_src = df.get("CU Derivative data", pd.DataFrame())
    LP_deriv_src = df.get("LP Derivative data", pd.DataFrame())

    # Select only the columns you need (use a list!)
    cols = ["Deriv/Subassy", "Circuit Number", "Cutting Machine", "INT_FAMILY"]

    CU_derivative_df = CU_deriv_src.loc[:, cols].copy()
    LP_derivative_df = LP_deriv_src.loc[:, cols].copy()

    # Concatenate them vertically into one DataFrame
    derivative_df = pd.concat(
        [CU_derivative_df, LP_derivative_df],
        ignore_index=True,
        sort=False
    )
    derivative_df = pd.concat([LP_derivative_df, CU_derivative_df], ignore_index=True)
    #print("Derivative columns:", derivative_df.columns.tolist())
    expected_derivative_cols = ["Deriv/Subassy", "Circuit Number", "Cutting Machine",  "INT_FAMILY"]
    if not derivative_df.empty:
        missing = set(expected_derivative_cols) - set(derivative_df.columns)
        if missing:
            print(f"Warning: The following columns are missing in 'Derivative data': {missing}")
            derivative_df = pd.DataFrame()  # Alternatively, handle differently or use the raw data.
        else:
            derivative_df = derivative_df[expected_derivative_cols]
            #rint(derivative_df)

    # Process Logistic data
    logistic_df_raw = df.get("Logistic data", pd.DataFrame())
    logistic_df = process_logistic_data(logistic_df_raw)
    #print(logistic_df)
    # Get and validate "Stock data"
    CU_stock_df = df.get("CU Stock data", pd.DataFrame())
    LP_stock_df = df.get("LP Stock data", pd.DataFrame())
    # Concatenate them vertically into one DataFrame
    stock_df = pd.concat([LP_stock_df, CU_stock_df], ignore_index=True)
    # Select only the columns you need (use a list!) and validate
    expected_stock_cols = ["Cut.Mch", "Circuit", "Fam", "Status", "Qty"]
    if not stock_df.empty:
        missing_stock = set(expected_stock_cols) - set(stock_df.columns)
        if missing_stock:
            print(f"Warning: The following columns are missing in 'Stock data': {missing_stock}")
            stock_df = pd.DataFrame()  # Alternatively, handle differently.
        else:
            stock_df = stock_df[expected_stock_cols]
            #print(stock_df)
    
    # Process Engeneering data
    # Process Engeneering data
    engeneering_df_raw = df.get("Engeneering data", pd.DataFrame())
    #print("Engeneering columns:", engeneering_df_raw.columns.tolist())
    engeneering_df = process_engeneering_data(engeneering_df_raw)
    #print(engeneering_df)
    #print(engeneering_df)
    # Process derivative and stock further (calling your cleaning functions)
    clean_derivative_df, clean_derivative_pivot_df = clean_derivative_process(derivative_df, logistic_df)
    clean_stock_df, clean_stock_pivot_df = clean_stock_process(stock_df)

    return data_f, logistic_df, CU_deriv_src, clean_derivative_df, clean_derivative_pivot_df, clean_stock_df, clean_stock_pivot_df, engeneering_df 
###############################################################################
#machine_data frame
def machine_data(data_f):
    machine_cols = ["Circuit", "Cut.Mch", "Int Fam"]
    machine_df = data_f[machine_cols].copy()
    # Remove leading and trailing spaces from all string columns
    for col in machine_df.columns:
        if machine_df[col].dtype == "object":  # Ensures column contains strings
            machine_df[col] = machine_df[col].str.strip()
    # Drop duplicates based on both columns
    machine_df = machine_df.drop_duplicates(subset=machine_cols)
    machine_df["Leadsetm"] = machine_df["Int Fam"] + machine_df["Circuit"]
    machine_df = machine_df[["Leadsetm", "Cut.Mch"]]
    return machine_df
#data for calculating pending charge
def circuit_data_for_pending_calculation(df):
    pending_needed_data_f = pd.DataFrame({
        "Circuit": df["Circuit"]
                        .astype(str)
                        .str.replace(" ", "", regex=False),
        "Pu":      pd.to_numeric(df["Bundle Qty"], errors="coerce").fillna(0),
        "Max lbl": pd.to_numeric(df["Max nbr lbl"], errors="coerce").fillna(0)
    })

    # Create a flag: True if Pu>0 or Max lbl>0
    pending_needed_data_f["has_values"] = (
        (pending_needed_data_f["Pu"] > 0) |
        (pending_needed_data_f["Max lbl"] > 0)
    )

    # Sort by flag descending so rows with values come first
    pending_needed_data_f = pending_needed_data_f.sort_values(
        by="has_values",
        ascending=False
    )

    # Now drop duplicates, keeping the first (which has data)
    pending_needed_data_f = pending_needed_data_f.drop_duplicates(
        subset="Circuit",
        keep="first"
    ).reset_index(drop=True)

    # Clean up
    pending_needed_data_f = pending_needed_data_f.drop(columns=["has_values"])
    return pending_needed_data_f
# left rigth circuit idetification 
def identify_circuit_left_right(data_f):
    return [col for col in data_f.columns if col.startswith("Circ")]
#affected with change process function
def affected_with_change_process(circuit_data_filtered, engineering_df):
    # Helper: strip spaces from object columns
    def clean_dataframe_spaces(df):
        df = df.copy()
        for col in df.select_dtypes(include=['object']).columns:
            df[col] = df[col].astype(str).str.strip()
        return df

    # Clean both DataFrames
    circuit_data_filtered = clean_dataframe_spaces(circuit_data_filtered)
    engineering_df          = clean_dataframe_spaces(engineering_df)

    # Flatten engineering_df into initial allowed values
    eng_flat = (
        engineering_df
        .stack()
        .dropna()
        .astype(str)
        .unique()
    )
    allowed_values = set(eng_flat)

    # Prepare for iterative expansion
    df                = circuit_data_filtered.copy()
    final_filtered_df = pd.DataFrame()

    # Loop until no new Circuit IDs appear
    while True:
        # Find rows where ANY column matches an allowed value
        mask     = df.apply(lambda row: row.isin(allowed_values), axis=1)
        new_rows = df[mask.any(axis=1)]

        # Stop if no rows match
        if new_rows.empty:
            break

        # Accumulate matching rows
        final_filtered_df = pd.concat([final_filtered_df, new_rows])

        # Identify new Circuit IDs and update allowed_values
        new_circuits = set(new_rows['Circuit']) - allowed_values
        if not new_circuits:
            break
        allowed_values.update(new_circuits)

        # Remove processed rows for efficiency
        df = df[~mask.any(axis=1)]

    # Final cleanup: dedupe, reset index, replace 'nan' strings
    final_filtered_df = (
        final_filtered_df
        .drop_duplicates()
        .reset_index(drop=True)
        .replace('nan', '')
    )

    return final_filtered_df
# process data
def process_data(data_f, engeneering_df):
    # Clean and prepare base data
    circuit_data_columns = ["Type", "Int Fam"] + identify_circuit_left_right(data_f)
    #print(data_f.columns)
    circuit_data = data_f[circuit_data_columns]
    #pending data farme
    pending_needed_data_f = circuit_data_for_pending_calculation(data_f)
    # Filter valid rows and clean data
    circuit_data_filtered = circuit_data[
        data_f["Type"].notna() & 
        (data_f["Type"].str.strip() != "")
    ].dropna(axis=1, how='all')
    #print(F"circuit_data_filtered:{circuit_data_filtered}")
    # Melt to get parent-child pairs
    brut_data = circuit_data_filtered.drop(columns=["Type", "Int Fam"])
    
    affected_df = affected_with_change_process(brut_data, engeneering_df)

    #print(f"brut data{brut_data}")
    #print(affected_df)
    # Convert column to string type
    brut_data_melted = affected_df.melt(
        id_vars=["Circuit"], 
        value_name="Circ Left/Right"
    )[["Circuit", "Circ Left/Right"]]

    brut_data_melted["Circ Left/Right"] = brut_data_melted["Circ Left/Right"].astype(str)
    brut_data_melted["Circ Left/Right"] = brut_data_melted["Circ Left/Right"].replace("nan", "")
    brut_data_striped = brut_data_melted[
        (brut_data_melted["Circ Left/Right"].str.strip() != "") &
        (brut_data_melted["Circ Left/Right"].str.strip().notna())
    ]
    # Clean and sort
    brut_data_sorted = brut_data_striped.sort_values(by="Circuit")
    # data frame
    brut_data_to_excel = pd.DataFrame({
                                        "Père": brut_data_sorted["Circuit"].str.strip(),
                                        "Fils": brut_data_sorted["Circ Left/Right"]
                                    })
    #print(F"brut_data_to_excel:{brut_data_to_excel}")
    brut_data_f = pd.DataFrame({
                                "Circuit": brut_data_sorted["Circuit"].str.strip(),
                                "Circ Left/Right": brut_data_sorted["Circ Left/Right"]
                            })
    #print(F"brut_data_f:{brut_data_f}")
    #print(brut_data_frame.columns)
    return brut_data_f ,circuit_data_filtered, brut_data_to_excel, affected_df, pending_needed_data_f
# function for finding to rotary referance
def create_children_all_in_one(df_result, brut_data):
    # Step 1. Melt df_result: create one column containing all cell values.
    melted = df_result.melt(value_name="all_sous_fils_circuit")
    # Keep only the new column; drop NaNs and empty strings, and remove duplicates.
    melted = (melted[['all_sous_fils_circuit']]
            .dropna()
            .query("all_sous_fils_circuit != ''")
            .drop_duplicates()
            .reset_index(drop=True))
    
    # Step 2. Merge with brut_data.
    # Here we assume that brut_data's "Circuit" column serves as the parent's key.
    # (If your raw data instead has a column "père", adjust the right_on accordingly.)
    melted["all_sous_fils_circuit"] = melted["all_sous_fils_circuit"].astype(str)
    brut_data["Circuit"] = brut_data["Circuit"].astype(str)
    #merge data
    merged = pd.merge(
        melted, 
        brut_data, 
        left_on="all_sous_fils_circuit", 
        right_on="Circuit", 
        how="left"
    )  
    # Step 3. Select just two columns: the original node and its corresponding "Circ Left/Right"
    result_df = merged[['all_sous_fils_circuit', 'Circ Left/Right']].copy()
    # Optionally, rename columns so that the melted node value appears as "Circuit"
    result_df.rename(columns={'all_sous_fils_circuit': 'Circuit'}, inplace=True)
    #print(f"create_children_all_in_one: {result_df}")
    return result_df
# function for finding the LP hierarchy avec sont composant
def build_sous_fils_composant(df_result, brut_data, setcirc):
    # Combine all values from df_result columns into one series and drop missing values.
    combined_series = pd.concat([df_result[col].dropna() for col in df_result.columns]).unique()
    
    # Create a new DataFrame with a single column "Circuit"
    new_df_result = pd.DataFrame(combined_series, columns=["Circuit"])
    
    # Trim trailing spaces from 'Circuit' and 'Circ Left/Right'
    new_df_result["Circuit"] = new_df_result["Circuit"].astype(str).str.rstrip()
    brut_data["Circuit"] = brut_data["Circuit"].astype(str).str.rstrip()
    brut_data["Circ Left/Right"] = brut_data["Circ Left/Right"].astype(str).str.rstrip()
    
    # Filter brut_data so that only rows with a Circuit value found in new_df_result are retained.
    filtered_brut = brut_data[brut_data["Circuit"].isin(new_df_result["Circuit"])]
    
    # Build a mapping dictionary from filtered brut_data.
    mapping_dict = filtered_brut.groupby("Circuit")["Circ Left/Right"].agg(list).to_dict()
    
    # Convert mapping_dict to a DataFrame with two columns.
    df_mapping = pd.DataFrame({
        "Circuit": list(mapping_dict.keys()),
        "Circ Left/Right": list(mapping_dict.values())
    })
    
    # --- Build Hierarchical Structure via DFS ---
    # Create a dictionary for DFS traversal.
    mapping = df_mapping.set_index("Circuit")["Circ Left/Right"].to_dict()
    
    # Identify all children from the dictionary.
    all_children = {child for children in mapping.values() for child in children}
    
    # Determine root nodes: those circuits that never appear as a child.
    roots = [parent for parent in mapping.keys() if parent not in all_children]
    
    all_paths = []  # Store every hierarchical branch (path)

    def dfs(current, path):
        """Depth-first traversal to build hierarchy paths."""
        children = mapping.get(current, [])
        if not children:  # Leaf node reached.
            all_paths.append(path.copy())
        else:
            for child in children:
                if child in path:  # Prevent cycles.
                    continue
                path.append(child)
                dfs(child, path)
                path.pop()
    
    # Run DFS from each root.
    for root in roots:
        dfs(root, [root])
    
    # Determine maximum depth among all paths.
    max_depth = max(len(path) for path in all_paths)
    
    # Dynamically define column names: first column is "Père", second "Fils", then "sous_Fils1", etc.
    columns = ["Père"]
    if max_depth >= 2:
        columns.append("Fils")
    for level in range(2, max_depth):
        columns.append(f"sous_Fils{level-1}")
    
    # Build the hierarchical DataFrame by padding each branch with empty strings.
    structured_df = pd.DataFrame(
        [path + [""] * (max_depth - len(path)) for path in all_paths],
        columns=columns
    )
    
    # --- Fill empty cells with the last non-empty value from left in each row ---
    def fill_empty(row):
        last_val = ""
        for col in structured_df.columns:
            if pd.isna(row[col]) or row[col] == "":
                row[col] = last_val
            else:
                last_val = row[col]
        return row

    structured_df = structured_df.apply(fill_empty, axis=1)
    
    # --- Move rows to Error_data if the 'Père' value is not unique in that row ---
    # (i.e. if the value in the "Père" column appears more than once in that row)
    def is_error_row(row):
        # Count how many times the first column's value (Père) appears in the entire row.
        return row.tolist().count(row.iloc[0]) > 1

    mask_error = structured_df.apply(is_error_row, axis=1)
    #Error_data = structured_df[mask_error].copy()
    structured_df = structured_df[~mask_error]

    # Identify the last column
    last_col = structured_df.columns[-1]
    # Apply transformation: Replace values not in setcircuit with an empty string
    structured_df[last_col] = structured_df[last_col].apply(lambda x: x if x not in setcirc else "")
    # Rename the last column to "Circuit"
    structured_df.rename(columns={last_col: "Circuit"}, inplace=True)
    #print(F"structured_df:{structured_df}")
    return structured_df
# function for finding the LP hierarchy 
def classify_data(brut_data, circuit_filtered, target_parent=None):
    setcirc = set(circuit_filtered["Circuit"].str.strip())
    # Identify categories and filter out unique children.
    all_parents = set(
        brut_data["Circuit"]
        .astype(str)
        .apply(lambda x: x.replace(" ", ""))
    )
    all_children = set(
        brut_data["Circ Left/Right"]
        .astype(str)
        .apply(lambda x: x.replace(" ", ""))
    )
    unique_children = all_children - all_parents  # Children that never appear as parents

    # Filter out rows where "Circ Left/Right" contains a unique child.
    no_children_data = brut_data[
        ~brut_data["Circ Left/Right"]
        .astype(str)
        .apply(lambda x: x.replace(" ", ""))
        .isin(unique_children)
    ]
    # Create a new DataFrame with renamed columns and remove spaces.
    no_children_data_frame = pd.DataFrame({
        "Père": no_children_data["Circuit"].astype(str).apply(lambda x: x.replace(" ", "")),
        "Fils": no_children_data["Circ Left/Right"].astype(str).apply(lambda x: x.replace(" ", ""))
    })

    # Build a dictionary mapping each parent ("Père") to a list of its children ("Fils").
    mapping = (no_children_data_frame
            .groupby("Père")["Fils"]
            .apply(lambda x: [item.replace(" ", "") for item in x])
            .to_dict())

    # Clean target_parent if provided.
    if target_parent is not None:
        target_parent = target_parent.replace(" ", "")

    # DFS traversal to extract all branch paths.
    all_paths = []

    def dfs(current, current_path):
        children = mapping.get(current, [])
        if not children:
            all_paths.append(current_path.copy())
        else:
            for child in children:
                current_path.append(child)
                dfs(child, current_path)
                current_path.pop()

    def build_flat_structure(paths):
        if not paths:
            return pd.DataFrame()  # Return an empty DataFrame if no paths are found.
        max_depth = max(len(path) for path in paths)
        columns = []
        if max_depth > 0:
            columns.append("Père")
        if max_depth > 1:
            columns.append("Fils")
        for level in range(2, max_depth):
            columns.append(f"sous_Fils{level-1}")
        rows = [path + [""] * (max_depth - len(path)) for path in paths]
        return pd.DataFrame(rows, columns=columns)

    if target_parent is not None and target_parent in mapping:
        dfs(target_parent, [target_parent])
        df_result = build_flat_structure(all_paths)
        # For target branch, missing_circuits is not used.
        missing_circuits = []
    else:
        # Determine root nodes (parents that are not mentioned as a child)
        fils_set = set(no_children_data_frame["Fils"].unique())
        roots = [parent for parent in mapping.keys() if parent not in fils_set]
        all_result_paths = []
        for root in roots:
            all_paths = []  # Reset for each root.
            dfs(root, [root])
            all_result_paths.extend(all_paths)
        df_result = build_flat_structure(all_result_paths)
        # Determine which circuits from 'all_parents' did not appear in df_result.
        result_values = set()
        if not df_result.empty:
            for col in df_result.columns:
                result_values.update(
                    df_result[col]
                    .dropna()
                    .astype(str)
                    .str.strip()
                    .unique()
                )
        missing_circuits = sorted(list(all_parents - result_values))
    #print(F"df_result:{df_result}")
    df_children_details = create_children_all_in_one(df_result, brut_data)
    try:
        structured_df = build_sous_fils_composant(df_result, brut_data, setcirc)
    except ValueError as ve:
        if "No objects to concatenate" in str(ve):
            structured_df = pd.DataFrame()
        else:
            raise
    if target_parent is not None:
        return df_result, missing_circuits, df_children_details, structured_df
    else:
        return df_result, missing_circuits, structured_df
# function to return the circuits of create_children_all_in_one function that return only LP referances  
def build_missing_circuits_df(brut_data, missing_circuits, circuit_filtered):
    # Return an empty DataFrame with the correct structure if missing_circuits is empty.
    columns = ["Fils", "source", "OBS Sheet", "Circ Left/Right", "F/SF", "Int Fam", "Leadset"]
    if not missing_circuits:
        return pd.DataFrame(columns=columns)
    
    if brut_data.empty or circuit_filtered.empty:
        return pd.DataFrame(columns=columns)
    
    # Prepare circuit_data: keep only "Int Fam" and "Circuit" columns from circuit_filtered.
    circuit_data = circuit_filtered.copy()[["Int Fam", "Circuit"]]
    circuit_data["Circuit"] = circuit_data["Circuit"].astype(str).str.strip()

    # Convert missing_circuits into a DataFrame for merging (ensuring each is stripped string).
    missing_df = pd.DataFrame({"Père": [str(c).strip() for c in missing_circuits]})
    
    # Clean brut_data for safe matching.
    brut_data_clean = brut_data.copy()
    brut_data_clean["Circuit_clean"] = brut_data_clean["Circuit"].astype(str).str.strip()
    brut_data_clean["Circ_Left_Right_clean"] = brut_data_clean["Circ Left/Right"].astype(str).str.strip()
    
    # Merge missing_df with brut_data_clean where "Père" matches the cleaned "Circuit".
    merged_df = pd.merge(
        missing_df,
        brut_data_clean[["Circuit_clean", "Circ_Left_Right_clean"]],
        left_on="Père",
        right_on="Circuit_clean",
        how="left"
    )
    
    # Build the final DataFrame and rename columns.
    final_df = merged_df[["Père", "Circ_Left_Right_clean"]].rename(
        columns={"Circ_Left_Right_clean": "Circ Left/Right"}
    )
    
    # Add the "Int Fam" column by merging final_df with circuit_data.
    # The match is performed where final_df["Père"] equals circuit_data["Circuit"].
    final_df = pd.merge(final_df, circuit_data, left_on="Père", right_on="Circuit", how="left")
    
    # Ensure "Int Fam" is not missing.
    final_df["Int Fam"] = final_df["Int Fam"].fillna("")
    
    # Add constant columns: set "source" to empty, and "F/SF" to "F".
    final_df["source"] = ""
    final_df["F/SF"] = "F"
    
    # Drop the extra "Circuit" column coming from the merge.
    final_df = final_df.drop(columns=["Circuit"])
    
    # Create the "Leadset" column by concatenating "Int Fam" and "Père".
    final_df["Leadset"] = final_df["Int Fam"].astype(str) + "" + final_df["Père"].astype(str)
    
    # Rename "Père" to "Fils" for the final structure.
    final_df = final_df.rename(columns={"Père": "Fils"})
    
    # Add an empty "OBS Sheet" column.
    final_df["OBS Sheet"] = ""
    # Identify the highest OBS

    final_df["Direction"] = "To Rotary Simple"



    columns2 = ["Fils", "source", "OBS Sheet", "Direction", "Circ Left/Right", "F/SF", "Int Fam", "Leadset"]
    # Reorder columns to match the desired final structure.
    final_df = final_df[columns2]
    
    return final_df           
#################################################################################
# Templates creation 
# function to create the grouped data frame for each child column
def create_grouped_dataframes(df_result, circuit_filtered, brut_data_to_excel):
    # If df_result is empty, fallback to brut_data_to_excel and process it the same way.
    if df_result.empty:
        print("Warning: df_result is empty. Using brut_data_to_excel instead.")
        # Create a DataFrame from the "Père" column of brut_data_to_excel.
        df_result = pd.DataFrame(brut_data_to_excel["Père"])
    
    # Remove extra whitespace from all object columns in df_result.
    for col in df_result.select_dtypes(include=['object']).columns:
        df_result[col] = df_result[col].map(lambda x: x.strip() if isinstance(x, str) else x)
    
    print("Grouping......")
    grouped_dataframes = {}
    cols = df_result.columns.tolist()
    n = len(cols)
    grp = n

    # First group: use the first column (as single‑column group) and add a constant "source" column.
    first_df = df_result[[cols[0]]].copy()
    first_df["source"] = ""
    grouped_dataframes[f"OBS-{grp}"] = first_df
    grp -= 1

    # Create sliding two‑column groups: the left column is renamed to "source".
    for i in range(n - 1):
        tmp = df_result[[cols[i], cols[i+1]]].copy()
        tmp.rename(columns={cols[i]: "source"}, inplace=True)
        grouped_dataframes[f"OBS-{grp}"] = tmp
        grp -= 1

    # Clean out rows that are completely blank (except in the first group).
    for key, group_df in list(grouped_dataframes.items())[1:]:
        grouped_dataframes[key] = (
            group_df.replace("", np.nan, regex=True)
                    .dropna(how="all")
                    .copy()
        )
    
    # --- Clean whitespace in circuit_filtered ---
    # Apply strip() to every object (string) column in circuit_filtered.
    circuit_filtered = circuit_filtered.apply(lambda col: col.str.strip() if col.dtype == object else col)
    
    # Build the mapping for "Int Fam" from the circuit table.
    int_fam_map = circuit_filtered.set_index("Circuit")["Int Fam"].to_dict()
    
    # Prepare circuit data for enrichment:
    # Drop "Type" and "Int Fam" from a working copy so we only have the circuit detail columns.
    cf = circuit_filtered.copy().drop(columns=["Type", "Int Fam"], errors='ignore')
    cf["Circuit"] = cf["Circuit"].astype(str).str.strip()  # Normalize the merge key.
    # Identify circuit columns (those starting with "Circ Left" or "Circ Right").
    circ_cols = [col for col in cf.columns if col.startswith("Circ Left") or col.startswith("Circ Right")]
    
    # Build a set of circuit values for F/SF classification.
    circuit_set = set(circuit_filtered["Circuit"].dropna().astype(str).str.strip().unique())
    
    # Process each grouped DataFrame.
    for key, df in grouped_dataframes.items():
        # Determine the key column (the one that is not "source") and clean its entries.
        key_col = next(col for col in df.columns if col != "source")
        df[key_col] = df[key_col].astype(str).str.strip()
        
        # Merge with the circuit data using the key column.
        enriched = df.merge(cf, how="left", left_on=key_col, right_on="Circuit").drop(columns=["Circuit"])
        
        # Melt the circuit columns so that each nonempty value becomes a separate row.
        value_vars = [col for col in circ_cols if col in enriched.columns]
        if value_vars:
            melted = enriched.melt(
                id_vars=df.columns.tolist(), 
                value_vars=value_vars, 
                value_name="Circ Left/Right"
            )
            # Clean the circuit values.
            melted["Circ Left/Right"] = (
                melted["Circ Left/Right"]
                .astype(str)
                .replace("nan", "")
                .str.strip()
            )
            # Keep only rows where a circuit value exists.
            melted = melted[melted["Circ Left/Right"] != ""].copy()
            # --- Explosion Wire ---
            # If any cell in "Circ Left/Right" contains multiple circuit values separated by semicolons,
            # split them and then explode so that each value gets its own row.
            melted["Circ Left/Right"] = melted["Circ Left/Right"].str.split(";")
            melted = melted.explode("Circ Left/Right")
            melted["Circ Left/Right"] = melted["Circ Left/Right"].str.strip()
        else:
            melted = enriched.copy()
            melted["Circ Left/Right"] = ""
        
        # Drop duplicate rows if the same key/source/circuit combination shows up.
        melted = melted.drop_duplicates(subset=[key_col, "source", "Circ Left/Right"])
        
        # Classify "F/SF": if the circuit value is found in our circuit_set, label it as "SF", otherwise "F".
        melted["F/SF"] = melted["Circ Left/Right"].apply(lambda x: "SF" if x in circuit_set else "F")
        
        # Re-add "Int Fam" information using the mapping.
        melted["Int Fam"] = melted[key_col].map(int_fam_map).fillna("")
        
        # Create the "Leadset" column by concatenating "Int Fam" and the key column.
        melted["Leadset"] = melted["Int Fam"].astype(str) + "" + melted[key_col].astype(str)
        
        # Define final columns.
        final_cols = [key_col, "Circ Left/Right", "F/SF", "Int Fam"]
        if "source" in df.columns:
            final_cols.insert(1, "source")
        final_cols.append("Leadset")
        
        melted = melted.sort_values(by=key_col).reset_index(drop=True)
        grouped_dataframes[key] = melted[final_cols]
    # Identify the highest OBS
    sorted_keys = sorted(grouped_dataframes.keys(), key=lambda k: int(k.split("-")[1]), reverse=True)
    highest_obs = sorted_keys[0] if sorted_keys else None

    # Assign direction based on OBS hierarchy
    for key in grouped_dataframes.keys():
        grouped_dataframes[key]["Direction"] = "To Rotary Complex" if key == highest_obs else "To LP"

    # --- Add "OBS Sheet" column based on group order ---
    sorted_keys = sorted(grouped_dataframes.keys(), key=lambda k: int(k.split("-")[1]), reverse=True)
    prev_key = None
    for key in sorted_keys:
        if prev_key is None:
            grouped_dataframes[key]["OBS Sheet"] = ""
        else:
            grouped_dataframes[key]["OBS Sheet"] = prev_key
        prev_key = key
    
    # Final column reordering: rename the first column to "Subassembly" and enforce the desired order.
    desired_order = ["Subassembly", "source", "OBS Sheet", "Direction", "Circ Left/Right", "F/SF", "Int Fam", "Leadset"]
    for key, df in grouped_dataframes.items():
        first_col = df.columns[0]
        df.rename(columns={first_col: "Subassembly"}, inplace=True)
        existing_cols = [col for col in desired_order if col in df.columns]
        grouped_dataframes[key] = df[existing_cols]
        
    return grouped_dataframes
# structured wire fini
def create_structured_wire_fini(df_missing, grouped_dataframes):
    # Standardize df_missing structure
    if not df_missing.empty:
        # If df_missing comes with the column "Fils", rename it to "Circ_Left_Right"
        if "Fils" in df_missing.columns:
            df_missing = df_missing.rename(columns={"Fils": "Subassembly", "Circ Left/Right": "Circ_Left_Right"})
        # Ensure the expected structure exists in df_missing
        for col in ["Subassembly", "source", "OBS Sheet", "Direction", "Circ_Left_Right", "F/SF", "Int Fam", "Leadset"]:
            if col not in df_missing.columns:
                df_missing[col] = ""
        # Reorder the columns to the defined structure
        df_missing = df_missing[["Subassembly", "source", "OBS Sheet", "Direction", "Circ_Left_Right", "F/SF", "Int Fam", "Leadset"]]    
    # Process each grouped DataFrame
    processed_dfs = []
    for df in grouped_dataframes.values():
        df = df.copy()
        # Rename the first column (whatever its original name is) to "Père"
        cols = df.columns.tolist()
        cols[0] = "Subassembly"
        # Also, standardize the circuit column: rename "Circ Left/Right" to "Circ_Left_Right"
        cols = [ "Circ_Left_Right" if col=="Circ Left/Right" else col for col in cols ]
        df.columns = cols
        # Verify that the required columns are present; if not, add them with empty strings
        for col in ["Subassembly", "source", "OBS Sheet", "Direction", "Circ_Left_Right", "F/SF", "Int Fam", "Leadset"]:
            if col not in df.columns:
                df[col] = ""
        # Reorder the DataFrame columns to the expected structure
        df = df[["Subassembly", "source", "OBS Sheet", "Direction", "Circ_Left_Right", "F/SF", "Int Fam", "Leadset"]]
        processed_dfs.append(df)    
    # Combine df_missing (if not empty) with all processed grouped DataFrames
    if not df_missing.empty:
        combined_df = pd.concat([df_missing] + processed_dfs, ignore_index=True)
    else:
        combined_df = pd.concat(processed_dfs, ignore_index=True)
    combined_df = combined_df[combined_df["F/SF"] == "F"]
    return combined_df
# OBS
def create_structured_subassebly(list_grouped_df):
    #print(list_grouped_df)
    processed_dfs = []
    
    # Iterate over the dictionary's values (each should be a DataFrame)
    for key, df in list_grouped_df.items():
        # Ensure the item is a DataFrame (convert if possible, or skip otherwise)
        if isinstance(df, pd.DataFrame):
            df = df.copy()
        else:
            try:
                df = pd.DataFrame(df)
            except Exception as e:
                print(f"Skipping key {key} due to conversion error: {e}")
                continue

        # Rename the first column to "Père" (if it exists)
        cols = df.columns.tolist()
        if cols: 
            cols[0] = "Subassembly"
        else:
            continue  # Skip if there are no columns
        
        # Standardize column names: rename "Circ Left/Right" to "Circ_Left_Right"
        cols = ["Circ_Left_Right" if col == "Circ Left/Right" else col for col in cols]
        df.columns = cols
        
        # Ensure that the required columns exist; if not, add them with empty strings
        for col in ["Subassembly", "source", "OBS Sheet", "Direction", "Circ_Left_Right", "F/SF", "Int Fam", "Leadset"]:
            if col not in df.columns:
                df[col] = ""
                
        # Reorder the DataFrame columns to the expected structure
        df = df[["Subassembly", "source", "OBS Sheet", "Direction", "Circ_Left_Right", "F/SF", "Int Fam", "Leadset"]]
        processed_dfs.append(df)
    
    # If no valid DataFrames were processed, return an empty DataFrame with the expected columns.
    if not processed_dfs:
        return pd.DataFrame(columns=["Subassembly", "source", "OBS Sheet", "Direction", "Circ_Left_Right", "F/SF", "Int Fam", "Leadset"])
    
    # Combine all processed DataFrames into one DataFrame
    combined_df = pd.concat(processed_dfs, ignore_index=True)
    
    # Filter: keep only rows where "F/SF" equals "F"
    combined_df = combined_df[combined_df["F/SF"] != "F"]
    print()
    return combined_df
#final structure
def create_f_structured_df(sub_structured_wire_fini, sub_structured_subassebly, missing_circuits, list_grouped_df):
    # Convert missing_circuits to a set (if it's not already)
    missing_circuits = set(missing_circuits)

    # Extract the highest OBS number
    obs_keys = [key for key in list_grouped_df.keys() if key.startswith("OBS-")]
    highest_obs = max(obs_keys, key=lambda x: int(x.split("-")[1])) if obs_keys else None

    # Assign to set and name
    first_OBS_list_set = set(list_grouped_df.get(highest_obs, [])) if highest_obs else set()
    first_OBS_list_name = highest_obs

    # Select required columns
    f_wire = sub_structured_wire_fini[["Int Fam", "Subassembly", "source", "OBS Sheet", "Direction", "Circ_Left_Right", "F/SF", "Leadset"]]
    f_as = sub_structured_subassebly[["Int Fam", "Subassembly", "source", "OBS Sheet", "Direction", "Circ_Left_Right", "F/SF", "Leadset"]]

    # Concatenate both DataFrames
    combined_df = pd.concat([f_wire, f_as], ignore_index=True)
    f_wire_df = combined_df[["Circ_Left_Right", "Direction", "Int Fam", "source", "OBS Sheet", "F/SF", "Leadset", "Subassembly"]]
    f_as_df = combined_df[["Subassembly", "Direction", "Int Fam", "source", "OBS Sheet", "F/SF", "Leadset"]]

    # Rename column in f_wire_df
    f_wire_df = f_wire_df.rename(columns={"Circ_Left_Right": "Circuit"})
    
    # Filter f_wire_df for "F/SF" values equal to "F"
    f_wire_df = f_wire_df[f_wire_df["F/SF"] == "F"]

    # Replace all "source" values with "Subassembly"
    f_wire_df["source"] = f_wire_df["Subassembly"]

    # Function to decrement OBS values
    def decrement_obs(value):
        match = re.match(r"OBS-(\d+)", value)
        if match:
            number = int(match.group(1))  # Extract the numeric part
            return f"OBS-{number - 1}" if number > 1 else "OBS-1"  # Prevent OBS-0
        return value

    # Apply the function to update "OBS Sheet" dynamically
    f_wire_df["OBS Sheet"] = f_wire_df["OBS Sheet"].apply(decrement_obs)
    
    # Replace empty values with None
    f_wire_df["OBS Sheet"] = f_wire_df["OBS Sheet"].replace("", None)

    # Ensure modifications apply correctly by making explicit copies
    f_wire_df = f_wire_df.copy()
    f_as_df = f_as_df.copy()

    # Update "OBS Sheet" based on "Direction"
    f_wire_df.loc[f_wire_df["Direction"] == "To Rotary Complex", "OBS Sheet"] = first_OBS_list_name
    f_wire_df.loc[f_wire_df["Direction"] == "To Rotary Simple", "OBS Sheet"] = "To Rotary"

    f_as_df.loc[f_as_df["Direction"] == "To Rotary Complex", "OBS Sheet"] = first_OBS_list_name
    f_as_df.loc[f_as_df["Direction"] == "To Rotary Simple", "OBS Sheet"] = "To Rotary"

    # Conditionally fill empty "OBS Sheet" only if "source" is in missing_circuits
    f_wire_df.loc[f_wire_df["source"].isin(missing_circuits), "OBS Sheet"] = f_wire_df["OBS Sheet"].fillna("To Rotary")

    # Sort DataFrames
    f_as_df = f_as_df.sort_values(by=["F/SF", "source"], ascending=[False, True])

    # Remove duplicate "Subassembly" rows in f_as_df
    f_as_df = f_as_df.drop_duplicates(subset=["Subassembly", "source"])

    # Drop "Subassembly" from f_wire_df
    f_wire_df = f_wire_df.drop(columns=["Subassembly"])

    # Final sorting
    f_wire_df = f_wire_df.sort_values(by="source", ascending=True)
    f_as_df = f_as_df.sort_values(by="source", ascending=True)

    return f_as_df, f_wire_df
#### RTP application from previous function
# explosion OBS
def create_explosion_OBS(list_grouped_df, clean_derivative_pivot_df, clean_stock_pivot_df): 
    # 0. Early exit 
    if not list_grouped_df: 
        print("Error: list_grouped_df is empty.")
        return {}
    # 1. Get the top‐level DataFrame
    first_key = next(iter(list_grouped_df))
    prev_df   = list_grouped_df[first_key].copy()
    
    # 2. Merge in plan quantities
    prev_df = pd.merge(
        prev_df,
        clean_derivative_pivot_df,
        left_on="Subassembly",
        right_on="Circuit Number",
        how="left"
    )
    prev_df["Plan"] = prev_df.get("Plan", 0).fillna(0)
    prev_df = prev_df.drop(columns=["Circuit Number"], errors="ignore")

    # 3. Merge in stock quantities
    prev_df = pd.merge(
        prev_df,
        clean_stock_pivot_df,
        left_on="Subassembly",
        right_on="Circuit",
        how="left"
    )

    # 4. Convert to numeric & fill missing for IN RACK, PRINTED, Plan
    for col in ["IN RACK", "PRINTED", "Plan"]:
        prev_df[col] = pd.to_numeric(prev_df.get(col, 0), errors="coerce").fillna(0)

    # 5. Rename Plan → RTP & drop extra columns
    prev_df = prev_df.rename(columns={"Plan": "RTP"})
    prev_df = prev_df.drop(columns=["Circuit", "Total"], errors="ignore")

    # 6. Compute top‐level gaps
    prev_df["Gap net"]   = prev_df["RTP"] - (prev_df["IN RACK"] + prev_df["PRINTED"])
    prev_df["Gap inter"] = prev_df["RTP"] - prev_df["IN RACK"]

    # 7. Prepare for iteration
    gap_inter_column = (
        prev_df[["Subassembly", "Circ Left/Right", "Gap inter"]]
        .rename(columns={"Subassembly": "Circ", "Circ Left/Right": "Circuit1"})
    )
    processed_dfs_dict = { first_key: prev_df }

    remaining_keys = list(list_grouped_df.keys())[1:]

    # 8. Drill down through each lower hierarchy
    for key in remaining_keys:
        current_df = list_grouped_df[key].copy()
        gap_inter_column["Gap inter"] = gap_inter_column["Gap inter"].clip(lower=0)
        # 8a. Aggregate & dedupe the previous level’s Gap inter
        gap_inter_column["Gap inter"] = gap_inter_column["Gap inter"].fillna(0)
        gap_inter_column = (
            gap_inter_column
            .drop_duplicates(subset=["Circ"], keep="first")
            .groupby(
            ["Circ", "Circuit1"],
            as_index=False
            )["Gap inter"]
            .sum()
        )
        #print(current_df.columns)
        #print(gap_inter_column.columns)
        # 8b. Merge the propagated Gap inter in as the new RTP
        merged_df = pd.merge(
            current_df,
            gap_inter_column,
            left_on="source",
            right_on="Circ",
            how="left"
        ).drop(columns=["Circ"], errors="ignore")
        merged_df = merged_df.rename(columns={"Gap inter": "RTP"})
        #print(clean_stock_pivot_df.columns)
        # 8c. Merge stock data and coerce types
        merged_df = pd.merge(
            merged_df,
            clean_stock_pivot_df,
            left_on="Subassembly",
            right_on="Circuit",
            how="left"
        ).drop(columns=["Circuit", "Total"], errors="ignore")

        for col in ["IN RACK", "PRINTED", "RTP"]:
            merged_df[col] = pd.to_numeric(merged_df.get(col, 0), errors="coerce").fillna(0)

        # 8d. Compute this level’s gaps
        merged_df["Gap net"]   = merged_df["RTP"] - (merged_df["IN RACK"] + merged_df["PRINTED"])

        # If you need “Gap inter” = (sum of all RTP per circuit) – IN RACK:
        merged_df["Total_RTP"] = merged_df.groupby(
                ["Subassembly", "Circ Left/Right"]
            )["RTP"].transform("sum")
        
        merged_df["Gap inter"] = merged_df["Total_RTP"] - merged_df["IN RACK"]
        merged_df["Gap inter"] = merged_df["Gap inter"].clip(lower=0)
        merged_df = merged_df.drop(columns=["Total_RTP","Circuit1"])
        #print(merged_df.columns)
        # 8e. Build the next iteration’s gap_inter_column
        gap_inter_column = (
            merged_df[["Subassembly", "Circ Left/Right", "Gap inter"]].rename(columns={"Subassembly": "Circ", "Circ Left/Right": "Circuit1"})
        )

        # 8f. Store processed DataFrame
        processed_dfs_dict[key] = merged_df
    # 9. Return all levels
    return processed_dfs_dict
# explosion Wire
def create_explosion_wire(explosion_OBS, df_missing,clean_derivative_pivot_df, clean_stock_pivot_df):
    # copy data
    to_rotary_df = df_missing.copy()  
    # Merge prev_df with clean_derivative_pivot_df on "Subassembly" == "Circuit Number"
    to_rotary_df = pd.merge(
        to_rotary_df, 
        clean_derivative_pivot_df, 
        left_on="Fils", 
        right_on="Circuit Number", 
        how="left"
    )

    # Handle missing Plan values
    to_rotary_df["Plan"] = to_rotary_df["Plan"].fillna("0")
    to_rotary_df = to_rotary_df.drop(columns=["Circuit Number"])  # Remove duplicate Circuit Number
    
    # Merge prev_df with clean_stock_pivot_df on "Subassembly" == "Circuit"
    to_rotary_df = pd.merge(
        to_rotary_df, 
        clean_stock_pivot_df, 
        left_on="Fils", 
        right_on="Circuit", 
        how="left"
    )

    # Ensure numeric conversions
    to_rotary_df["IN RACK"] = pd.to_numeric(to_rotary_df["IN RACK"], errors="coerce").fillna(0)
    to_rotary_df["PRINTED"] = pd.to_numeric(to_rotary_df["PRINTED"], errors="coerce").fillna(0)
    to_rotary_df["Plan"] = pd.to_numeric(to_rotary_df["Plan"], errors="coerce").fillna(0)

    # Rename "Plan" to "RTP"
    to_rotary_df = to_rotary_df.rename(columns={"Plan": "RTP"})
    to_rotary_df = to_rotary_df.drop(columns=["Circuit", "Total"])  # Drop Circuit after merging

    # Calculate "Gap net" and "Gap inter"
    to_rotary_df["Gap net"] = to_rotary_df["RTP"] - (to_rotary_df["IN RACK"] + to_rotary_df["PRINTED"])
    to_rotary_df["Gap inter"] = to_rotary_df["RTP"] - to_rotary_df["IN RACK"]
    explosion_wire = to_rotary_df.copy()

    return explosion_wire
################################################################################
# Templates RTP wire creation
def create_template_wire_Fini(explosion_OBS, explosion_wire):
    processed_dfs = []
    #print(explosion_OBS)
    #print(explosion_wire)
    # Ensure explosion_OBS and explosion_wire are not empty
    if not explosion_OBS and not explosion_wire:
        print("Error: Both explosion_OBS and explosion_wire are empty.")
        return pd.DataFrame(columns=["Fils", "source", "OBS Sheet", "Circ Left/Right", "F/SF", "Int Fam", "Leadset", 
                                    "RTP", "IN RACK", "PRINTED", "Gap net", "Gap inter"])

    # Standardize explosion_wire structure if it's not empty
    if not explosion_wire.empty:
        if "Fils" in explosion_wire.columns:
            explosion_wire = explosion_wire.rename(columns={"Fils": "Subassembly"})
        if "Circ Left/Right" in explosion_wire.columns:
            explosion_wire = explosion_wire.rename(columns={"Circ Left/Right": "Circ_Left_Right"})

        # Ensure required columns exist
        required_columns = ["Subassembly", "source", "OBS Sheet", "Circ_Left_Right", "F/SF", "Int Fam", "Leadset", 
                            "RTP", "IN RACK", "PRINTED", "Gap net", "Gap inter"]
        for col in required_columns:
            if col not in explosion_wire.columns:
                explosion_wire[col] = "" if col in ["Subassembly", "source", "OBS Sheet", "Circ_Left_Right", 
                                                    "F/SF", "Int Fam", "Leadset"] else 0
        
        # Reorder columns
        explosion_wire = explosion_wire[required_columns]

    # Process each DataFrame in explosion_OBS
    for df in explosion_OBS.values():
        df = df.copy()

        # Rename the first column (whatever its original name is) to "Subassembly"
        cols = df.columns.tolist()
        if cols:
            cols[0] = "Subassembly"

        # Standardize "Circ Left/Right" naming
        cols = ["Circ_Left_Right" if col == "Circ Left/Right" else col for col in cols]
        df.columns = cols

        # Ensure required columns exist
        for col in required_columns:
            if col not in df.columns:
                df[col] = "" if col in ["Subassembly", "source", "OBS Sheet", "Circ_Left_Right", 
                                        "F/SF", "Int Fam", "Leadset"] else 0
        
        # Reorder DataFrame columns
        df = df[required_columns]
        processed_dfs.append(df)

    # Combine explosion_wire (if not empty) with processed explosion_OBS DataFrames
    if not explosion_wire.empty:
        combined_df = pd.concat([explosion_wire] + processed_dfs, ignore_index=True)
    else:
        combined_df = pd.concat(processed_dfs, ignore_index=True)

    # Filter to keep only rows where "F/SF" equals "F"
    combined_df = combined_df[combined_df["F/SF"] == "F"]

    # Summing relevant columns grouped by 'Circ_Left_Right'
    df_summed = combined_df.groupby('Circ_Left_Right')[['RTP', 'IN RACK', 'PRINTED', 'Gap net', 'Gap inter']].sum().reset_index()

    return combined_df, df_summed
# Templates RTP subassembly creation
def create_template_subassembly(explosion_OBS):
    processed_dfs = []
    # Iterate over the dictionary's values (each should be a DataFrame)
    for key, df in explosion_OBS.items():
        # Ensure the item is a DataFrame (convert if possible, or skip otherwise)
        if isinstance(df, pd.DataFrame):
            df = df.copy()
        else:
            try:
                df = pd.DataFrame(df)
            except Exception as e:
                print(f"Skipping key {key} due to conversion error: {e}")
                continue

        # Rename the first column to "Subassembly"
        cols = df.columns.tolist()
        if cols:
            cols[0] = "Subassembly"
        else:
            continue  # Skip if there are no columns

        # Standardize column names: rename "Circ Left/Right" to "Circ_Left_Right"
        cols = ["Circ_Left_Right" if col == "Circ Left/Right" else col for col in cols]
        df.columns = cols

        # Ensure that the required columns exist; if not, add them with empty strings or zeros
        required_columns = ["Subassembly", "source", "OBS Sheet", "Circ_Left_Right", "F/SF", "Int Fam", "Leadset",
                            "RTP", "IN RACK", "PRINTED", "Gap net", "Gap inter"]

        for col in required_columns:
            if col not in df.columns:
                df[col] = "" if col in ["Subassembly", "source", "OBS Sheet", "Circ_Left_Right", "F/SF", "Int Fam", "Leadset"] else 0

        # Reorder the DataFrame columns to the expected structure
        df = df[required_columns]
        processed_dfs.append(df)

    # If no valid DataFrames were processed, return an empty DataFrame with the expected columns
    if not processed_dfs:
        return pd.DataFrame(columns=required_columns)

    # Combine all processed DataFrames into one DataFrame
    combined_df = pd.concat(processed_dfs, ignore_index=True)

    # Filter: keep only rows where "F/SF" equals "sf"
    combined_df = combined_df[combined_df["F/SF"] != "F"]

    return combined_df
# structure Templates RTP
def create_final_template_df(sub_structured_wire_fini, sub_structured_subassebly, missing_circuits, pending_needed_data_f):
    # Convert missing_circuits to a set (if it's not already)
    missing_circuits = set(missing_circuits)
    # Select required columns
    f_wire = sub_structured_wire_fini[["Int Fam", "Subassembly", "source", "OBS Sheet", "Circ_Left_Right", "F/SF", "Leadset",
                                        "RTP", "IN RACK", "PRINTED", "Gap net", "Gap inter"]]
    
    f_as = sub_structured_subassebly[["Int Fam", "Subassembly", "source", "OBS Sheet", "F/SF", "Leadset",
                                    "RTP", "IN RACK", "PRINTED", "Gap net", "Gap inter"]]
    #print(sub_structured_subassebly)
    # Concatenate both DataFrames
    combined_df = pd.concat([f_wire, f_as], ignore_index=True)
    f_wire_df = combined_df[["Int Fam", "Circ_Left_Right", "source", "OBS Sheet", "F/SF", "Leadset", "Subassembly",
                            "RTP", "IN RACK", "PRINTED", "Gap net", "Gap inter"]]
    f_as_df = combined_df[["Int Fam", "Subassembly", "source", "OBS Sheet", "F/SF", "Leadset",
                            "RTP", "IN RACK", "PRINTED", "Gap net", "Gap inter"]]

    # Rename column in f_wire_df
    f_wire_df = f_wire_df.rename(columns={"Circ_Left_Right": "Circuit"})

    # Filter f_wire_df for "F/SF" values equal to "F"
    f_wire_df = f_wire_df[f_wire_df["F/SF"] == "F"]

    # Replace all "source" values with "Subassembly"
    f_wire_df["source"] = f_wire_df["Subassembly"]
    def decrement_obs(value):
        match = re.match(r"OBS-(\d+)", value)
        if match:
            number = int(match.group(1))  # Extract the numeric part
            return f"OBS-{number - 1}" if number > 1 else "OBS-1"  # Prevent OBS-0
        return value

    # Apply the function to update "OBS Sheet" dynamically
    f_wire_df["OBS Sheet"] = f_wire_df["OBS Sheet"].apply(decrement_obs)
    
    # Replace empty values with None
    f_wire_df["OBS Sheet"] = f_wire_df["OBS Sheet"].replace("", None)

    # Conditionally fill empty "OBS Sheet" only if "source" is in missing_circuits
    f_wire_df.loc[f_wire_df["source"].isin(missing_circuits), "OBS Sheet"] = f_wire_df["OBS Sheet"].fillna("To Rotary")
    # Sort f_wire_df by "source"
    f_as_df = f_as_df.sort_values(by=["F/SF", "source"], ascending=[False, True])

    # Remove duplicate "Subassembly" rows in f_as_df
    f_as_df = f_as_df.drop_duplicates(subset=["Subassembly"])

    # Drop "Subassembly" from f_wire_df
    f_wire_df = f_wire_df.drop(columns=["Subassembly"])
    f_wire_df["PENDING"] = ""
    f_wire_df["Gap Pending"] = ""
    #
    f_as_df["PENDING"] = ""
    f_as_df["Gap Pending"] = ""

    # Sort by "source"
    f_wire_df = f_wire_df.sort_values(by="source", ascending=True)
    f_as_df = f_as_df.sort_values(by="source", ascending=True)

    final_as_cols = ["Subassembly", "Int Fam",
                    "RTP", "IN RACK", "PRINTED", "PENDING", "Gap net", "Gap inter", "Gap Pending"]
    
    final_wi_cols = ["Circuit", "Int Fam","Leadset",
                    "RTP", "IN RACK", "PRINTED", "PENDING", "Gap net", "Gap inter", "Gap Pending"]

    f_as_df = f_as_df[final_as_cols]
    f_as_df = f_as_df.drop_duplicates(subset=['Subassembly'])
    # Ensure both columns are numeric and filled
    f_as_df["Gap inter"] = pd.to_numeric(f_as_df["Gap inter"], errors="coerce").fillna(0)
    f_as_df["IN RACK"]   = pd.to_numeric(f_as_df["IN RACK"],   errors="coerce").fillna(0)
    # Recalculate RTP

    agg_dict = {
        "Int Fam": "first",         # keep the first value
        "RTP": "sum",
        "IN RACK": "sum",
        "PRINTED": "sum",
        "Gap net": "sum",
        "Gap inter": "first",
        "PENDING": "first",         # assuming these are non-numeric and you just want one value per group
        "Gap Pending": "first"
    }

    f_wire_df = f_wire_df.groupby("Circuit", as_index=False).agg(agg_dict)

    final_wi_cols = ["Circuit", "Int Fam", "RTP", "IN RACK", "PRINTED", "PENDING", "Gap net", "Gap inter", "Gap Pending"]
    f_wire_df = f_wire_df[final_wi_cols]  
    #print(f_as_df.columns) 
    #print(f_wire_df.columns)
    #print(pending_needed_data_f.columns)

    # Merge f_as_df and pending_needed_data_f on "Subassembly" == "Circuit"
    f_as_pendind_df = pd.merge(
        f_as_df, 
        pending_needed_data_f, 
        left_on="Subassembly", 
        right_on="Circuit", 
        how="left"
    )
    # Merge f_wire_df and pending_needed_data_f on "Subassembly" == "Circuit"
    f_wire_pendind_df = pd.merge(
        f_wire_df, 
        pending_needed_data_f, 
        left_on="Circuit", 
        right_on="Circuit", 
        how="left"
    )
    #L.R & L.P addition
    for df in (f_as_pendind_df, f_wire_pendind_df):
        # Ensure numeric
        df["Pu"] = pd.to_numeric(df["Pu"], errors="coerce").fillna(0)  
        df["IN RACK"] = pd.to_numeric(df["IN RACK"], errors="coerce").fillna(0)
        df["PRINTED"] = pd.to_numeric(df["PRINTED"], errors="coerce").fillna(0)

        # Compute L.RACK and L.PRINTED safely
        df["L.RACK"] = np.where(df["Pu"] == 0, 0, df["IN RACK"] / df["Pu"])  # Avoid division by zero
        df["L.PRINTED"] = np.where(df["Pu"] == 0, 0, df["PRINTED"] / df["Pu"])  # Avoid d

    
    for df in (f_as_pendind_df, f_wire_pendind_df):
        # 1. Ensure all relevant columns are numeric
        cols_to_numeric = [
            "Pu", "Max lbl", "RTP", "IN RACK", "PRINTED",
            "Gap net", "L.RACK", "L.PRINTED"
        ]
        df[cols_to_numeric] = (
            df[cols_to_numeric]
            .apply(pd.to_numeric, errors="coerce")
            .fillna(0)
        )

        # 2. Recompute Gap net as RTP – (IN RACK + PRINTED)
        df["Gap net"] = df["RTP"] - (df["IN RACK"] + df["PRINTED"])

        # 3. Compute PENDING
        df["PENDING"] = np.where(
            df["Max lbl"] > (df["L.PRINTED"] + df["L.RACK"]),
            (df["Max lbl"].astype(int) - (df["L.PRINTED"] + df["L.RACK"])) * df["Pu"],
            0
        )

        # 4. Compute Gap Pending
        df["Gap Pending"] = df["Gap net"] - df["PENDING"]

    # Drop "Circuit" only if it exists in the DataFrame
    if "Circuit" in f_as_pendind_df.columns:
        f_as_pendind_df = f_as_pendind_df.drop(columns="Circuit")      
    
    return f_as_pendind_df, f_wire_pendind_df
################################################################################
#----------------------
def create_final_v2_template_df(f_as_t, f_wire_t, structured_subassebly, structured_wire_fini):
    f_as_t = f_as_t[["Subassembly", "RTP", "IN RACK", "PRINTED", "PENDING", "Gap net", "Gap inter", "Gap Pending", "Pu", "Max lbl", "L.RACK", "L.PRINTED"]]
    

    structured_subassebly = structured_subassebly[["Subassembly", "Direction", "Int Fam", "source", "OBS Sheet"]]
    f_wire_t = f_wire_t[["Circuit", "RTP", "IN RACK", "PRINTED", "PENDING", "Gap net", "Gap inter", "Gap Pending", "Pu", "Max lbl", "L.RACK", "L.PRINTED"]]
    structured_wire_fini = structured_wire_fini[["Circuit", "Direction", "Int Fam", "source", "OBS Sheet"]]
    # megre
    full_template_as_df = pd.merge(
        structured_subassebly, 
        f_as_t, 
        left_on="Subassembly", 
        right_on="Subassembly", 
        how="left"
    )
    full_template_wire_df = pd.merge(
        structured_wire_fini, 
        f_wire_t, 
        left_on="Circuit", 
        right_on="Circuit", 
        how="left"
    )
    full_template_as_df = full_template_as_df.drop_duplicates(subset=['Subassembly', 'source'])

    return full_template_as_df, full_template_wire_df
#final_v2_template_df wire dynamic
def dynamic_wire_template(full_template_wire_df):
    finale_re_df= ["Circuit", "Direction", "Int Fam", "source", "OBS Sheet", "RTP","IN RACK", "PRINTED", "PENDING", "Gap net", "Gap Pending", "Pu", "Max lbl", "L.RACK", "L.PRINTED"]
    df_summed = full_template_wire_df[finale_re_df]
    # data frame 
    df_summed = df_summed.drop_duplicates(subset=['Circuit','source'])
    # Summing relevant columns grouped by 'Circ_Left_Right'
    #------- Fill Decision ------
    df_summed["Decision"] = np.where(df_summed["Gap net"] <= 0, "Block", "")
    df_summed["Decision"] = np.where(
        (df_summed["Gap net"] > 0) & ((df_summed["PENDING"] - df_summed["Gap net"]) > 0),
        "Change",
        df_summed["Decision"]
    )
    df_summed["Decision"] = np.where(
        (df_summed["Gap net"] > 0) & ((df_summed["PENDING"] - df_summed["Gap net"]) < 0),
        "Good",
        df_summed["Decision"]
    )
    # order the data
    df_last = df_summed[["Circuit", "Direction", "Int Fam", "source", "OBS Sheet", "RTP","IN RACK", "PRINTED", "PENDING", "Gap net", "Gap Pending", "Pu", "Max lbl", "L.RACK", "L.PRINTED", "Decision"]]
    return df_last
#final_v2_template_df subassembly dynamic
def dynamic_subass_template(full_template_as_df, list_grouped_df, machine_df, engeneering_df):
    required_colums = ["Subassembly","RTP", "IN RACK", "PRINTED", "PENDING", "Gap net", "Gap Pending", "Pu", "Max lbl", "L.RACK", "L.PRINTED"]
    finale_re_df= ["Subassembly" ,"Direction", "Int Fam", "source", "OBS Sheet"]
    # data frame 
    finale_df = full_template_as_df[finale_re_df]
    subassembly_df = full_template_as_df[required_colums]
    subassembly_df = subassembly_df.drop_duplicates(subset=['Subassembly'])
    #print(subassembly_df)

    # Ensure numeric conversions
    for col in ["IN RACK", "PRINTED", "RTP", "Gap net", "PENDING"]:
        subassembly_df[col] = pd.to_numeric(subassembly_df[col], errors="coerce").fillna(0)
    #------- Fill Decision ------
    # block pending
    subassembly_df["Decision"] = np.where(subassembly_df["Gap net"] <= 0, "Block", "")
    # change pending
    subassembly_df["Decision"] = np.where(
        (subassembly_df["Gap net"] > 0) & ((subassembly_df["PENDING"] - subassembly_df["Gap net"]) > 0),
        "Change",
        subassembly_df["Decision"]
    )
    # good pending
    subassembly_df["Decision"] = np.where(
        (subassembly_df["Gap net"] > 0) & ((subassembly_df["PENDING"] - subassembly_df["Gap net"]) < 0),
        "Good",
        subassembly_df["Decision"]
    )
    df_last = pd.merge(
        finale_df,
        subassembly_df,
        on="Subassembly",
        how="left"
    )
    # order the data
    # rename the OBS-len(list_grouped_df) ToRotary and decrease the OBS-(number-1)
    obs_sheet_column = ["Subassembly", "source", "OBS Sheet"]
    rest_columns = ["Subassembly", "Direction", "Int Fam", "source", "RTP","IN RACK", "PRINTED", "PENDING", "Gap net", "Gap Pending", "Pu", "Max lbl", "L.RACK", "L.PRINTED", "Decision"]
    rest_df = df_last[rest_columns]
    obs_df = df_last[obs_sheet_column].copy()
    obs_max_num = len(list_grouped_df)

    # Rename the row where OBS Sheet is "OBS-{obs_max_num}" and source is empty
    obs_df.loc[
        (obs_df["OBS Sheet"] == f"OBS-{obs_max_num}") & ((obs_df["source"].isnull()) | (obs_df["source"] == "")), 
        "OBS Sheet"
    ] = "To Rotary"

    # Decrease the number in other OBS Sheet values that are in the format "OBS-{n}"
    def decrement_obs(value):
        match = re.match(r"OBS-(\d+)", value)
        if match:
            number = int(match.group(1))  # Extract the numeric part
            return f"OBS-{number - 1}" if number > 1 else "OBS-1"  # Prevent OBS-0
        return value

    obs_df["OBS Sheet"] = obs_df["OBS Sheet"].apply(decrement_obs)
    #merge all
    df_result = pd.merge(
        rest_df,
        obs_df,
        on = ["Subassembly", "source"],
        how = "left"
    )
    #print(df_result.columns)
    df_result["Subassembly"] = df_result["Subassembly"].str.strip()
    df_result["Int Fam"] = df_result["Int Fam"].str.strip()
    df_result["Leadset"] =  df_result["Int Fam"] + df_result["Subassembly"]
    
    #print(df_result.columns)
    df_result_last = pd.merge(
        df_result,
        machine_df,
        left_on="Leadset",
        right_on="Leadsetm",
        how= "left"
    )
    # Strip whitespace from 'Subassembly' column in df_result_last
    df_result_last["Subassembly"] = df_result_last["Subassembly"].astype(str).str.strip()

    # return only row that exist in engeneering_df
    for en_data in engeneering_df:
        engeneering_df[en_data] =  engeneering_df[en_data].str.strip()
    filtered_df = df_result_last[df_result_last["Subassembly"].isin(engeneering_df["Subassemblies"])]

    # now structure the output
    filtered_df = filtered_df[["Subassembly", "Cut.Mch", "Direction", "Int Fam", "source", "OBS Sheet", "RTP","IN RACK", "PRINTED", "PENDING", "Gap net", "Gap Pending", "Pu", "Max lbl", "L.RACK", "L.PRINTED", "Decision"]]
    return filtered_df
# wire template last 
def create_final_wire_template_with_deriv_cu(CU_deriv_src,logistic_df,engeneering_df,
    clean_stock_pivot_df,
    full_template_wire_df,
    subass_dy_temp):
    # identify wire that exist in subassembly with their rtp identification
    #identify subs
    wire_in_sub_needed_cols = ["Subassembly", "RTP", "IN RACK"]
    wire_in_sub = (
        subass_dy_temp[wire_in_sub_needed_cols]
        .drop_duplicates(subset=["Subassembly"])
        .copy()
    )

    # 1) Clip RTP at 0, 2) subtract 'IN RACK', 3) drop unneeded cols
    wire_in_sub["RTP"] = (
        wire_in_sub["RTP"].clip(lower=0)
        - wire_in_sub["IN RACK"]
    )

    wire_in_sub = wire_in_sub.drop(columns=["IN RACK"])
    #print(wire_in_sub.columns)
    # clean full_template_wire_df of any parts
    #print(CU_deriv_src.columns)
    # Clean and deduplicate INT_FAMILY data by Circuit Number
    intfam_circuit = (
        CU_deriv_src[["Circuit Number", "INT_FAMILY"]]
        .copy()
    )

    # Strip spaces from both columns
    intfam_circuit["Circuit Number"] = intfam_circuit["Circuit Number"].astype(str).str.strip()
    intfam_circuit["INT_FAMILY"] = intfam_circuit["INT_FAMILY"].astype(str).str.strip()

    # Define your list and dedupe
    cutting_parts = [
        "EPN(Wire/Tube/Splice)",
        "Terminal",
        "Terminal.1",
        "Seal",
        "Seal.1"
    ]
    cutting_parts = list(dict.fromkeys(cutting_parts))

    # Extract only those columns and make a copy
    cutting_parts_df = CU_deriv_src[cutting_parts].copy()

    # Strip whitespace in place for each column
    for part in cutting_parts:
        cutting_parts_df[part] = (
            cutting_parts_df[part]
            .astype(str)                   # guard against non-strings
            .str.strip()                   # remove leading/trailing spaces
        )

    # Build a set of all unique, non-empty values
    part_set = set()
    for part in cutting_parts:
        part_set.update(
            cutting_parts_df[part]
            .dropna()
            .loc[lambda s: s != ""]
            .unique()
        )
    # remove parts set
    # Create a mask to flag rows for removal
    mask = full_template_wire_df["Circuit"].apply(
        lambda cell: any(part in str(cell) for part in part_set)
    )
    # Remove flagged rows
    full_template_wire_df = full_template_wire_df[~mask]
    new_template_wire_cols = ["Circuit", "Direction", "Int Fam", "source", "OBS Sheet"]
    new_full_template_wire_df = full_template_wire_df[new_template_wire_cols]
    # merge wire with sub to get rtp of the semi-fini wire
    wire_semi_fini_df =  pd.merge(
        new_full_template_wire_df,
        wire_in_sub,
        left_on = "source",
        right_on = "Subassembly",
        how="left"
    ).drop(columns=["Subassembly"])
    #print(wire_semi_fini_df)
    structure_sf_cols = ["Circuit", "Direction", "Int Fam", "source", "OBS Sheet", "RTP"]
    wire_semi_fini_df = wire_semi_fini_df[structure_sf_cols]
    # ----------------
    # 1) Which subassemblies does engineering actually need?
    data_eng_needed = set(
        engeneering_df["Subassemblies"]
            .astype(str)
            .str.strip()
    )

    # 2) Copy & limit to just the derivative columns
    clean_derivative_cols = [
        "Deriv/Subassy",
        "INT_FAMILY",
        "Circuit Number",
        "Cutting Machine",
        "Qty per bundle",
        "Max Nbr of labels",
    ]
    clean_derivative_df = CU_deriv_src.copy()[clean_derivative_cols]

    # 3) Filter out rows where 
    df_filtered = clean_derivative_df.copy()

    # 4) Create & front-load the 'leadset' column
    df_filtered["leadset"] = (
        df_filtered["INT_FAMILY"].astype(str)
        + df_filtered["Circuit Number"].astype(str)
    )
    cols = ["leadset"] + [c for c in df_filtered.columns if c != "leadset"]
    df_filtered = df_filtered[cols]

    # 5) Strip whitespace from the join keys
    df_filtered["Deriv/Subassy"] = (
        df_filtered["Deriv/Subassy"]
            .astype(str)
            .str.strip()
    )
    logistic_df["EPN"] = (
        logistic_df["EPN"]
            .astype(str)
            .str.strip()
    )

    # 6) Merge in QTY (rename to Plan), then drop the helper EPN column
    df_filter_plan = df_filtered.merge(
        logistic_df[["EPN", "QTY"]],
        left_on="Deriv/Subassy",
        right_on="EPN",
        how="left"
    )
    df_filter_plan.rename(columns={"QTY": "Plan"}, inplace=True)
    df_filter_plan.drop(columns=["EPN"], inplace=True)

    # 7) Fill missing Plan with 0 and convert to integer
    df_filter_plan["Plan"] = pd.to_numeric(
        df_filter_plan["Plan"],
        errors="coerce"
    ).fillna(0).astype(int)

    # 8) Aggregate Plan by Circuit Number (only these two columns)
    pivot_input = df_filter_plan[["Circuit Number", "Plan"]]
    clean_derivative_pivot_df = (
        pivot_input
          .groupby("Circuit Number", as_index=False)["Plan"]
          .sum()
          .rename(columns={"Circuit Number": "Circuit"})
    )

    # 9) Keep only circuits engineering needs
    clean_derivative_pivot_df = clean_derivative_pivot_df[
        clean_derivative_pivot_df["Circuit"]
            .astype(str)
            .str.strip()
            .isin(data_eng_needed)
    ]

    #  Merge the summed Plan back onto the full wire template
    final_wire_df = clean_derivative_df.merge(
        clean_derivative_pivot_df[["Circuit", "Plan"]],
        left_on="Circuit Number",
        right_on="Circuit",
        how="right"
    )
    final_wire_df["Plan"] = final_wire_df["Plan"].fillna(0).astype(int)
    final_wire_df = final_wire_df.drop(
      columns=["Deriv/Subassy"],
      errors="ignore"
    )
    # stock added here
    clean_stock_pivot_df = clean_stock_pivot_df.drop(
      columns=["Total"],
      errors="ignore"
    )
    #
    final_wire_df_V2 = final_wire_df.merge(
        clean_stock_pivot_df,
        left_on="Circuit",
        right_on="Circuit",
        how="left"
    ).rename(columns={"Plan": "RTP"}).drop(
      columns=["Circuit Number"],
      errors="ignore"
    )
    final_wire_df_V2 = final_wire_df_V2.drop_duplicates(subset=["INT_FAMILY","Circuit"])

    final_wire_df_V2_cols = ["INT_FAMILY", "Circuit", "Cutting Machine", "Qty per bundle",	"Max Nbr of labels", "RTP",	"IN RACK", "PRINTED"]

    final_wire_df_V2 = final_wire_df_V2[final_wire_df_V2_cols]

    # Rename final_wire_df_V2’s INT_FAMILY → Int Fam to line up with wire_semi_fini_df
    final_wire_df_V2 = final_wire_df_V2.rename(columns={'INT_FAMILY': 'Int Fam'})
    intfam_circuit = intfam_circuit.rename(columns={
        'Circuit Number': 'Circuit',
        'INT_FAMILY': 'Int Fam'
    })

    # 2. Clean whitespace in 'Circuit' and 'Int Fam' columns for both DataFrames
    for df in (final_wire_df_V2, intfam_circuit):
        for col in ['Circuit', 'Int Fam']:
            df[col] = df[col].astype(str).str.strip()

    # 3. Build lookup Series from intfam_circuit
    intfam_lookup = (
        intfam_circuit
        .drop_duplicates(subset='Circuit')
        .set_index('Circuit')['Int Fam']
    )

    # 4. Apply lookup with np.where
    mask_if = final_wire_df_V2['Circuit'].isin(intfam_lookup.index)
    final_wire_df_V2['Int Fam'] = np.where(
        mask_if,
        final_wire_df_V2['Circuit'].map(intfam_lookup),
        final_wire_df_V2['Int Fam']
    )

    # Merge in RTP, Direction, source, OBS Sheet from wire_semi_fini_df
    merged = final_wire_df_V2.merge(
        wire_semi_fini_df[
            ['Circuit', 'Direction', 'source', 'OBS Sheet', 'RTP']
        ],
        on='Circuit',
        how='left',
        suffixes=('', '_from_wire')
    )
    #print(f"finalev2:\n{final_wire_df_V2}")
    #print(f"merged:\n{merged}")
    # Overwrite RTP where the merge found a new value
    merged['RTP'] = np.where(
        merged['RTP_from_wire'].notna(),
        merged['RTP_from_wire'],
        merged['RTP']
    )
    merged['RTP'] = merged['RTP'].clip(lower=0)
    # Drop helper column, remove duplicates on (Circuit, source), reset index
    final_wire_df_V2 = (
        merged
        .drop(columns=['RTP_from_wire'])
        .drop_duplicates(subset=['Circuit', 'source'])
        .reset_index(drop=True)
    )
    n_wire_cols = [ "Circuit", "Cutting Machine", "Direction", "Int Fam", "source", "OBS Sheet",
                    "RTP", "IN RACK", "PRINTED", "Qty per bundle", "Max Nbr of labels"]
    
    final_wire_df_V2 = final_wire_df_V2[n_wire_cols]
    final_wire_df_V3 = final_wire_df_V2.rename(columns={'Max Nbr of labels': 'Max lbl',
                                                        "Qty per bundle" : "Pu",
                                                        "Cutting Machine": "Cut.Mch"
                                                        })


    # Take 'Circuit' and 'RTP' into a new DataFrame and sum RTP by Circuit
    circuit_rtp_summary = final_wire_df_V3[['Circuit', 'RTP']].copy()
    circuit_rtp_summary['RTP'] = pd.to_numeric(circuit_rtp_summary['RTP'], errors='coerce')
    rtp_sum_by_circuit = circuit_rtp_summary.groupby('Circuit', as_index=False).sum()
    rtp_lookup = rtp_sum_by_circuit.set_index('Circuit')['RTP'].to_dict()
    final_wire_df_V3['RTP'] = final_wire_df_V3['Circuit'].map(rtp_lookup)

    # Initialize columns
    final_wire_df_V3["PENDING"] = 0
    final_wire_df_V3["Gap net"] = 0
    final_wire_df_V3["Gap Pending"] = 0

    # 3. Ensure numeric types
    cols_to_numeric = ["Pu", "IN RACK", "PRINTED", "Max lbl", "RTP"]
    final_wire_df_V3[cols_to_numeric] = final_wire_df_V3[cols_to_numeric].apply(pd.to_numeric, errors="coerce").fillna(0)

    # 4. Compute Gap net
    final_wire_df_V3["Gap net"] = final_wire_df_V3["RTP"] - (final_wire_df_V3["IN RACK"] + final_wire_df_V3["PRINTED"])

    # 5. Compute L.RACK and L.PRINTED
    final_wire_df_V3["L.RACK"] = np.where(final_wire_df_V3["Pu"] == 0, 0, final_wire_df_V3["IN RACK"] / final_wire_df_V3["Pu"])
    final_wire_df_V3["L.PRINTED"] = np.where(final_wire_df_V3["Pu"] == 0, 0, final_wire_df_V3["PRINTED"] / final_wire_df_V3["Pu"])

    # 6. Ensure all fields used in PENDING/GAP PENDING are numeric
    final_wire_df_V3[["Gap net", "L.RACK", "L.PRINTED"]] = final_wire_df_V3[["Gap net", "L.RACK", "L.PRINTED"]].apply(pd.to_numeric, errors="coerce").fillna(0)

    # 7. Compute PENDING
    final_wire_df_V3["PENDING"] = np.where(
        final_wire_df_V3["Max lbl"] > (final_wire_df_V3["L.PRINTED"] + final_wire_df_V3["L.RACK"]),
        (final_wire_df_V3["Max lbl"] - (final_wire_df_V3["L.PRINTED"] + final_wire_df_V3["L.RACK"])) * final_wire_df_V3["Pu"],
        0
    )

    # 8. Compute Gap Pending
    final_wire_df_V3["Gap Pending"] = final_wire_df_V3["Gap net"] - final_wire_df_V3["PENDING"]

    # 9. Decision Logic
    final_wire_df_V3["Decision"] = np.where(final_wire_df_V3["Gap net"] <= 0, "Block", "")
    final_wire_df_V3["Decision"] = np.where(
        (final_wire_df_V3["Gap net"] > 0) & (final_wire_df_V3["PENDING"] - final_wire_df_V3["Gap net"] > 0),
        "Change",
        final_wire_df_V3["Decision"]
    )
    final_wire_df_V3["Decision"] = np.where(
        (final_wire_df_V3["Gap net"] > 0) & (final_wire_df_V3["PENDING"] - final_wire_df_V3["Gap net"] < 0),
        "Good",
        final_wire_df_V3["Decision"]
    )
    final_wire_df_V3 = final_wire_df_V3[["Circuit", "Cut.Mch", "Direction", "Int Fam", "source", "OBS Sheet", "RTP","IN RACK", "PRINTED", "PENDING", "Gap net", "Gap Pending", "Pu", "Max lbl", "L.RACK", "L.PRINTED", "Decision"]]
    return final_wire_df_V3, merged

# turn to csv ready
def turn_to_csv_ready(filepath_output, subass_template, wire_tp_last):
    # Build output file paths
    filepath1 = filepath_output.replace(".xlsx", "_sub_good_block.csv")
    filepath2 = filepath_output.replace(".xlsx", "_sub_change.csv")
    filepath3 = filepath_output.replace(".xlsx", "_wire_good_block.csv")
    filepath4 = filepath_output.replace(".xlsx", "_wire_change.csv")

    # ----- SUBASSEMBLY PROCESSING -----
    # Split into Good/Block vs Change
    good_block_p = subass_template[
        subass_template["Decision"].isin(["Good", "Block"])
    ]
    change_p = subass_template[
        subass_template["Decision"] == "Change"
    ]

    # Good/Block CSV
    good_block_p_df = good_block_p[[
        "Int Fam", "Subassembly", "Cut.Mch", "Decision"
    ]].copy()
    # Any Block rows get machine code "700"
    good_block_p_df.loc[
        good_block_p_df["Decision"] == "Block", "Cut.Mch"
    ] = "700"
    good_block_p_df = (
        good_block_p_df
        .drop(columns=["Decision"])
        .rename(columns={"Subassembly": "Circuit"})
    )

    if not good_block_p_df.empty:
        good_block_p_df.to_csv(filepath1, index=False, sep=";")

    # Change CSV
    change_p_df = change_p[[
        "Int Fam", "Subassembly", "Cut.Mch", "RTP", "Pu"
    ]].copy()
    change_p_df = change_p_df.rename(columns={"Subassembly": "Circuit"})
    # Compute new max labels
    change_p_df["New Max lbl"] = (
        change_p_df["RTP"].astype(int) /
        change_p_df["Pu"].astype(int)
    )
    # Apply custom rounding: >= 0.60 → 1, < 0.60 → 0
    change_p_df["New Max lbl"] = np.where(
        change_p_df["New Max lbl"] % 1 >= 0.60,
        np.floor(change_p_df["New Max lbl"]) + 1,
        np.floor(change_p_df["New Max lbl"])
    ).astype(int)
    # format data
    change_p_df = change_p_df.drop(columns=["RTP", "Pu"])
    change_p_df["C"] = ""
    change_p_df["E"] = ""
    change_p_df["F"] = ""
    change_p_df["H"] = ""
    change_p_df["I"] = ""
    change_p_df["J"] = ""
    change_p_df["K"] = ""

    change_p_df = change_p_df[[
        "Int Fam", "Circuit", "C", "Cut.Mch", "E", "F", "New Max lbl", "H", "I", "J", "K", "New Max lbl"]]

    if not change_p_df.empty:
        change_p_df.to_csv(filepath2, index=False, sep=";")

    # ----- WIRING PROCESSING -----
    # Split into Good/Block vs Change
    good_block_w = wire_tp_last[
        wire_tp_last["Decision"].isin(["Good", "Block"])
    ]
    change_w = wire_tp_last[
        wire_tp_last["Decision"] == "Change"
    ]

    # Wiring Good/Block CSV
    good_block_w_df = good_block_w[[
        "Int Fam", "Circuit", "Cut.Mch", "Decision"
    ]].copy()
    good_block_w_df.loc[
        good_block_w_df["Decision"] == "Block", "Cut.Mch"
    ] = "700"
    good_block_w_df = good_block_w_df.drop(columns=["Decision"])

    if not good_block_w_df.empty:
        good_block_w_df.to_csv(filepath3, index=False, sep=";")

    # Wiring Change CSV
    change_w_df = change_w[[
        "Int Fam", "Circuit", "Cut.Mch", "RTP", "Pu"
    ]].copy()
    change_w_df["New Max lbl"] = (
        change_w_df["RTP"].astype(int) /
        change_w_df["Pu"].astype(int)
    )
    # Apply custom rounding: >= 0.60 → 1, < 0.60 → 0
    change_w_df["New Max lbl"] = np.where(
        change_w_df["New Max lbl"] % 1 >= 0.60,
        np.floor(change_w_df["New Max lbl"]) + 1,
        np.floor(change_w_df["New Max lbl"])
    ).astype(int)

    change_w_df = change_w_df.drop(columns=["RTP", "Pu"])
    # format data
    change_w_df["C"] = ""
    change_w_df["E"] = ""
    change_w_df["F"] = ""
    change_w_df["H"] = ""
    change_w_df["I"] = ""
    change_w_df["J"] = ""
    change_w_df["K"] = ""
    change_w_df = change_w_df[[
        "Int Fam", "Circuit", "C", "Cut.Mch", "E", "F", "New Max lbl", "H", "I", "J", "K", "New Max lbl"
    ]]

    if not change_w_df.empty:
        change_w_df.to_csv(filepath4, index=False, sep=";")
#################################################################################
# write to excel the needed data 
def export_results(writer, data_f, logistic_df, engeneering_df,
                clean_derivative_df, clean_derivative_pivot_df, 
                clean_stock_df, clean_stock_pivot_df, 
                circuit_filtered, brut_data_to_excel, df_result, df_missing, 
                structured_df, list_grouped_df, affected_df, 
                structured_wire_fini, structured_subassebly,
                f_as_t, f_wire_t, full_template_as_df, full_template_wire_df, wire_dy_temp, subass_dy_temp, wire_tp_last, merged_test, explosion_OBS, template_subassebly):   
    # process time
    global stop_processing            
    if not df_result.empty:
    #    explosion_wire.to_excel(writer, sheet_name=f"test RTP Wire only", index=False)
    #    template_wire_Fini.to_excel(writer, sheet_name=f"test RTP Wire Template", index=False)
    #    Wire_summed_df.to_excel(writer, sheet_name=f"test RTP Dynamic Wire Template", index=False)
    #    template_subassebly.to_excel(writer, sheet_name=f"test RTP Subassebly Template", index=False)
    #    f_as_t.to_excel(writer, sheet_name=f"RTP Subassebly Template", index=False) #dynamic
    #    f_wire_t.to_excel(writer, sheet_name=f"RTP Wire Template", index=False) #dynamic
    #    structured_subassebly.to_excel(writer, sheet_name=f"struct Subassebly", index=False)
    #    full_template_as_df.to_excel(writer, sheet_name=f"Subassebly Template1", index=False)
        subass_dy_temp.to_excel(writer, sheet_name=f"Subassebly Template", index=False) #DYNAMIC
    #    merged_test.to_excel(writer, sheet_name=f"merge test", index=False)
    #    full_template_wire_df.to_excel(writer, sheet_name=f"Wire Template0", index=False)
    #    wire_dy_temp.to_excel(writer, sheet_name=f"Wire Template", index=False) #DYNAMIC
        wire_tp_last.to_excel(writer, sheet_name=f"Wire Template", index=False)
    # Write initial data
    
    #data_f.to_excel(writer, sheet_name="Initial Data", index=False)
    
    # Write the filtered circuit data
    circuit_filtered.to_excel(writer, sheet_name="Circuit", index=False)
    affected_df.to_excel(writer, sheet_name="Affected data", index=False)
    
    # Write logistic and engineering data
    logistic_df.to_excel(writer, sheet_name="Logistic Data", index=False)
    engeneering_df = engeneering_df.rename(columns={"Subassemblies":"Circuit"}) 
    engeneering_df.to_excel(writer, sheet_name="Engeneering Data", index=False)
    
    # Write derivative data and its pivot table
    clean_derivative_df.to_excel(writer, sheet_name="Derivative Data", index=False)
    clean_derivative_pivot_df.to_excel(writer, sheet_name="Derivative Dynamic", index=False)
    
    # Write stock data and its pivot table
    clean_stock_df.to_excel(writer, sheet_name="Stock Data", index=False)
    clean_stock_pivot_df.to_excel(writer, sheet_name="Stock Dynamic", index=False)
    
    # Write explosion brut (raw data for circuit)
    brut_data_to_excel.to_excel(writer, sheet_name="Explosion Brut", index=False)
    
    # Write result data
    df_result.to_excel(writer, sheet_name="Sous Fils", index=False)
    structured_df.to_excel(writer, sheet_name="Sous Fils and Circuit", index=False)

    if not df_result.empty:
        # Write missing data
        df_missing.to_excel(writer, sheet_name="To Rotary", index=False)
    # OBS DATA (NO RTP)
    for key, df in list_grouped_df.items():
    # Convert key to lowercase: OBS1 becomes obs1, OBS2 becomes obs2, etc.
        sheet_name = key.upper()
        df.to_excel(writer, sheet_name=sheet_name, index=False)
    # Template without RTP
    ################################################################################################
    #if not df_result.empty:
    #    structured_subassebly.to_excel(writer, sheet_name="te Subassebly Template", index=False)
    #    structured_wire_fini.to_excel(writer, sheet_name="te Wire Template", index=False)
    # OBS Traited DATA (RTP)

    #for key, df in explosion_OBS.items():
    #    sheet_name = key.upper()
    #    df.to_excel(writer, sheet_name=f"Explosion-{sheet_name}", index=False)

    ### Template with RTP
    
    print("\nAll data exported successfully with iterative results!")
    stop_processing = True
# process time
def print_processing():
    global stop_processing
    while not stop_processing:
        print("Processing....")
        time.sleep(1)
    print("Processing thread terminated.")
#################################################################################
# -------------------------- main process function ------------------------------
# call main process function in here
def run_main_process(df, filename, filepath):
    global stop_processing
    if df is None:
        print("No data provided from the interface. Cannot proceed.")
        return

    # Ensure filename has correct extension
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    # Create full output path
    filepath_output = os.path.join(filepath, filename) if filepath else filename

    if is_file_closed(filepath_output):
        print(f"\n\t\tFile '{filepath_output}' is closed. Proceeding with writing.")

        # Main process execution
        if __name__ == "__main__":
            filepath_input = "multi_level_interfac.xlsm"
            print(f"\nImporting your Data from {filepath_input}, please wait!!!")

            processing_thread = threading.Thread(target=print_processing)
            processing_thread.start()

            try:
                # Read data
                data_f, logistic_df, CU_deriv_src, clean_derivative_df, clean_derivative_pivot_df, clean_stock_df, clean_stock_pivot_df, engeneering_df  = read_sheets(df)
                print(f"\n{len(data_f)} Gamme rows imported successfully!")
                print(f"\n{len(logistic_df)} Logistic rows imported successfully!")
                print(f"\n{len(clean_derivative_df)} Derivative rows imported successfully!")
                print(f"\n{len(clean_stock_df)} Stock rows imported successfully!")
                print(f"\n{len(engeneering_df)} Engineering rows imported successfully!")

            except FileNotFoundError:
                print(f"Error: Input file '{filepath_input}' not found!")
                stop_processing = True
                processing_thread.join()
                exit(1)

            # Process Data
            machine_df = machine_data(data_f)
            brut_data, circuit_filtered, brut_data_to_excel, affected_df, pending_needed_data_f = process_data(data_f, engeneering_df)
            df_result, missing_circuits, structured_df = classify_data(brut_data, circuit_filtered, target_parent=None)

            # Structure data
            df_missing = build_missing_circuits_df(brut_data, missing_circuits, circuit_filtered)
            list_grouped_df = create_grouped_dataframes(df_result, circuit_filtered, brut_data_to_excel)
            sub_structured_wire_fini = create_structured_wire_fini(df_missing, list_grouped_df)
            sub_structured_subassebly = create_structured_subassebly(list_grouped_df)
            structured_subassebly, structured_wire_fini = create_f_structured_df(sub_structured_wire_fini, sub_structured_subassebly, missing_circuits, list_grouped_df)

            # RTP calculation
            explosion_OBS = create_explosion_OBS(list_grouped_df, clean_derivative_pivot_df, clean_stock_pivot_df)
            explosion_wire = create_explosion_wire(explosion_OBS, df_missing, clean_derivative_pivot_df, clean_stock_pivot_df)
            template_wire_Fini, Wire_summed_df = create_template_wire_Fini(explosion_OBS, explosion_wire)
            template_subassebly = create_template_subassembly(explosion_OBS)

            f_as_t, f_wire_t = create_final_template_df(template_wire_Fini, template_subassebly, missing_circuits, pending_needed_data_f)
            full_template_as_df, full_template_wire_df = create_final_v2_template_df(f_as_t, f_wire_t, structured_subassebly, structured_wire_fini)
            wire_dy_temp = dynamic_wire_template(full_template_wire_df)
            subass_dy_temp = dynamic_subass_template(full_template_as_df, list_grouped_df, machine_df, engeneering_df)
            wire_tp_last, merged_test = create_final_wire_template_with_deriv_cu(CU_deriv_src, logistic_df, engeneering_df, clean_stock_pivot_df, full_template_wire_df, subass_dy_temp)
            # to csv
            turn_to_csv_ready(filepath_output, subass_dy_temp, wire_tp_last)
            # Write all results to user-specified file path
            clear_excel(filepath_output)
            create_sheet(filepath_output, list_grouped_df)
            print(f"\nExporting your Data to {filepath_output}, please wait!!!!")
            # excel writer
            with pd.ExcelWriter(filepath_output, engine="openpyxl", mode="w") as writer:
                export_results(writer, data_f, logistic_df, engeneering_df,
                               clean_derivative_df, clean_derivative_pivot_df, 
                               clean_stock_df, clean_stock_pivot_df, 
                               circuit_filtered, brut_data_to_excel, df_result, df_missing, 
                               structured_df, list_grouped_df, affected_df, 
                               structured_wire_fini, structured_subassebly,
                               f_as_t, f_wire_t, full_template_as_df, full_template_wire_df, wire_dy_temp, subass_dy_temp, wire_tp_last, merged_test, explosion_OBS, template_subassebly
                            )
    else:
        print("\nWARNING !!!!!!!!")
        print(f"\tFile '{filepath_output}' is currently open.\n\t\tPlease close it to continue this process.")
        stop_processing = True
#-------------------------------------------------------------------------------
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
# This function is called when the user clicks the "Generate Similarities" button.
def generate_similarities():
    # Fix typo: split "Père et Fils data" and "Logistic data" into two entries
    required_keys = {
        "Gamme data",
        "Logistic data",
        "CU Derivative data",
        "LP Derivative data",
        "CU Stock data",
        "LP Stock data",
        "Engeneering data"
    }
    # Pull filename & filepath from your Home: Menu page.
    #    Assumes the Home page is pages[0] and defines .filename_entry / .filepath_entry
    home_page = pages[0]
    filename = home_page.filename_entry.get().strip()
    filepath = home_page.filepath_entry.get().strip()
    #print(filename)
    #print(filepath)
    # Start your worker thread, passing (df_dict, filename, filepath)
    print(required_keys)
    print(df_holder.keys())
    # Check for missing sheets
    missing_keys = required_keys - df_holder.keys()
    if missing_keys:
        messagebox.showwarning(
            "Warning",
            f"Missing data: {', '.join(missing_keys)}.\n"
            "Please insert all required datasets before proceeding."
        )
        return
    if filename== "" or filepath == "":
        messagebox.showwarning(
            "Warning",
            f"No path selected for the output data.\n"
            "Please insert the filename and filepath before proceeding."
        )
        return

    print("All required datasets inserted. Proceeding with similarity generation.")

    # Grab user inputs
    home = pages[0]
    filename = home.filename_entry.get().strip()
    filepath = home.filepath_entry.get().strip()

    # Build df_dict and launch worker thread
    df_dict = {k: df for k, df in df_holder.items() if k in required_keys}
    worker = threading.Thread(
        target=run_main_process,
        args=(df_dict, filename, filepath),
        daemon=True
    )
    
    # Show loading modal, start worker, and monitor
    root = home.master  # or whatever your root Tk instance is
    loading = create_loading_modal(root)
    worker.start()
    loading.after(100, monitor_thread, worker, loading)

    # Once monitor_thread destroys the modal, control returns to user
# This function structures the PRN data by filtering and cleaning it.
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
# uniq prn columns
def make_unique(columns):
    seen = {}
    unique_cols = []
    for col in columns:
        if col in seen:
            seen[col] += 1
            unique_cols.append(f"{col}.{seen[col]}")
        else:
            seen[col] = 0
            unique_cols.append(col)
    return unique_cols     
## Check data integrity based on the page and new DataFrame
def check_data_integrity(page, new_df):
    # Define expected columns per page index
    cols_map = {
        1: ['Optim Nbr', 'Cut.Mch', 'Type', 'Ext Fam', 'Int Fam', 'Circuit',
            'Wire/Tube/Splice', 'Section', 'Color 1', 'Color 2', 'Color 3',
            'length', 'Bundle Qty', ' Box Qty', 'Bundle by Box', 'Min Boxes',
            'Term A', 'Joint to A', 'Seal A', 'Strip A', 'Rmks A', 'Term B',
            'Joint to B', 'Seal B', 'Strip B', 'Rmks B', 'Doubling',
            'Tube Description', 'Tube Diameter', 'Tube Type', 'Tube Material',
            'Convoluted', 'Slitted', 'Splice Left Section', 'Splice Right Section',
            'Splice Tot Section', 'KBN Loc', 'Frozen', 'Urgent Pt', 'Label Fact',
            'Replenish Pt', 'Max nbr lbl', 'Old Max Nbr', 'Blocked', 'Remarks',
            'Print on Lbl', 'Circ Left 1'],
        2: ['Dataset', 'Nbr', 'Family', 'Deriv/Subassy', 'Circuit Type',
            'INT_FAMILY', 'Circuit Number', 'Cat', 'Cutting Machine',
            'Qty per bundle', 'Length', 'EPN(Wire/Tube/Splice)', 'Color', 'Color.1',
            'Color.2', 'Remarks', 'Remarks.1', 'Terminal', 'Terminal.1', 'Section', 
            'Seal', 'Strip (mm)', 'Strip (mm).1', 'Seal.1', 'Doubling',
            'Max Nbr of labels', 'WH Location', 'Item Desc (Sleeve)', 'Remarks.2'],
        3: ['Dataset', 'Nbr', 'Family', 'Deriv/Subassy', 'Circuit Type',
            'INT_FAMILY', 'Circuit Number', 'Cutting Machine', 'Cat',
            'EPN(Wire/Tube/Splice)', 'Qty per bundle', 'Max Nbr of labels',
            'WH Location'],
        4: ['Cut.Mch', 'Circuit', 'Fam', 'Effdate', 'Status', 'WH Loc', 'Inv. Loc',
            'Label Nbr', 'Qty', 'P.Ord', 'P.Ord.1', 'KBN Lot'],
        5: ['Cut.Mch', 'Circuit', 'Fam', 'Effdate', 'Status', 'WH Loc', 'Inv. Loc',
            'Label Nbr', 'Qty', 'P.Ord', 'P.Ord.1', 'KBN Lot']
    }

    page_index = pages.index(page)
    #print(f"Page Index: {page_index}")

    if page_index in cols_map:
        required = cols_map[page_index]
        return all(col in new_df.columns for col in required)
    elif page_index == 6:
        return new_df.shape[1] <= 2
    elif page_index == 7:
        return new_df.shape[1] <= 1

    return False
# insert_excel function
def insert_excel(page, sheet_key):
    #print(page)
    global df_holder

    # Clean up sheet_key
    sheet_key = sheet_key.strip()

    file_path = filedialog.askopenfilename(
        title=f"Select file for {sheet_key}",
        filetypes=[("Excel/CSV/PRN files", "*.xlsx *.xls *.csv *.prn")]
    )
    if not file_path:
        messagebox.showinfo("Cancelled", "No file selected. Please try again.")
        setup_page(page)
        return

    try:
        ext = os.path.splitext(file_path)[1].lower()
        if ext in ['.xlsx', '.xls']:
            new_df = pd.read_excel(file_path, dtype=str)
        elif ext == '.csv':
            new_df = pd.read_csv(
                file_path,
                delimiter=";",
                quotechar='"',
                header=0,
                skipinitialspace=False,
                decimal=".",
                thousands=" ",
                dtype=str
            )
        elif ext == '.prn':
            positions = [0, 9, 28, 32, 40, 50, 59, 68, 85, 91, 96, 106, 140]
            colspecs = [(positions[i], positions[i+1]) for i in range(len(positions)-1)]
            df_full = pd.read_fwf(
                file_path,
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
            raise ValueError(f"Unsupported file extension: {ext}")

        if new_df.empty:
            messagebox.showwarning(
                "No Data",
                f"No data found in the selected file:\n{file_path}"
            )
            setup_page(page)
            return

        # Check data integrity
        integrity_ok = check_data_integrity(page, new_df)
        if not integrity_ok:
            messagebox.showerror(
                "Data Integrity Error",
                f"The data in\n{file_path}\ndoes not match the expected format for '{sheet_key}'.\n"
                "Please verify and try again."
            )
            setup_page(page)
            return

        # Passed integrity: append or set
        if sheet_key in df_holder:
            df_holder[sheet_key] = pd.concat(
                [df_holder[sheet_key], new_df],
                ignore_index=True
            )
        else:
            df_holder[sheet_key] = new_df.copy()

        # Update page and preview
        page.accumulated_data = df_holder[sheet_key]
        page.preview_top10()

        messagebox.showinfo(
            "Success",
            f"Data for '{sheet_key}' inserted successfully!"
        )

    except Exception as e:
        messagebox.showerror("Error", f"Failed to load file:\n{e}")
        setup_page(page)
# Export, Delete, and Related Functions
def _export_all_data_worker():
    # Worker function to perform the export in the background.
    global df_holder  # Assume df_holder is a dict of {sheet_name: DataFrame}
    
    # Define the folder path and ensure it exists
    folder_path = os.path.join(os.getcwd(), "Multi_level_view")
    os.makedirs(folder_path, exist_ok=True)
    
    export_path = os.path.join(folder_path, "view_multi_level_data.xlsx")
    
    # Write non-empty DataFrames to separate sheets in the workbook
    with pd.ExcelWriter(export_path, engine="xlsxwriter") as writer:
        for key, value in df_holder.items():
            if not value.empty:
                value.to_excel(writer, sheet_name=key, index=False)
    return export_path
# Export all data function
def export_all_data():
    # Exports all data using a background thread, showing a loading modal during the operation.
    # Access the main window elements; adjust as necessary for your application
    home = pages[0]
    root = home.master
    
    # Create and display a loading modal (this should disable user interaction appropriately)
    loading = create_loading_modal(root)
    
    def worker_func():
        try:
            export_path = _export_all_data_worker()
            # Use root.after to ensure GUI operations (like opening the file) run in the main thread
            root.after(0, lambda: os.startfile(export_path))
        except Exception as e:
            # Use root.after to show the error message in the main thread
            root.after(0, lambda: messagebox.showerror("Error", f"Failed to export/open workbook:\n{e}"))
    
    # Start the export operation in a daemon thread
    worker = threading.Thread(target=worker_func, daemon=True)
    worker.start()
    
    # Periodically check if the worker thread is still running. Once it finishes, destroy the loading modal.
    def check_thread():
        if worker.is_alive():
            root.after(100, check_thread)
        else:
            loading.destroy()
    
    check_thread()
# Clear the treeview widget
def clear_tree(tree):
    # 1. Delete all rows
    for iid in tree.get_children():
        tree.delete(iid)

    # 2. Remove every defined column
    tree["columns"] = ()
# Delete data for a specific page
def delete_data(page):
    clear_tree(page.tree)
    page.accumulated_data = pd.DataFrame()
    setup_page(page)
# Check if a file is locked
def is_file_locked(filepath):

    if not os.path.exists(filepath):
        return False
    try:
        # Attempt to open exclusively
        handle = os.open(filepath, os.O_RDWR | os.O_EXCL)
        os.close(handle)
        return False
    except OSError:
        return True
# Delete all data and reset the application state
def delete_all_data():
    global df_holder, stop_processing

    # 1) Clear all stored DataFrames & reset pages
    df_holder.clear()
    for page in pages:
        if hasattr(page, "tree"):
            clear_tree(page.tree)
        page.accumulated_data = pd.DataFrame()
        setup_page(page)

    # 2) Clear Home page entries
    home = pages[0]
    if hasattr(home, 'filename_entry'):
        home.filename_entry.delete(0, END)
    if hasattr(home, 'filepath_entry'):
        home.filepath_entry.delete(0, END)

    # Attempt deletion
    export_path = os.path.join(os.getcwd(), "view_multi_data.xlsx")
    deleted = False
    if os.path.exists(export_path):
        if is_file_locked(export_path):
            messagebox.showwarning(
                "Cannot Delete File",
                f"The file is currently open:\n{export_path}\n\n"
                "Please close it before resetting."
            )
            # bail out early: we couldn’t delete
            return 
        try:
            os.remove(export_path)
            deleted = True
        except Exception as e:
            messagebox.showerror(
                "Deletion Error",
                f"Failed to delete path:{export_path}.\n{e}"
            )
            # bail out on real error
            return

    # 4) Show one final info of what happened
    if deleted:
        messagebox.showinfo(
            "Deletion Success",
            f"All data cleared and file deleted:\n{export_path}"
        )
    else:
        messagebox.showinfo(
            "Reset Complete",
            "All data cleared."
        )
    # 5) Go home & re-enable processing
    show_page(home)
    stop_processing = False
# Open the output file
def open_output():
    home_page = pages[0]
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
# set the pages
def setup_page(page):
    # Clear old widgets from the controls_frame (not the whole content_frame)
    for child in page.controls_frame.winfo_children():
        child.destroy()

    page_index = pages.index(page)

    # Rebuild your step buttons
    for step_text, btn_text, style, width in steps:
        # skip any step that doesn't belong on this page
        if get_page_index(step_text) != page_index:
            continue

        # define cmd up front
        cmd = None
        bt = btn_text.strip().upper()

        if bt == "INSERT":
            # only insert if no data yet
            if page.accumulated_data.empty:
                cmd = lambda p=page: insert_excel(p, p.sheet_name)
        elif bt == "DELETE":
            cmd = delete_all_data if page_index == 0 else (lambda p=page: delete_data(p))
        elif bt == "NEXT PAGE":
            cmd = lambda p=page: go_next_page(p)
        elif bt == "GENERATE LEVELS":
            cmd = generate_similarities
        elif bt == "OPEN OUTPUT FILE":
            cmd = open_output

        # create the button (cmd may be None, which simply disables clicks)
        btn = create_step_button(
            page.controls_frame,
            step_text, btn_text, style, width,
            command=cmd
        )

        # disable the INSERT button if data’s already there
        if bt == "INSERT" and not page.accumulated_data.empty:
            btn.config(state="disabled")

    # 3) “View All Data” only on the Home page
    #if page_index == 0:
    #    tb.Button(
    #        page.controls_frame,
    #        text="View All Data in Excel",
    #        bootstyle="info",
    #        command=export_all_data
    #    ).pack(pady=10)

    # 4) Add a “Next Page” button on pages 1…N–1
    if 0 < page_index < len(pages):
        tb.Button(
            page.controls_frame,
            text="Next Page",
            bootstyle="secondary",
            width=20,
            command=lambda p=page: go_next_page(p)
        ).pack(side="bottom", pady=(40, 30), ipady=10)
# switch pages
def go_next_page(current_page):
    idx = pages.index(current_page)
    if idx < len(pages) - 1:
        show_page(pages[idx + 1])
    else:
        show_page(pages[0])
# Create a step button with a label and a button.
def create_step_button(parent, step_text, button_text, bootstyle, width, command=None):
    frame = ttk.Frame(parent, padding=(100, 10, 100, 10))
    frame.pack(fill="x", pady=5)
    
    label = tb.Label(frame, text=step_text, font=("Arial", 10, "bold"))
    label.pack(side="left")
    
    btn = tb.Button(frame, text=button_text, bootstyle=bootstyle, width=width)
    btn.pack(side="right", ipady=5)
    
    # Determine button type in uppercase without surrounding whitespace.
    button_type = button_text.strip().upper()
    
    if button_type == "INSERT" and command is not None:
        def on_click():
            btn.config(state='disabled')
            command()
        btn.config(command=on_click) 
    # DELETE button: clear the global df_holder data.
    elif button_type == "DELETE":
        def on_delete():
            global df_holder
            # Extract the page name from the page title.
            # For instance, if step_text is "Home: Menu", then page_name becomes "Menu".
            page_name = step_text[15::]
            if page_name in df_holder.keys():
                # Remove the key from the dictionary.
                df_holder.pop(page_name)
                messagebox.showinfo("Success", f"Page  deleted successfully.")   
            if command:
                command()
        btn.config(command=on_delete)
    elif command is not None:
        btn.config(command=command)       
    return btn
# Function to determine the page index based on the step text.
def get_page_index(step_text):
    if "Gamme" in step_text:
        return 1
    elif "CU Derivative" in step_text:
        return 2
    elif "LP Derivative" in step_text:
        return 3
    elif "CU Stock" in step_text:
        return 4
    elif "LP Stock" in step_text:
        return 5
    elif "Logistic" in step_text:
        return 6
    elif "Engeneering" in step_text:
        return 7
    else:
        return 0
#############################################      app interface     ###############################################
# Global data holder
df_holder = {}
# The BasePage Class
class BasePage(tb.Frame):
    def __init__(self, parent, page_title):
      super().__init__(parent)

      # Main title
      tb.Label(self, text="Multi-Level", font=("Arial", 20, "bold")) \
        .pack(pady=(10, 5))

      # Instructional message
      tb.Label(
          self,
          text="Important: Follow the steps to achieve the intended results!",
          bootstyle="danger",
          wraplength=400,
          font=("Arial", 8, "bold"),
          padding=(0, 10, 0, 10)
      ).pack(pady=(0, 20))

      # Page-specific title
      tb.Label(self, text=page_title, font=("Arial", 16, "bold")).pack(pady=(0, 20))

      # content container
      self.content_frame = ttk.Frame(self, padding=(0, 15, 0, 15))
      self.content_frame.pack(fill="both", expand=True)

      # separate frame for step‐buttons
      self.controls_frame = ttk.Frame(self.content_frame)
      self.controls_frame.pack(fill="x", pady=(0, 10))

      # separate frame for the Treeview (paged view)
      self.tree_container = ttk.Frame(self.content_frame)
      self.tree_container.pack(fill="both", expand=True)

      # Data accumulator
      self.accumulated_data = pd.DataFrame()

      # Home vs Data page logic
      if page_title.strip().lower() == "home: menu":
          self._build_home_inputs()
      else:
          # paging attributes
          self.page_index = 0
          self.page_size  = 80
          # build the paged Treeview into tree_container
          self._build_paged_treeview(parent=self.tree_container)
    # build home inputs      
    def _build_home_inputs(self):
        """Build file name & path inputs on Home page."""
        frame = ttk.Frame(self, padding=(100, 10, 100, 10))
        frame.pack(fill="x", pady=(10, 10))

        tb.Label(frame, text="Output File Name:", font=("Arial", 10, "bold")) \
          .pack(anchor="w", pady=(5, 0))
        self.filename_entry = tb.Entry(frame, width=50)
        self.filename_entry.pack(fill="x", pady=(5, 10))

        tb.Label(frame, text="Output File Path:", font=("Arial", 10, "bold")) \
          .pack(anchor="w", pady=(5, 0))
        self.filepath_entry = tb.Entry(frame, width=50)
        self.filepath_entry.pack(fill="x", pady=(5, 10))

        self.browse_button = tb.Button(
            frame, text="Browse", bootstyle="info", command=self.browse_folder
        )
        self.browse_button.pack(pady=(5, 10))
    # Browse folder function
    def browse_folder(self):
        folder_selected = filedialog.askdirectory(title="Select Output Folder")
        if folder_selected:
            self.filepath_entry.delete(0, END)
            self.filepath_entry.insert(0, folder_selected)
    # Get the output file path based on user input
    def get_output_file_path(self):
        filename = self.filename_entry.get().strip()
        filepath = self.filepath_entry.get().strip()
        if not filename.endswith(".xlsx"):
            filename += ".xlsx"
        return os.path.join(filepath, filename) if filepath else filename

    # ─────────────── Paging Treeview for Data pages ───────────────
    def _build_paged_treeview(self, parent):
        """One Treeview + scrollbars + Prev/Next + Page X/Y label."""
        tree = tb.Treeview(parent, bootstyle=tb.INFO, show="headings")
        vsb  = ttk.Scrollbar(parent, orient=VERTICAL,   command=tree.yview)
        hsb  = ttk.Scrollbar(parent, orient=HORIZONTAL, command=tree.xview)

        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.pack(fill=BOTH, expand=YES)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")

        nav = ttk.Frame(parent)
        nav.pack(fill="x", pady=5)
        self.page_label = tb.Label(nav, text="Data Sample", font=("Arial",10,"bold"))
        self.page_label.pack(side="left", expand=True)

        # stash tree and updater
        self.tree = tree
    # Preview top 10 rows in the Treeview
    def preview_top10(self):
        # grab first 10 rows and first 10 columns
        df = self.accumulated_data.head(20).iloc[:, :15]

        # clear out any existing rows
        self.tree.delete(*self.tree.get_children())

        # configure only up to 10 columns
        cols = list(df.columns)
        self.tree["columns"] = cols
        for col in cols:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=100, anchor="w")

        # insert those rows
        for _, row in df.iterrows():
            self.tree.insert("", "end", values=list(row))
# ------------------------------------------
# ------- Main Application interfac --------
# Create the main application window with a modern theme
root = tb.Window(
    themename="flatly",
    title="Multi-Level Interface",
    size=(900, 900),  # Tuple (width, height)
    resizable=(True, True),
    alpha=1,
    iconphoto='C:\\Multi_level_app\\pictures\\images.png'  # Provide a valid PhotoImage if desired
)
# Create a container that will hold all pages
container = tb.Frame(root)
container.pack(fill="both", expand=True)
# Create a persistent navigation bar at the bottom of the window
nav_bar = tb.Frame(root)
nav_bar.pack(side=BOTTOM, fill=Y, pady=(0, 20))
# Define page titles – each string is "Label: Sheet Name"
page_titles = [
    "Home: Menu",
    "Data: Gamme data",
    "Data: CU Derivative data",
    "Data: LP Derivative data",
    "Data: CU Stock data",
    "Data: LP Stock data",
    "Data: Logistic data",
    "Data: Engeneering data"
]
# Create a list of BasePage instances, one for each page title.
pages = []
for title in page_titles:
    page = BasePage(container, title)
    # Use the text after the colon as the sheet name, e.g., "Overview", "Père et Fils data", etc.
    page.sheet_name = title.split(":")[-1].strip()
    pages.append(page)
    page.place(relx=0, rely=0, relwidth=1, relheight=1)
# Function to show a specific page by raising it to the top.
def show_page(page):
    page.tkraise()
# Create navigation buttons.
for i, title in enumerate(page_titles):
    btn_text = title.split(":")[-1].strip()
    nav_btn = tb.Button(
        nav_bar,
        text=btn_text,
        bootstyle="primary-outline",
        command=lambda i=i: show_page(pages[i])
    )
    nav_btn.pack(side="left", padx=5, pady=5)
# Define steps (tuples: step_text, button_text, bootstyle, width)
steps = [
    ("Step 1: Delete old data", "DELETE", "danger-outline", 20),
    ("Step 2: Navigate to the next page to insert the needed data", "Next Page", "dark-outline", 20),

    ("Step 2: Import Gamme data", "INSERT", "warning-outline", 20),
    ("Step 2: Delete Gamme data", "DELETE", "danger-outline", 20),

    ("Step 2: Import CU Derivative data", "INSERT", "warning-outline", 20),
    ("Step 2: Delete CU Derivative data", "DELETE", "danger-outline", 20),

    ("Step 2: Import LP Derivative data", "INSERT", "warning-outline", 20),
    ("Step 2: Delete LP Derivative data", "DELETE", "danger-outline", 20),

    ("Step 2: Import CU Stock data", "INSERT", "warning-outline", 20),  
    ("Step 2: Delete CU Stock data", "DELETE", "danger-outline", 20),

    ("Step 2: Import LP Stock data", "INSERT", "warning-outline", 20),  
    ("Step 2: Delete LP Stock data", "DELETE", "danger-outline", 20),

    ("Step 2: Import Logistic data", "INSERT", "warning-outline", 20),
    ("Step 2: Delete Logistic data", "DELETE", "danger-outline", 20),

    ("Step 2: Import Engeneering data", "INSERT", "warning-outline", 20),
    ("Step 2: Delete Engeneering data", "DELETE", "danger-outline", 20),

    ("Step 3: Generate Levels", "Generate Levels", "info-outline", 20),
    ("Step 4: Open Excel file", "Open Output File", "success-outline", 20)
]
# Initial setup for all pages.
for page in pages:
    setup_page(page)
# Show home page at startup.
show_page(pages[0])
# Main loop 
root.mainloop()