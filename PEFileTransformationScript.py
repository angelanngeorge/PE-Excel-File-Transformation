import pandas as pd
from openpyxl import load_workbook

# Load the Excel file
file_path = r"C:\Users\angel.george\Downloads\2025-09_PE.xlsx"  # Adjust file path
wb = load_workbook(file_path)
ws = wb.active  

# Load the data into pandas
df = pd.read_excel(file_path, header=None)

# Define keywords
start_keyword_A = "CONETEC PERU SAC"  # Appears in Column A
start_keyword_D = "Total:"  # Appears in Column D
end_keyword = "Cuenta"  # The stopping point

# Find occurrences of "CONETEC PERU SAC" in column A (column index 0)
start_indices_A = df[df[0].astype(str).str.contains(start_keyword_A, case=False, na=False)].index.tolist()

# Find occurrences of "TOTAL" in column D (column index 3)
start_indices_D = df[df[3].astype(str).str.contains(start_keyword_D, case=False, na=False)].index.tolist()

# Find occurrences of "Cuenta" (in any column)
end_indices = df[df.apply(lambda row: row.astype(str).str.contains(end_keyword, case=False, na=False).any(), axis=1)].index.tolist()

# Preserve the first instance of "CONETEC PERU SAC" and "Cuenta"
if start_indices_A:
    first_conetec_index = start_indices_A[0]  # Keep the first "CONETEC PERU SAC"
    start_indices_A = start_indices_A[1:]  # Remove from deletion list

if end_indices:
    first_cuenta_index = end_indices[0]  # Keep the first "Cuenta"
    end_indices = end_indices[1:]  # Remove from deletion list

# Combine remaining "TOTAL" and "CONETEC PERU SAC" start positions
start_indices = sorted(set(start_indices_A).union(set(start_indices_D)))

# List of rows to delete
rows_to_delete = []

# Process each start index
for start_index in start_indices:
    # Find the first "Cuenta" after the current start_index
    valid_end_indices = [ei for ei in end_indices if ei > start_index]
    
    if valid_end_indices:
        end_index = min(valid_end_indices)  # Get the first occurrence of "Cuenta" after start
        rows_to_delete.extend(range(start_index, end_index + 1))  # Include "Cuenta" row in deletion
    else:
        print(f"No 'Cuenta' found after row {start_index}, skipping deletion for this block.")

# Ensure unique rows and sort in descending order (to prevent shifting issues when deleting)
rows_to_delete = sorted(set(rows_to_delete), reverse=True)

# Unmerge cells before deletion
for row in rows_to_delete:
    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.min_row <= row + 1 <= merged_range.max_row:
            ws.unmerge_cells(str(merged_range))

# Delete rows from the worksheet
for row in rows_to_delete:
    ws.delete_rows(row + 1)  # Adjust for 1-based indexing in openpyxl

# Save the workbook
wb.save(file_path)

print("Successfully deleted all extra occurrences of 'CONETEC PERU SAC' or 'TOTAL' up to 'Cuenta', preserving the first instances.")
