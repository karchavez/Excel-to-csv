import os
import pandas as pd

# Ask user for folder path (no default allowed)
user_input = input("Enter folder path containing Excel files: ").strip()
if not user_input:
    raise SystemExit("Folder path is required. Script exited.")
folder_path = user_input

# Excel file extensions
extensions = ('.xls', '.xlsx')

for file_name in os.listdir(folder_path):
    if file_name.lower().endswith(extensions):
        full_path = os.path.join(folder_path, file_name)
        base_name = os.path.splitext(file_name)[0]
        try:
            # Use context manager to ensure file is closed and resources are released
            with pd.ExcelFile(full_path) as excel_file:
                sheets = excel_file.sheet_names

                # If only one sheet, save with base name. If multiple, add sheet suffix.
                if len(sheets) == 1:
                    df = pd.read_excel(excel_file, sheet_name=sheets[0])
                    csv_name = f"{base_name}.csv"
                    csv_path = os.path.join(folder_path, csv_name)
                    df.to_csv(csv_path, index=False, encoding='utf-8-sig')
                    print(f"Generated: {csv_path}")
                else:
                    for sheet_name in sheets:
                        df = pd.read_excel(excel_file, sheet_name=sheet_name)
                        safe_sheet = sheet_name.replace(' ', '_').replace('/', '_')
                        csv_name = f"{base_name}_{safe_sheet}.csv"
                        csv_path = os.path.join(folder_path, csv_name)
                        df.to_csv(csv_path, index=False, encoding='utf-8-sig')
                        print(f"Generated: {csv_path}")

            # Remove the Excel file only after successful conversion
            os.remove(full_path)
            print(f"Deleted: {full_path}")
        except Exception as e:
            print(f"Error with {full_path}: {e}")

print("Conversion completed.")