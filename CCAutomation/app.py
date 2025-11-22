import pdfplumber
import pandas as pd
import os
import re
from getpass import getpass
import tkinter as tk
from tkinter import filedialog


def get_amount_value(amount_str, description_str):
    """
    Parses the amount string.
    Returns a float (negative for credits/payments, positive for spends).
    """
    if amount_str is None:
        return 0.0

    raw_amount = str(amount_str).strip()
    raw_desc = str(description_str).strip()

    # --- LOGIC: CREDIT DETECTION ---
    is_credit = False

    # Case 1: '+' is in the Amount column
    if '+' in raw_amount:
        is_credit = True

    # Case 2: Description ends with '+' or '+ C'
    elif raw_desc.endswith('+') or raw_desc.endswith('+ C'):
        is_credit = True

    # Case 3: "Cr" suffix in amount
    elif raw_amount.lower().endswith('cr'):
        is_credit = True

    # Case 4: Text fallback
    elif "PAYMENT" in raw_desc.upper().replace(' ', ''):
        is_credit = True

    # Cleanup to get the number
    numeric_val = re.sub(r'[^\d.]', '', raw_amount)

    try:
        val = float(numeric_val)
        if is_credit:
            val = -val
        return val
    except ValueError:
        return 0.0


def clean_date_time(raw_date_col, raw_desc_col):
    """
    Fixes split dates and removes time.
    """
    final_date = raw_date_col
    actual_desc = raw_desc_col

    # 1. Fix Split Date (e.g., "25|")
    match = re.match(r'^(\d{2})[\|\s]?\s?(\d{2}:\d{2})\s?(.*)', raw_desc_col)

    if match:
        year_end = match.group(1)
        actual_desc = match.group(3)
        final_date = f"{raw_date_col}{year_end}"
    else:
        final_date = raw_date_col.replace('|', ' ').strip()

    # 2. Remove Time
    final_date = final_date.split(' ')[0]

    return final_date, actual_desc


def find_amount_column(row_items):
    """
    Scans the row backwards to find the true Amount column.
    Skips garbage like '0', 'Cr', 'l', '+', or empty strings.
    Returns: (amount_value, index_of_amount)
    """
    # Iterate backwards from the last item
    for i in range(len(row_items) - 1, 0, -1):
        val = row_items[i]

        # Skip if empty
        if not val:
            continue

        # Clean validation check
        # We want something that has digits, but isn't just a single '0' or '6'
        clean_val = re.sub(r'[^\d]', '', val)

        # Skip common artifacts
        if val in ['Cr', 'Dr', 'l', 'C', '+', '|']:
            continue

        # Skip single digit garbage (common in HDFC parsing) like "0" or "6"
        if len(clean_val) == 1 and val.strip() in ['0', '1', '2', '3', '4', '5', '6', '7', '8', '9']:
            continue

        # If we found digits, this is likely our amount
        if len(clean_val) > 0:
            return val, i

    # Fallback: If nothing good found, return last col
    return row_items[-1], len(row_items) - 1


def extract_data(pdf_path, password=None):
    transactions = []

    try:
        with pdfplumber.open(pdf_path, password=password) as pdf:
            print(f"Successfully opened PDF. Processing {len(pdf.pages)} pages...")

            for page in pdf.pages:
                table = page.extract_table(table_settings={
                    "vertical_strategy": "text",
                    "horizontal_strategy": "text",
                    "snap_tolerance": 3
                })

                if not table:
                    continue

                for row in table:
                    cleaned_row = [str(item).strip() for item in row if item is not None and str(item).strip() != '']

                    if len(cleaned_row) < 3:
                        continue

                    first_col = cleaned_row[0]

                    if re.match(r'\d{1,2}/\d{2}/\d{2,4}', first_col):

                        # --- NEW LOGIC: INTELLIGENT AMOUNT SEARCH ---
                        raw_amount, amount_idx = find_amount_column(cleaned_row)

                        raw_date_col = cleaned_row[0]

                        # Join Description (everything between Date and Amount)
                        if amount_idx > 1:
                            raw_desc_col = " ".join(cleaned_row[1:amount_idx])
                        else:
                            raw_desc_col = cleaned_row[1]

                        # Fix Date & Desc
                        final_date, final_desc = clean_date_time(raw_date_col, raw_desc_col)

                        # --- MERGE SPLIT AMOUNTS ---
                        # Case: Desc ends in "C 10" and Amount is ",000.00"
                        # Regex looks for: space + C/+/Cr + digits/commas at end of desc
                        split_match = re.search(r'(\s(?:\+|C|Cr)\s?[\d,]+\.?\d*)$', final_desc, re.IGNORECASE)
                        amount_to_process = raw_amount

                        if split_match:
                            partial_part = split_match.group(1)  # e.g. " C 10"
                            # Extract just the digits from that partial part
                            partial_digits = re.sub(r'[^\d]', '', partial_part)

                            # Only merge if we actually found digits in the description tail
                            if len(partial_digits) > 0:
                                amount_to_process = partial_part + raw_amount
                                final_desc = final_desc.replace(partial_part, "").strip()

                        # Artifact Cleanup
                        final_desc = re.sub(r'^\d{2}:\d{2}\s*', '', final_desc)
                        final_desc = re.sub(r'^\d\s+', '', final_desc)

                        txn = {
                            "Date & Time": final_date,
                            "Description": final_desc,
                            "Amount": get_amount_value(amount_to_process, final_desc),
                        }
                        transactions.append(txn)

    except Exception as e:
        return None, str(e)

    return transactions, None


def main():
    # --- CONFIGURATION ---
    output_file = "HDFC_Statement_Master.xlsx"

    print("--- HDFC Statement Extractor ---")
    print("Select your PDF file from the dialog window...")

    root = tk.Tk()
    root.withdraw()

    pdf_path = filedialog.askopenfilename(
        title="Select HDFC Credit Card Statement",
        filetypes=[("PDF Files", "*.pdf"), ("All Files", "*.*")]
    )

    if not pdf_path:
        print("❌ No file selected. Exiting.")
        return

    print(f"Selected: {pdf_path}")

    if not os.path.exists(pdf_path):
        print("Error: File path invalid.")
        return

    password = None
    try:
        with pdfplumber.open(pdf_path) as _:
            pass
    except Exception as e:
        print("\n🔒 This file seems password protected.")
        password = getpass("Enter PDF Password: ")

    print("\n--- Accounting Details ---")
    month = input("Enter Accounting Month (e.g. Nov): ")
    year = input("Enter Accounting Year (e.g. 2025): ")

    print("\nExtracting data...")
    data, error = extract_data(pdf_path, password)

    if error:
        print(f"❌ Failed: {error}")
        return

    if not data or len(data) == 0:
        print("❌ No transactions found.")
        return

    new_df = pd.DataFrame(data)

    new_df['Person'] = ""
    new_df['Remarks'] = ""
    new_df['Month'] = month
    new_df['Year'] = year

    cols = ["Date & Time", "Description", "Amount", "Person", "Remarks", "Month", "Year"]
    new_df = new_df[cols]

    print(f"✅ Extracted {len(new_df)} transactions.")

    if os.path.exists(output_file):
        print(f"Found existing {output_file}. Appending...")
        try:
            existing_df = pd.read_excel(output_file)
            combined_df = pd.concat([existing_df, new_df], ignore_index=True)
            combined_df.to_excel(output_file, index=False)
            print(f"Success! Data added to {output_file}")
        except Exception as e:
            print(f"Error saving file: {e}")
            print("Make sure the Excel file is closed and try again.")
    else:
        print(f"Creating new file: {output_file}...")
        new_df.to_excel(output_file, index=False)
        print("Success! File created.")


if __name__ == "__main__":
    main()