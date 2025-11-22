from flask import Flask, render_template, request, send_file, flash, redirect, url_for
import pdfplumber
import pandas as pd
import re
import io

app = Flask(__name__)
app.secret_key = 'super_secret_hdfc_key'  # Needed for showing error messages


# --- 1. CORE LOGIC: AMOUNT PARSING ---
def get_amount_value(amount_str, description_str):
    """
    Parses the amount string.
    Returns a float (negative for credits/payments, positive for spends).
    """
    if amount_str is None:
        return 0.0

    raw_amount = str(amount_str).strip()
    raw_desc = str(description_str).strip()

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

    numeric_val = re.sub(r'[^\d.]', '', raw_amount)

    try:
        val = float(numeric_val)
        if is_credit:
            val = -val
        return val
    except ValueError:
        return 0.0


# --- 2. CORE LOGIC: DATE & TIME CLEANING ---
def clean_date_time(raw_date_col, raw_desc_col):
    """
    Fixes split dates and removes time.
    """
    final_date = raw_date_col
    actual_desc = raw_desc_col

    # Fix Split Date (e.g., "25|")
    match = re.match(r'^(\d{2})[\|\s]?\s?(\d{2}:\d{2})\s?(.*)', raw_desc_col)

    if match:
        year_end = match.group(1)
        actual_desc = match.group(3)
        final_date = f"{raw_date_col}{year_end}"
    else:
        final_date = raw_date_col.replace('|', ' ').strip()

    # Remove Time (keep only the date part)
    final_date = final_date.split(' ')[0]

    return final_date, actual_desc


# --- 3. CORE LOGIC: INTELLIGENT COLUMN SEARCH ---
def find_amount_column(row_items):
    """
    Scans backwards to find the real Amount, ignoring ghost columns (0, Cr, l).
    """
    for i in range(len(row_items) - 1, 0, -1):
        val = row_items[i]
        if not val: continue

        clean_val = re.sub(r'[^\d]', '', val)

        # Skip artifacts
        if val in ['Cr', 'Dr', 'l', 'C', '+', '|']: continue

        # Skip single digit garbage (common in HDFC parsing)
        if len(clean_val) == 1 and val.strip() in ['0', '1', '2', '3', '4', '5', '6', '7', '8', '9']:
            continue

        if len(clean_val) > 0:
            return val, i

    return row_items[-1], len(row_items) - 1


# --- 4. MAIN PROCESSOR ---
def process_pdf(file_stream, password=None):
    transactions = []

    # Open the PDF from memory (file_stream)
    with pdfplumber.open(file_stream, password=password) as pdf:
        for page in pdf.pages:
            table = page.extract_table(table_settings={
                "vertical_strategy": "text",
                "horizontal_strategy": "text",
                "snap_tolerance": 3
            })

            if not table: continue

            for row in table:
                cleaned_row = [str(item).strip() for item in row if item is not None and str(item).strip() != '']
                if len(cleaned_row) < 3: continue

                first_col = cleaned_row[0]

                # Check for Date Pattern
                if re.match(r'\d{1,2}/\d{2}/\d{2,4}', first_col):

                    # A. Find Real Amount Column
                    raw_amount, amount_idx = find_amount_column(cleaned_row)
                    raw_date_col = cleaned_row[0]

                    # B. Construct Description
                    if amount_idx > 1:
                        raw_desc_col = " ".join(cleaned_row[1:amount_idx])
                    else:
                        raw_desc_col = cleaned_row[1]

                    # C. Fix Date & Remove Time
                    final_date, final_desc = clean_date_time(raw_date_col, raw_desc_col)

                    # D. Fix Split Amounts (Merging "C 10" + ",000.00")
                    split_match = re.search(r'(\s(?:\+|C|Cr)\s?[\d,]+\.?\d*)$', final_desc, re.IGNORECASE)
                    amount_to_process = raw_amount

                    if split_match:
                        partial_part = split_match.group(1)
                        partial_digits = re.sub(r'[^\d]', '', partial_part)
                        if len(partial_digits) > 0:
                            amount_to_process = partial_part + raw_amount
                            final_desc = final_desc.replace(partial_part, "").strip()

                    # E. Artifact Cleanup (Time and single digits at start of desc)
                    final_desc = re.sub(r'^\d{2}:\d{2}\s*', '', final_desc)
                    final_desc = re.sub(r'^\d\s+', '', final_desc)

                    txn = {
                        "Date & Time": final_date,
                        "Description": final_desc,
                        "Amount": get_amount_value(amount_to_process, final_desc),
                    }
                    transactions.append(txn)

    return transactions


# --- 5. WEB ROUTES ---
@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        # File Validation
        if 'pdf_file' not in request.files:
            flash('No file uploaded', 'danger')
            return redirect(request.url)

        file = request.files['pdf_file']
        if file.filename == '':
            flash('No selected file', 'danger')
            return redirect(request.url)

        # Get Form Data
        password = request.form.get('password') or None
        month = request.form.get('month')
        year = request.form.get('year')

        try:
            # Process PDF
            data = process_pdf(file, password)

            if not data:
                flash('No transactions found. Is this a valid HDFC statement?', 'warning')
                return redirect(request.url)

            # Create Excel
            df = pd.DataFrame(data)
            df['Person'] = ""
            df['Remarks'] = ""
            df['Month'] = month
            df['Year'] = year

            cols = ["Date & Time", "Description", "Amount", "Person", "Remarks", "Month", "Year"]
            df = df[cols]

            # Prepare Download
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, index=False)
            output.seek(0)

            filename = f"HDFC_Statement_{month}_{year}.xlsx"
            return send_file(output, download_name=filename, as_attachment=True)

        except Exception as e:
            error_msg = str(e)
            if "Password" in error_msg or "Encrypted" in error_msg:
                flash('Incorrect Password or File is Locked.', 'danger')
            else:
                flash(f'Error: {error_msg}', 'danger')
            return redirect(request.url)

    return render_template('index.html')


if __name__ == '__main__':
    app.run(debug=True, port=5000)