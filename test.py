import pdfplumber
import pandas as pd
import re
from datetime import datetime


# -----------------------------
# EXTRACT TEXT
# -----------------------------
def extract_text(pdf_path):
    text = ""

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                text += t + "\n"

    # Fix glued text like "Mar 1Opening"
    text = re.sub(r'([A-Za-z]{3}\s\d{1,2})([A-Za-z])', r'\1 \2', text)

    return text


# -----------------------------
# EXTRACT YEAR
# -----------------------------
def extract_year(text):
    match = re.search(r'\b(20\d{2})\b', text)
    return int(match.group(1)) if match else 2024


# -----------------------------
# SAFE DATE PARSER
# -----------------------------
def convert_date(date_str, year):
    try:
        return datetime.strptime(f"{date_str} {year}", "%b %d %Y")
    except:
        return None


# -----------------------------
# CLEAN DESCRIPTION
# -----------------------------
def clean_description(chunk, date_str):
    desc = chunk

    # Remove amounts
    desc = re.sub(r'-?\$?\s*\d[\d,]*\.\d{2}', '', desc)

    # Remove Debit/Credit
    desc = re.sub(r'\bDebit\b|\bCredit\b', '', desc, flags=re.IGNORECASE)

    # Remove date
    desc = desc.replace(date_str, '')

    # Remove noise
    desc = re.sub(r'Opening Balance', '', desc, flags=re.IGNORECASE)
    desc = re.sub(r'Previous Balance', '', desc, flags=re.IGNORECASE)

    # Remove junk characters
    desc = re.sub(r'[^A-Za-z0-9\s\-\#&]', ' ', desc)

    # Normalize spaces
    desc = re.sub(r'\s+', ' ', desc).strip()

    return desc

    # -----------------------------
    # OPENING BALANCE DETECTION
    # -----------------------------
    if re.search(r'Opening Balance', chunk, re.IGNORECASE):

        amount_match = re.search(r'\$?\s*\d[\d,]*\.\d{2}', chunk)

        if amount_match:
            balance_val = float(
                amount_match.group().replace("$", "").replace(",", "").strip()
            )

            data.append([
                txn_date,
                "Opening Balance",
                None,      # Amount
                balance_val
            ])
        
        continue  # skip normal transaction logic


# -----------------------------
# PARSE TRANSACTIONS
# -----------------------------
def parse_transactions(text, year):

    pattern = r'([A-Za-z]{3}\s+\d{1,2})'
    matches = list(re.finditer(pattern, text))

    data = []

    for i in range(len(matches)):

        start = matches[i]
        end = matches[i + 1] if i + 1 < len(matches) else None

        chunk = text[start.start(): end.start() if end else len(text)]

        date_str = start.group(1)
        txn_date = convert_date(date_str, year)

        if txn_date is None:
            continue

        # -----------------------------
        # Extract Amount & Balance
        # -----------------------------
        amount = None
        balance = None
        txn_type = None

        # Detect type from text FIRST
        if re.search(r'\bDebit\b', chunk, re.IGNORECASE):
            txn_type = "DEBIT"
        elif re.search(r'\bCredit\b', chunk, re.IGNORECASE):
            txn_type = "CREDIT"

        # Extract all currency values (preserve sign)
        amount_matches = re.findall(r'[-+]?\s*\$?\s*\d[\d,]*\.\d{2}', chunk)

        clean_amounts = []
        for amt in amount_matches:
            cleaned = amt.replace("$", "").replace(",", "").strip()
            try:
                clean_amounts.append(float(cleaned))
            except:
                pass

        # Assign values
        if clean_amounts:
            amount = clean_amounts[0]
        if len(clean_amounts) > 1:
            balance = clean_amounts[1]
      
        if amount is not None:
        # If sign already exists → trust it
            if amount < 0:
                txn_type = "DEBIT"
            elif amount > 0 and txn_type is None:
                txn_type = "CREDIT"

            # If no sign → use txn_type
            if txn_type == "DEBIT":
                amount = -abs(amount)
            elif txn_type == "CREDIT":
                amount = abs(amount)

        # -----------------------------
        # Clean Description
        # -----------------------------
        description = clean_description(chunk, date_str)

        # -----------------------------
        # VALID TRANSACTION FILTER
        # -----------------------------
        amount if amount is not None else None
        
        if amount is None and balance is None:
            continue

        data.append([
            txn_date,
            description,
            txn_type,
            amount,
            balance
        ])

    return pd.DataFrame(data, columns=[
        "Date", "Description", "Type", "Amount", "Balance"
    ])


# -----------------------------
# MAIN
# -----------------------------
if __name__ == "__main__":

    pdf_path = r"A:\Python\Automation\March bank statement.pdf"
    output_file = r"A:\Python\Automation\Output.xlsx"

    # Extract
    text = extract_text(pdf_path)
    year = extract_year(text)

    # Parse
    df = parse_transactions(text, year)

    print(f"Extracted transactions: {len(df)}")

    if df.empty:
        print("❌ No transactions found")
        exit()

    # -----------------------------
    # TRANSFORM
    # -----------------------------
    df["Date"] = pd.to_datetime(df["Date"])
    df.sort_values("Date", inplace=True)
    
    #Amount check before split
    print(df[["Description", "Amount"]].head(10))
    
    # Debit / Credit split
    df["Debit"] = df["Amount"].apply(
        lambda x: abs(x) if pd.notna(x) and x < 0 else ""
    )

    df["Credit"] = df["Amount"].apply(
        lambda x: x if pd.notna(x) and x > 0 else ""
    )

    # Remove Amount column
    #df.drop(columns=["Amount"], inplace=True)

    # Remove blank rows
    df = df[
        (df["Debit"] != "") |
        (df["Credit"] != "") |
        (df["Balance"].notna())
    ]

    # Final column order
    df = df[[
        "Date",
        "Description",
        "Debit",
        "Credit",
        "Balance"
    ]]

    # -----------------------------
    # SAVE TO EXCEL
    # -----------------------------
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)

        worksheet = writer.sheets["Sheet1"]

        # Format date column
        for cell in worksheet["A"]:
            cell.number_format = "MM-DD-YYYY"

    print("✅ Saved:", output_file)