import pandas as pd
import re
import os
from datetime import datetime
#from pdf2image import convert_from_path
#import pytesseract

def extract_text(pdf_path):
    from PyPDF2 import PdfReader
    from pdf2image import convert_from_path
    import pytesseract
    
    pytesseract.pytesseract.tesseract_cmd = r"C:\Users\rhpra\AppData\Local\Programs\Tesseract-OCR\tesseract.exe"
    
    reader = PdfReader(pdf_path)

    text = ""

    # Try normal extraction first
    for page in reader.pages:
        page_text = page.extract_text()

        if page_text and len(page_text.strip()) > 50:
            text += page_text + "\n"

    # If nothing extracted → FULL OCR fallback
    if len(text.strip()) < 50:
        images = convert_from_path(
            pdf_path,
            dpi=300,
            poppler_path="C:\\popplar\\poppler-25.12.0\\Library\\bin"
        )

        for img in images:
            text += pytesseract.image_to_string(img, config="--psm 6") + "\n"

    return text

#Extract year
def extract_year(text):
    match = re.search(r'\b(20\d{2})\b', text)
    if match:
        return int(match.group(1))
    else:
        raise ValueError("Year not found in PDF")


def convert_date(date_str, year):
    return datetime.strptime(f"{date_str} {year}", "%b %d %Y")


def parse_transactions(text, year):
    lines = text.split("\n")
    data = []

    pattern = r'([A-Za-z]{3}\s+\d{1,2})\s+[A-Za-z]{3}\s+\d{1,2}\s+(.*?)\s+(-?\$?[\d,]+\.\d{2})'

    for line in lines:
        match = re.search(pattern, line)
        if match:
            txn_date = convert_date(match.group(1), year)
            description = match.group(2).strip()

            amount_str = match.group(3).replace("$", "").replace(",", "")
            amount = float(amount_str)

            data.append([txn_date, description, amount])

    return pd.DataFrame(data, columns=[
        "Transaction Date", "Description", "Amount"
    ])


def process_multiple_pdfs(pdf_folder):
    all_data = []

    for file in os.listdir(pdf_folder):
        if file.endswith(".pdf"):
            pdf_path = os.path.join(pdf_folder, file)
            print(f"\nProcessing: {file}")

            text = extract_text(pdf_path)

            print("Characters extracted:", len(text))
            print("Sample text:")
            print(text[:300])   # 👈 important debug

            try:
                year = extract_year(text)
                print(f"Year: {year}")
            except:
                print(f"Skipping {file}: Year not found")
                continue

            df = parse_transactions(text, year)

            if not df.empty:
                df["Source File"] = file
                all_data.append(df)

    if all_data:
        return pd.concat(all_data, ignore_index=True)
    else:
        return pd.DataFrame()


if __name__ == "__main__":
    pdf_folder = r"A:\Python\Automation"
    output_file = r"A:\Python\Automation\All_Statements.xlsx"

    final_df = process_multiple_pdfs(pdf_folder)

    print(f"Total rows: {len(final_df)}")

    # Merge existing file if present
    if os.path.exists(output_file):
        existing_df = pd.read_excel(output_file)
        final_df = pd.concat([existing_df, final_df], ignore_index=True)

    # Ensure correct datetime
    final_df["Transaction Date"] = pd.to_datetime(final_df["Transaction Date"])

    # Sort
    final_df.sort_values(by="Transaction Date", inplace=True)

    # -------------------------
    # Debit / Credit (ONLY ONCE)
    # -------------------------
    final_df["Debit"] = final_df["Amount"].clip(upper=0).abs()
    final_df["Credit"] = final_df["Amount"].clip(lower=0)

    # Drop raw column AFTER calculations
    final_df.drop(columns=["Amount"], inplace=True)

    # Clean zeros
    final_df["Debit"] = final_df["Debit"].replace(0, "")
    final_df["Credit"] = final_df["Credit"].replace(0, "")

    # Final column order
    final_df = final_df[[
        "Transaction Date",
        "Description",
        "Debit",
        "Credit",
        "Source File"
    ]]

    # Write to Excel
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        final_df.to_excel(writer, index=False)

        worksheet = writer.sheets["Sheet1"]

    for cell in worksheet["A"]:
        cell.number_format = "MM-DD-YYYY"

print("All PDFs combined into one Excel file.")