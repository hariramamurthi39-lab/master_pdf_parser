from PyPDF2 import PdfReader
import pandas as pd
import re

def extract_text(pdf_path):
    reader = PdfReader(pdf_path)
    text = ""

    for page in reader.pages:
        page_text = page.extract_text()
        if page_text:
            text += page_text + "\n"

    return text


def parse_transactions(text):
    lines = text.split("\n")
    transactions = []

    # Example pattern:
    # 01/12/2024 Amazon Purchase -50.25
    pattern = r'([A-Za-z]{3}\s+\d{1,2})\s+([A-Za-z]{3}\s+\d{1,2})\s+(.*?)\s+(-?)\s*\$([\d,]+\.\d{2})'

    for line in lines:
        match = re.search(pattern, line)
        if match:
            transaction_date = match.group(1)
            post_date = match.group(2)
            description = match.group(3).strip()
            sign = -1 if match.group(4) == '-' else 1
            amount = sign * float(match.group(5).replace(",", ""))

            transactions.append([transaction_date, post_date, description, amount])

    return pd.DataFrame(transactions, columns=["Transaction Date", "Post Date", "Description", "Amount"])


def save_to_excel(df, output_file):
    df.to_excel(output_file, index=False)


if __name__ == "__main__":
    pdf_file = r"A:\Python\Automation\March bank statement.pdf"
    excel_file = r"A:\Python\Automation\April_Statements.xlsx"

    text = extract_text(pdf_file)
    df = parse_transactions(text)

    save_to_excel(df, excel_file)

    print("Clean Excel file created.")