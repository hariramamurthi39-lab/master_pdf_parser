import pdfplumber
import pandas as pd
import re

def extract_text(pdf_path):
    text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text += page.extract_text() + "\n"
    return text


def parse_transactions(text):
    # Example pattern (you MUST adjust for your bank format)
    pattern = r'(\d{2}/\d{2}/\d{4})\s+(.*?)\s+(-?\d+\.\d{2})'
    
    matches = re.findall(pattern, text)

    data = []
    for match in matches:
        date, description, amount = match
        data.append([date, description, amount])

    return pd.DataFrame(data, columns=["Date", "Description", "Amount"])


if __name__ == "__main__":
    pdf_path = r"A:\Python\Automation\March bank statement.pdf"
    output_file = r"A:\Python\Automation\April_Statements1.xlsx"

    text = extract_text(pdf_path)
    df = parse_transactions(text)

    df.to_excel(output_file, index=False)
    print("Parsed and saved to Excel")