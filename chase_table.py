import pdfplumber
import pandas as pd

def extract_data(pdf_path):
    all_tables = []
    text = ""

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()

            if tables:
                for table in tables:
                    df = pd.DataFrame(table)
                    all_tables.append(df)

            text += (page.extract_text() or "") + "\n"

    return all_tables, text


def save_tables_to_excel(tables, output_file):
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        for i, table in enumerate(tables):
            table.to_excel(writer, sheet_name=f"Table_{i+1}", index=False)


def save_text_to_excel(df, output_file):
    df.to_excel(output_file, index=False)


if __name__ == "__main__":
    pdf_path = r"A:\Python\Automation\March bank statement.pdf"
    output_file = r"A:\Python\Automation\April_Statements.xlsx"

    tables, text = extract_data(pdf_path)

    if tables:
        print("Tables found → using structured extraction")
        save_tables_to_excel(tables, output_file)

    else:
        print("No tables → fallback to text parsing")

        # ⚠️ make sure you already have this function
        year = 2024  # or call your extract_year(text)
        df = parse_transactions(text, year)

        if not df.empty:
            save_text_to_excel(df, output_file)
            print(f"Saved parsed transactions to {output_file}")
        else:
            print("No transactions found in text.")