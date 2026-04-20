import re
import pandas as pd

line = "Mar 20 Mar 20 CAPITAL ONE MOBILE PYMT - $200.02"

pattern = r'([A-Za-z]{3}\s+\d{1,2})\s+([A-Za-z]{3}\s+\d{1,2})\s+(.*?)\s+(-?)\s*\$([\d,]+\.\d{2})'

match = re.search(pattern, line)

if match:
    transaction_date = match.group(1)
    post_date = match.group(2)
    description = match.group(3).strip()
    sign = -1 if match.group(4) == '-' else 1
    amount = sign * float(match.group(5).replace(",", ""))

    df = pd.DataFrame([[transaction_date, post_date, description, amount]],
                      columns=["Transaction Date", "Post Date", "Description", "Amount"])

    print(df)