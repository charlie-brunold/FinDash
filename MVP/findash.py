from os import getenv
from pathlib import Path

import pandas as pd
from openai import OpenAI


# read the shared workbook into two dataframes
workbook = Path(__file__).with_name("Harbor_Toolworks_Prototype_1_Excel_Demo.xlsx")
sheets = pd.read_excel(workbook, sheet_name=["Income Statement", "Management Summary"])
income_statement = sheets["Income Statement"]
management_summary = sheets["Management Summary"]
years = income_statement.columns[2:]

# class 11 demo cells 9 and 21 show the api call and few shot examples
key_file = Path(__file__).with_name(".env")
api_key = getenv("OPENAI_API_KEY") or key_file.read_text().removeprefix("OPENAI_API_KEY=").strip()
client = OpenAI(api_key=api_key)
income_labels = ", ".join(income_statement["Line item"].unique())
label_map = {}
for label in management_summary["Line item"].unique():
    prompt = f"""Match the Management Summary label to one Income Statement label.
Choose from {income_labels}.
Sales revenue maps to Net Sales.
Cost of goods sold maps to Cost of Sales.
Return only the exact Income Statement label.

Management Summary label: {label}"""
    response = client.chat.completions.create(
        model="gpt-4.1-mini",
        messages=[{"role": "user", "content": prompt}],
        temperature=0,
    )
    label_map[label] = response.choices[0].message.content.strip()

# class 3 demo cell 43 maps labels with a dictionary
management_summary["Standard line item"] = management_summary["Line item"].map(label_map)
print(management_summary[["Line item", "Standard line item"]].to_string(index=False))

# class 9 demo cell 19 checks for blank values
print("\nBlank Income Statement amounts")
for index, row in income_statement.iterrows():
    for year in years:
        if pd.isna(row[year]):
            print(f"{year} {row['Quarter']} {row['Line item']}  Income Statement row {index + 2}")

# class 3 demo cell 14 selects the corresponding rows
print("\nDifferences between sheets")
for index, row in management_summary.iterrows():
    label = row["Standard line item"]
    match = income_statement[
        (income_statement["Quarter"] == row["Quarter"])
        & (income_statement["Line item"] == label)
    ]
    if match.empty:
        print(f"Review the Management Summary label {row['Line item']}.")
        continue

    statement_row = match.iloc[0]
    for year in years:
        summary_amount = row[year]
        statement_amount = statement_row[year]
        if pd.isna(summary_amount) or pd.isna(statement_amount):
            continue
        if summary_amount != statement_amount:
            print(f"{year} {row['Quarter']} {label}")
            print(f"  Income Statement row {statement_row.name + 2}  ${statement_amount:,.2f}")
            print(f"  Management Summary row {index + 2}  ${summary_amount:,.2f}")
