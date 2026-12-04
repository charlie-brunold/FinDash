from os import getenv
from pathlib import Path

import pandas as pd
from openai import OpenAI


def create_client():
    key_file = Path(__file__).with_name(".env")
    api_key = getenv("OPENAI_API_KEY") or key_file.read_text().removeprefix("OPENAI_API_KEY=").strip()
    return OpenAI(api_key=api_key)


def get_completion(client, prompt):
    response = client.chat.completions.create(
        model="gpt-4.1-mini",
        messages=[{"role": "user", "content": prompt}],
        temperature=0,
    )
    return response.choices[0].message.content.strip()


def run_mvp(client):
    workbook = Path(__file__).with_name("Harbor_Toolworks_Prototype_1_Excel_Demo.xlsx")
    sheets = pd.read_excel(workbook, sheet_name=["Income Statement", "Management Summary"])
    income_statement = sheets["Income Statement"]
    management_summary = sheets["Management Summary"]
    years = income_statement.columns[2:]

    income_labels = ", ".join(income_statement["Line item"].unique())
    label_map = {}
    # ask for one standard name for each distinct label in the summary
    for label in management_summary["Line item"].unique():
        prompt = f"""Match the Management Summary label to one Income Statement label.
Choose from {income_labels}.
Sales revenue maps to Net Sales.
Cost of goods sold maps to Cost of Sales.
Return only the exact Income Statement label.

Management Summary label: {label}"""
        label_map[label] = get_completion(client, prompt)
    management_summary["Standard line item"] = management_summary["Line item"].map(label_map)

    blanks = []
    # check every year for each income statement line item
    for index, row in income_statement.iterrows():
        for year in years:
            if pd.isna(row[year]):
                blanks.append(f"{year} {row['Quarter']} {row['Line item']}  Income Statement row {index + 2}")

    differences = []
    labels_to_review = []
    # match each summary row by quarter and standard line item before comparing amounts
    for index, row in management_summary.iterrows():
        label = row["Standard line item"]
        match = income_statement[
            (income_statement["Quarter"] == row["Quarter"])
            & (income_statement["Line item"] == label)
        ]
        if match.empty:
            labels_to_review.append(row["Line item"])
            continue

        statement_row = match.iloc[0]
        # compare amounts for the same year when both sheets have a value
        for year in years:
            summary_amount = row[year]
            statement_amount = statement_row[year]
            if pd.isna(summary_amount) or pd.isna(statement_amount):
                continue
            if summary_amount != statement_amount:
                differences.append((
                    f"{year} {row['Quarter']} {label}",
                    f"Income Statement row {statement_row.name + 2}  ${statement_amount:,.2f}",
                    f"Management Summary row {index + 2}  ${summary_amount:,.2f}",
                ))

    return label_map, blanks, differences, labels_to_review


if __name__ == "__main__":
    label_map, blanks, differences, labels_to_review = run_mvp(create_client())
    mappings = pd.Series(label_map).rename_axis("Line item").reset_index(name="Standard line item")
    print(mappings.to_string(index=False))

    print("\nBlank Income Statement amounts")
    for blank in blanks:
        print(blank)

    print("\nDifferences between sheets")
    for label in labels_to_review:
        print(f"Review the Management Summary label {label}.")
    for line_item, statement, summary in differences:
        print(line_item)
        print(f"  {statement}")
        print(f"  {summary}")
