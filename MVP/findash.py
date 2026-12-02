import argparse
import os
from pathlib import Path

import pandas as pd


# keep the demo to two line items and two fiscal years
STANDARD_LABELS = ("Revenue", "Cost of revenue")
FISCAL_YEARS = (2024, 2025)
SOURCE_COLUMNS = ("source_label", "fiscal_year", "amount_usd", "source_ref")
SAMPLE_CSV = Path(__file__).resolve().with_name("findash_sample.csv")

# use the approved sample labels for a run without an api key
SAMPLE_LABELS = {
    "Total sales": "Revenue",
    "Sales revenue": "Revenue",
    "Cost of sales": "Cost of revenue",
}


def read_source_rows(csv_path):
    # class 3 demo cell 9 reads a csv with pandas
    rows = pd.read_csv(
        csv_path,
        dtype={"source_label": str, "fiscal_year": int, "amount_usd": "Int64", "source_ref": str},
        keep_default_na=False,
        na_values={"amount_usd": [""]},
    )
    missing_columns = [column for column in SOURCE_COLUMNS if column not in rows]
    if missing_columns:
        raise ValueError(f"Add the missing CSV columns {', '.join(missing_columns)}.")
    if not rows["fiscal_year"].isin(FISCAL_YEARS).all():
        years = " or ".join(str(year) for year in FISCAL_YEARS)
        raise ValueError(f"Use {years} for each fiscal year.")
    for column in ("source_label", "source_ref"):
        if (rows[column].str.strip() == "").any():
            raise ValueError(f"Fill in {column} on each CSV row.")
    return rows[list(SOURCE_COLUMNS)].copy()


def suggest_label(client, model, source_label):
    # class 11 demo cells 9 and 21 show the api call and prompt examples
    # cells 63 and 65 show fixed replies and a reply for unknown input
    prompt = f"""Classify the annual income statement label between triple backticks.
Reply with Revenue, Cost of revenue, or Review.
If the label is unclear or outside these two line items, reply with Review.

Net sales maps to Revenue.
Cost of goods sold maps to Cost of revenue.

```{source_label}```"""
    response = client.chat.completions.create(
        model=model,
        messages=[{"role": "user", "content": prompt}],
    )
    suggestion = (response.choices[0].message.content or "").strip()
    if suggestion in STANDARD_LABELS:
        return suggestion
    return "Review"


def approve_label(rows, source_label, suggestion):
    # show the source rows before the analyst approves the label
    source_rows = rows[rows["source_label"] == source_label]
    print(f"\nSource label  {source_label}")
    print(source_rows[["fiscal_year", "amount_usd", "source_ref"]].to_string(index=False))
    print(f"Suggested label  {suggestion}")

    options = {"1": "Revenue", "2": "Cost of revenue"}
    can_accept = suggestion in STANDARD_LABELS
    if can_accept:
        print("Press Enter to accept the suggestion.")
    while True:
        choice = input("Enter 1 for Revenue or 2 for Cost of revenue. ").strip()
        if choice == "" and can_accept:
            return suggestion
        if choice in options:
            return options[choice]


def get_live_labels(rows, model):
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key:
        raise ValueError("Set OPENAI_API_KEY to use the live model.")
    try:
        from openai import OpenAI, OpenAIError
    except ImportError as error:
        raise ValueError("Install the openai package to use the live model.") from error

    # class 11 demo cell 6 creates one client for the api calls
    client = OpenAI(api_key=api_key)
    approved_labels = {}
    print("Live label review. Press Ctrl+C to stop the review.")
    for source_label in rows["source_label"].unique():
        try:
            suggestion = suggest_label(client, model, source_label)
        except OpenAIError as error:
            raise ValueError("The API request failed. Check the model ID and API access.") from error
        approved_labels[source_label] = approve_label(rows, source_label, suggestion)
    return approved_labels


def find_issues(rows):
    issues = []
    for label in STANDARD_LABELS:
        for year in FISCAL_YEARS:
            # class 3 demo cell 14 selects rows by a column value
            matching_rows = rows[(rows["standard_label"] == label) & (rows["fiscal_year"] == year)]

            # class 9 demo cell 19 checks for missing values
            present_rows = matching_rows[~pd.isna(matching_rows["amount_usd"])]
            if present_rows.empty:
                issue = "Missing amount"
                evidence = ", ".join(matching_rows["source_ref"]) or "No source row"
            elif len(present_rows["amount_usd"].unique()) > 1:
                # class 3 demo cell 89 finds the distinct values in a column
                issue = "Conflict"
                evidence = ", ".join(
                    f'{row["amount_usd"]:,} USD at {row["source_ref"]}'
                    for _, row in present_rows.iterrows()
                )
            else:
                continue
            issues.append((issue, label, year, evidence))
    return pd.DataFrame(issues, columns=["issue", "standard_label", "fiscal_year", "evidence"])


def main():
    parser = argparse.ArgumentParser(description="Check sample income statement figures.")
    parser.add_argument("csv_path", type=Path, nargs="?", default=SAMPLE_CSV,
                        help="Path to the CSV. The default is findash_sample.csv.")
    parser.add_argument("--model", help="Use this Chat Completions model for live label suggestions.")
    args = parser.parse_args()

    try:
        rows = read_source_rows(args.csv_path)
        if args.model is None:
            print("Sample mode uses approved sample labels.")
            approved_labels = SAMPLE_LABELS
        else:
            approved_labels = get_live_labels(rows, args.model)

        # class 3 demo cell 43 maps source labels with a dictionary
        rows["standard_label"] = rows["source_label"].map(approved_labels)
        unmapped = rows[pd.isna(rows["standard_label"])]["source_label"].unique()
        if len(unmapped) > 0:
            raise ValueError(f"Use --model to review the source labels {', '.join(unmapped)}.")
    except (OSError, ValueError, TypeError) as error:
        parser.exit(1, f"{error}\n")
    except (EOFError, KeyboardInterrupt):
        parser.exit(1, "\nThe label review stopped.\n")

    print("\nStandardized rows")
    print(rows[["source_label", "standard_label", "fiscal_year", "amount_usd", "source_ref"]]
          .to_string(index=False))

    print("\nIssue report")
    issues = find_issues(rows)
    if issues.empty:
        print("The check found zero issues.")
    else:
        print(issues.to_string(index=False))


if __name__ == "__main__":
    main()
