# FinDash Prototype 2 — Discrepancy Detection

Streamlit version of the uploaded `FinDash_Diligence_Prototype_2 (1).ipynb`. It checks quarterly income statements for missing data and conflicting figures, cites original cells or CSV lines, and drafts a client follow-up. The audit functions, original comments, and course demo references are in `diligence.py`. The comments that explain inputs and exports appear beside those controls in `app.py`.

## Run the dashboard

From the folder containing `Prototype2` and `FinDash Integrated Demo.xlsx`, run these commands with Python 3.10 or newer:

```sh
python -m pip install -r Prototype2/requirements.txt
python -m streamlit run Prototype2/app.py
```

The dashboard opens with **Notebook demo**, which generates the workbook from the notebook and finds five issues across 28 quarters. Select **Shared demo workbook** and click **Run audit** to see the seven issues in the team workbook. Both demos include the **2025-Q2 revenue conflict**. Select it to show the $1,245,000 and $1,254,000 figures with both Excel cell references.

## Use your own data

Choose **Upload files**, then select one or more XLSX or CSV files. For Excel, include an **Income Statement** sheet and optionally a **Management Summary** sheet. Use one of these layouts:

- `period,line_item,amount` with periods like `2025-Q2` in CSV or XLSX
- `Quarter,Line item,2019,2020,…` in XLSX with quarters like `Q2` in the first column

Use quarterly figures for one company and comparable USD amounts. Blank date fields use the first and last recognized quarters. Enter a date bound to check for quarters the client never delivered. Open **Specific quarters** to check a comma-separated list of quarters. The default conflict tolerance is $1.

## Client follow-up

The app prepares a local draft after each audit. **Generate with OpenAI** uses the Class 11 Chat Completions pattern to word the questions. Enter a key in the password field or set `OPENAI_API_KEY` in your environment. The app adds exact amounts and source references locally.

## Team repository

Copy the four files in this folder into the team's existing `Prototype2` directory. The app finds the shared `FinDash Integrated Demo.xlsx` in the repository root. Keep the notebook there alongside the app. The **Coverage** tab exports `source_rows.csv` for the Evidence Q&A notebook.
