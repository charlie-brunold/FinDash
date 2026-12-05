# FinDash Prototype 3: Financial Assistant

Ask questions about Harbor Toolworks' financials in plain English. Every answer comes only from
`FinDash Integrated Demo.xlsx` and cites the exact cell behind each claim, e.g. `[Income Statement!I6]`.
When sources disagree it shows both values. When the workbook has no answer, it says so.

## Run it

```sh
python3 -m venv ~/.venvs/findash            # once
source ~/.venvs/findash/bin/activate
cd /path/to/FinDash/Prototype3
python -m pip install -r requirements.txt   # once
cp .env.example .env                        # once, then paste your free key from https://console.groq.com/keys
streamlit run app.py
```

Without a key the app still runs and shows the evidence it found, without a written answer.

Score it on the test questions:

```sh
python evaluate.py
```

## How it answers a question

| Step | What happens | Class concept |
|---|---|---|
| 1. Load | Reads the Income Statement, Management Summary and Management Notes tabs into "fact cards" (value, period, line item, `sheet!cell`). Cleans `$1,245,000.00`, `($1,240.00)`, `N/A` and `—` with regex, and maps names like "Net Sales" and "Total Revenue" to one standard item. | Text cleaning, regex (Week 2) |
| 2. Read the question | Regex finds the period (`Q2 2025`, `2Q25`, `second quarter of 2025` → `2025-Q2`) and line item. Keyword rules choose the type: number, change, why, general, forecast or blocked. | Normalization, entity extraction (Weeks 2, 10) |
| 3. Find evidence | Looks up the matching fact cards in both sheets. For "why" questions it searches the commentary by meaning (`all-MiniLM-L6-v2` embeddings) and keywords (TF-IDF). | Embeddings, vector search, TF-IDF (Weeks 5, 6, 10) |
| 4. Do the math | Python computes changes, percent changes, yearly totals and gaps between sources, using Prototype 2's $1.00 tolerance. | |
| 5. Write the answer | Sends only the evidence to `openai/gpt-oss-120b` on Groq. The prompt requires: answer only from the evidence, cite every claim, show both values when sources disagree, and give a fixed reply when evidence is missing. | Prompt engineering, RAG (Weeks 12, 13) |
| 6. Check the answer | Python confirms every cited cell and every number in the answer appears in the evidence. If not, the answer gets a warning. | LLM safety (Week 12) |
| Guardrails | Prompt-injection attempts and forecast requests are answered by fixed rules without calling the model. | LLM safety (Week 12) |
| Feedback | 👍/👎 on each answer is saved to `feedback.csv`. | Human in the loop (Week 13) |
| Evaluation | `evaluate.py` scores answer accuracy, citation recall, correct declines, invalid citations and speed on `test_questions.csv`. | Evaluation metrics (Week 3) |

## Files

- `app.py` is the Streamlit page.
- `assistant.py` contains steps 1–6.
- `evaluate.py` and `test_questions.csv` are the test set and scorer. Four questions come from the workbook's Answer Key.
- `.env` holds your Groq key and is never committed.

## Not built yet

- A zero-shot question classifier to replace the keyword rules
- The supporting tabs (Revenue Detail, AR Aging, Debt Schedule…)
- Summarization
- Uploading other workbooks
- Linking to Prototype 2's issue list
