# FinDash

FinDash checks deal financials before diligence starts. Analysts upload an Excel workbook and an optional pitch deck. FinDash standardizes accounts, flags gaps, conflicts and questionable EBITDA add-backs, tests seller claims against the numbers, and uses AI to answer questions with links to the source cell or page.

**Team 1, TAC 459, USC, Fall 2026:** Shrey Chaudhary, Charlie Merkel, Senya Wong, Charlie Brunold, Amanda Cheng, Calvin Zhang and Elizabeth Adebayo

| | |
|---|---|
| Live website (desktop and mobile) | https://findashprod-production.up.railway.app/deals |
| Final video | https://drive.google.com/file/d/1zx5k2BHbJXSGGB7P6xt6ncsj-uD0Uq9n/view |
| Final presentation (PDF) | https://drive.google.com/file/d/1gubGtqWM3RVRdMVWGspb-QdKMZVj4s_v/view?usp=sharing |
| Product roadmap (PDF) | https://drive.google.com/file/d/150MtMq05pxrGtuxRgdBRNEBTPLqgWezy/view?usp=sharing |

<img src="docs/findash-qr.png" alt="QR code for the FinDash mobile website" width="150">

*Scan to open FinDash on your phone.*

## Final product

**Source code:** [`Production/`](Production/)

The **Deal workspace** (`/deals`) reviews an acquisition target. Create a deal with an Excel workbook and an optional pitch deck (CIM) as a PDF, or select **Load demo deal**. Each deal has eight tabs:

| Tab | What it does |
|---|---|
| Upload | Classifies each sheet by statement type |
| Standardized | Maps rows to a standard template; mappings below 80% confidence need approval |
| Health Check | Flags missing values, totals that don't tie out and year-over-year swings above 20% |
| Add-backs | Reviews EBITDA adjustments and computes adjusted EBITDA |
| Pitch vs Reality | Checks pitch deck claims against the workbook |
| Deal Insights | Answers questions and draws charts with source links |
| Outputs | Drafts client questions and a memo (Markdown or PDF) |
| Audit | Logs every upload, mapping, approval, edit and model call |

**Quarterly review** (`/`) carries the Prototype 2 and 3 workflow forward for quarterly Excel or CSV statements.

### Desktop

| | | |
|---|---|---|
| ![Deals list](docs/screenshots/desktop-1-deals.png) | ![Standardized tab](docs/screenshots/desktop-2-standardized.jpg) | ![Health Check tab](docs/screenshots/desktop-3-health-check.jpg) |
| Deals | Standardized | Health Check |
| ![Pitch vs Reality tab](docs/screenshots/desktop-4-pitch-vs-reality.jpg) | ![Deal Insights tab](docs/screenshots/desktop-5-deal-insights.jpg) | |
| Pitch vs Reality | Deal Insights | |

### Mobile

| | | | | |
|---|---|---|---|---|
| ![Deals list on mobile](docs/screenshots/mobile-1-deals.png) | ![Standardized tab on mobile](docs/screenshots/mobile-2-standardized.png) | ![Health Check tab on mobile](docs/screenshots/mobile-3-health-check.png) | ![Deal Insights tab on mobile](docs/screenshots/mobile-4-deal-insights.png) | ![Audit tab on mobile](docs/screenshots/mobile-5-audit.png) |
| Deals | Standardized | Health Check | Deal Insights | Audit |

## Technical documentation

| Layer | Technology |
|---|---|
| Frontend | Flask Jinja templates with plain CSS and JavaScript, responsive for mobile |
| Backend | Python, Flask, Gunicorn, pandas, openpyxl, pypdf, scikit-learn |
| Database | SQLite (`instance/findash.db`): cells, PDF pages, mappings, flags, claims, memos and the audit log |
| APIs | OpenAI (GPT-5.2), Groq (gpt-oss-120b) |
| Deployment | Railway, with Gunicorn serving `main:app` |

### Architecture

**Data flow:** upload the workbook and pitch deck → classify sheets, map accounts, extract PDF claims → run financial checks and Pitch vs Reality → Deal Insights → follow-up questions and memo. Results are saved to the SQLite deal record.

### AI integration

| Model | Use |
|---|---|
| gpt-oss-120b (Groq) | Classifies sheets, suggests account mappings, labels add-backs, finds pitch deck claims, and writes questions and memos |
| GPT-5.2 (OpenAI) | Deal Insights: suggests what to verify or ask the seller, and picks chart metrics (2,500-token completion cap). Also drafts client questions in Quarterly review. |

Python does the checks and the math. Each model reply must be valid JSON. FinDash retries a bad reply once and then flags it for review. Without API keys, built-in rules do the model's jobs. Citations link to the original Excel cell or PDF page, and the audit log records each model call.

### Setup and running

Requires Python 3.10+. Set API keys as environment variables first, for example `export OPENAI_API_KEY=...`. Never commit keys.

```sh
git clone https://github.com/charlie-brunold/FinDash.git && cd FinDash
```

| App | Run | Keys |
|---|---|---|
| Production | `cd Production && pip install -r requirements.txt && python -m flask --app main run` | `OPENAI_API_KEY`, `GROQ_API_KEY` |
| MVP | `cd MVP && pip install -r requirements.txt && python app.py` | `OPENAI_API_KEY` |
| Prototype 1 | Open the notebook in Google Colab and run all cells | `OPENAI_API_KEY` |
| Prototype 2 | `pip install -r Prototype2/requirements.txt && streamlit run Prototype2/app.py` | `OPENAI_API_KEY` |
| Prototype 3 | `cd Prototype3 && pip install -r requirements.txt && streamlit run app.py` | `GROQ_API_KEY` |

## Original shared MVP

**Source code:** [`MVP/`](MVP/)

The whole team built the MVP. `gpt-4.1-mini` matches account names across the Income Statement and Management Summary sheets of the Harbor Toolworks workbook. Python then lists blank amounts and figures that conflict between the sheets, with row references. A Flask page with one **Run** button shows the results. On the sample workbook it finds 9 blank amounts and 2 conflicts, including the $9,000 gap in 2025 Q2 Net Sales.

![MVP results page](docs/screenshots/mvp.png)

## Three prototypes

| Prototype | What it does | Source code |
|---|---|---|
| **1. Financial Standardization** | Colab notebook. Maps statements to a 26-item standard schema with a four-layer cascade (exact match, TF-IDF, MiniLM embeddings, then `gpt-4.1-mini`). Produces comparison heatmaps and an analyst review queue. | [`Prototype1/`](Prototype1/) |
| **2. Discrepancy Detection** (chosen for production) | Streamlit dashboard. Flags missing quarters and conflicting figures with cell citations and drafts a client follow-up, with optional GPT-5.2 wording. | [`Prototype2/`](Prototype2/) |
| **3. Financial Assistant** | Streamlit chat. `gpt-oss-120b` on Groq answers questions from workbook evidence; Python verifies every cited cell and number. | [`Prototype3/`](Prototype3/) |

| Prototype 1 | Prototype 2 | Prototype 3 |
|---|---|---|
| ![Prototype 1 standardization report](docs/screenshots/prototype1.png) | ![Prototype 2 findings dashboard](docs/screenshots/prototype2.png) | ![Prototype 3 cited answer](docs/screenshots/prototype3.png) |

We built production on Prototype 2 because analysts could verify a flag and draft a client question in one place. Production adds Prototype 1's mapping and Prototype 3's cited answers.

## Product roadmap (Revision 3)

PDF version: [FinDash Product Roadmap](https://drive.google.com/file/d/150MtMq05pxrGtuxRgdBRNEBTPLqgWezy/view?usp=sharing)

### 1 Product Motivation and Context

FinDash helps deal teams start financial analysis sooner. Sellers send spreadsheets and PDFs with different account names, reporting periods and units. Before any analysis, an analyst must check that the figures are complete and agree. That work is still manual and costs hours of preparation and repeated client follow-ups. It is also harder to staff: banks expect up to two-thirds fewer junior analysts (McKinsey QuantumBlack, via Fortune, June 2026).

Data rooms such as Datasite and Intralinks store deal files. AI analysts such as Hebbia and Rogo answer questions about them. Few tools check whether the seller's data is complete and consistent first. FinDash does that check and turns its findings into a specific request list for the seller.

### 2 Target Users and Problems

The first customers are investment banks and private equity firms. The daily users are junior deal team members who reconcile a target's financials and answer questions about them. The first roadmap also targeted consultants; we narrowed the focus to deal teams. Four problems come first: missing periods, figures that conflict between sheets, EBITDA add-backs that may not be one-time, and pitch deck claims the workbook does not support.

An analyst creates a deal with the seller's Excel workbook and, optionally, the confidential information memorandum (CIM) as a PDF. FinDash classifies each sheet, maps rows to a standard template and runs its checks. The analyst approves unclear mappings, checks each flag against its source cell or PDF page and accepts or rejects each add-back. Then the analyst exports one question per open flag and a deal memo.

### 3 From MVP to Final Product

| Stage | What we built | What we learned |
|---|---|---|
| **Shared MVP** | A Flask page and command-line script. gpt-4.1-mini matches account names across two sheets of the Harbor Toolworks workbook. Python lists blank and conflicting figures with row references. | A model can match labels cheaply, but the checks must be deterministic. The MVP covered one workbook, not the batch of Excel and PDF files we planned. |
| **Prototype 1: Standardization** | A Colab notebook with a 26-item schema and a four-layer mapping cascade: exact match, TF-IDF, MiniLM embeddings, then gpt-4.1-mini. Adds unit and sign normalization, heatmaps and a review queue. | Cheap methods resolve most labels. On the demo workbook, 38 line items needed two model calls (about $0.004). Unusual layouts still need analyst review. |
| **Prototype 2: Discrepancy Detection (chosen)** | A Streamlit audit of quarterly statements. Flags missing quarters and conflicts above a $1 tolerance, cites source cells and drafts a client follow-up, with optional GPT-5.2 wording. | Found 7 issues across 28 expected quarters, including a $9,000 Q2 2025 revenue conflict. Analysts could verify a flag and draft a question in one place. |
| **Prototype 3: Financial Assistant** | A Streamlit chat. gpt-oss-120b on Groq answers from retrieved evidence. Python verifies every cited cell and number. An evaluation script scores accuracy and citations. | Cited answers earn trust only when code checks the citations. Retrieval adds cost, so Q&A should sit on top of verified data. |
| **Final product** | A Flask website on Railway with a Deal workspace and a Quarterly review page. | Builds on Prototype 2's audit and adds Prototype 1's mapping and Prototype 3's cited answers. |

**Changes from the first roadmap.** We chose discrepancy detection, as proposed. Three features are new: Pitch vs Reality, EBITDA add-back review and an audit log. One responsive website replaces the separate mobile app. Pricing moved from a firm subscription to token usage.

### 4 Final Product and Technical Design

Each deal has eight tabs: Upload, Standardized, Health Check, Add-backs, Pitch vs Reality, Deal Insights, Outputs and Audit. Quarterly review keeps the Prototype 2 and 3 flow for quarterly Excel or CSV files. Every number, flag and quote opens its original cell or PDF page.

The app uses Flask with Jinja templates, plain CSS and JavaScript, and a layout that works on phones; a QR code opens it on mobile. Python parses Excel with openpyxl and pandas and PDF text with pypdf. SQLite stores every cell with its source reference, plus mappings, flags, claims, memos and the audit log.

gpt-oss-120b on Groq classifies sheets, suggests mappings, labels add-backs, finds CIM claims and writes questions and memos. Each reply must match a JSON schema. A bad reply is retried once and then flagged for review. Without an API key, built-in rules do these jobs. GPT-5.2 powers Deal Insights with a 2,500-token completion cap: the model picks chart metrics, and FinDash plots the deal's own values.

Python computes every figure and runs every check. Mappings below 80% confidence wait for approval, and approved mappings carry over to later deals. Year-over-year swings above 20% are flagged. A CIM claim is discarded if its quote is not on its page. API keys stay on the server, and 41 automated tests cover the workflow.

### 5 Metrics and Success

**Results so far.** On the Harbor Toolworks workbook, FinDash flagged 7 findings across 28 expected quarters and traced the $9,000 revenue conflict to two source cells. The Bean & Barrel demo deal plants six issues across a workbook and CIM to test detection end to end.

**Pilot goals**, measured against a manual spreadsheet review on the same deals:

- 30% less preparation time from upload to analyst approval, and one fewer client follow-up round per deal.
- At least 90% of known gaps and conflicts caught, with false alerts tracked.
- Adoption: share of invited teams that approve a first deal. Engagement: share of flags reviewed. Retention: share of teams that use FinDash on their next deal.
- Business: retention of at least 95% with 100%+ net dollar retention; LTV/CAC of at least 3x, rising to 4–6x at scale.

### 6 Go-to-Market, Risks and Next Steps

FinDash charges by token usage, so revenue grows with each upload, check and answer and tracks our own model costs. A report uses about 1M tokens; inference costs about $4–$8 per report at current OpenAI rates.

| Phase | Timing | Customers | Price | Revenue / year |
|---|---|---|---|---|
| 1 Validate | Months 0–6 | Pilots with 5 banks and 10 PE firms; on-site engineers | $0.50 / 1K tokens (≈$500 per report) | $0.48M (960 reports) |
| 2 Launch | Months 6–18 | 10 banks (25% of offices) and 30 PE firms; first report free | $1.00 / 1K tokens (≈$1,000) | $11.5M (11,460 reports) |
| 3 Scale | Months 18–36 | 15 banks (50% of offices) and 60 PE firms | $2.00 / 1K tokens (≈$2,000) | $67.0M (33,480 reports) |

**Risks.** A wrong mapping can hide a real issue or raise a false one, so unclear mappings wait for approval and every flag shows its source. Model errors are contained because code computes every figure and checks every quote. Deal data is confidential: keys stay on the server, data is stored per deal and each pilot firm decides what the models may process. If a model API fails, built-in rules keep the checks running.

**Next steps.** Before pilots, add sign-in, role-based access, encryption at rest and persistent storage. Then expand to corporate development, private credit and FP&A, and to recurring monthly and quarterly reviews of acquired companies, borrowers and subsidiaries.
