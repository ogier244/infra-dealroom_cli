# infra-dealroom CLI

A local CLI tool for analysing infrastructure and energy project documents and compiling the results into a PDF and Word report. Drop in your project files, run the tool, get a structured investment analysis report — no cloud infrastructure required.

---

## What it does

1. **Questionnaire** — enter project details (name, type, country, funding, capacity, etc.)
2. **Document ingestion** — processes PDFs, DOCX, PPTX, and XLSX files from your project folder into a local vector database (SQLite)
3. **Financial extraction** — reads a financial model XLSX and extracts 10-year revenue, EBITDA, net income, and cash flow figures using OpenAI
4. **AI analysis** — runs structured queries across your documents to produce a project summary, technology description, development status, and key highlights
5. **Report generation** — compiles everything into a formatted `project_report.pdf` and `project_report.docx`

All data is stored locally in the project folder (SQLite + JSON). The only external dependency is the OpenAI API, for which you provide your own key.

---

## Requirements

- Python 3.10+
- [Tesseract OCR](https://github.com/tesseract-ocr/tesseract) installed on your system
- An OpenAI API key

---

## Setup

```bash
git clone https://github.com/ogier244/infra-dealroom_cli.git
cd infra-dealroom_cli

python -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate

pip install -r requirements.txt
```

On first run, the tool will download the required NLTK data and sentence-transformer model automatically.

---

## Usage

```bash
python main.py
```

The CLI will walk you through the process step by step:

1. Enter your project details and OpenAI API key when prompted
2. A folder is created at `Projects/<project-name>/` — copy all relevant files there
3. Type `y` when your files are in place
4. Select your financial model XLSX from the list (or skip)
5. Confirm to run the AI analysis
6. Confirm to generate the reports

---

## Output

Everything is saved in `Projects/<project-name>/`:

| File | Contents |
|---|---|
| `project.db` | SQLite database (project info, document chunks, embeddings) |
| `project_info.json` | Project metadata |
| `financials.json` | Extracted financial metrics |
| `analysis_results.json` | AI analysis output |
| `project_report.pdf` | Final PDF report |
| `project_report.docx` | Final Word report |

---

## Supported file types

PDF, DOCX, PPTX, XLSX — including scanned PDFs via OCR.

---

## Notes

- The tool never exits on a single error. If something fails (e.g. a document can't be parsed, the financial model isn't found), it prompts you to retry or skip and continues.
- You can re-run `main.py` at any time to regenerate reports from already-processed data.
- Embeddings use `sentence-transformers/all-MiniLM-L6-v2` and run fully locally.
