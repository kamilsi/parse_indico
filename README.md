# useR! 2026 Abstracts Export

This project extracts the abstracts of the **useR! 2026** conference from the raw Indico JSON export, automatically cleans raw HTML entities and Markdown formatting from the source text, and generates:
1. A clean, tabular CSV spreadsheet (`data/contributions.csv`) suitable for spreadsheets and InDesign Data Merge.
2. A styled Word document (`data/user2026_abstracts.docx`) with mapped paragraph styles for Adobe InDesign book compilation.

## Requirements

- Python 3.10+
- `uv` (Fast Python package manager)

All dependencies (`pandas`, `python-docx`) are declared inline in the script and will be managed automatically by `uv` when running.

## Running the Pipeline

To run the pipeline and generate the assets, run:

```bash
uv run build_assets.py
```

## Generated Outputs

- **`data/contributions.csv`**: A flat table of all 183 contributions with HTML entities (like `&nbsp;` and `&thinsp;`) and Markdown symbols stripped out. It concatenates author lists into a single string (e.g. `Author A (Affiliation A), Author B (Affiliation B)`) and separates key questionnaire responses into individual columns.
- **`data/user2026_abstracts.docx`**: A structured Word document containing all abstracts with inline formatting (bold/italics) preserved. It uses the following custom paragraph styles which can be mapped directly to InDesign templates:
  - `Book_Session`: The session name (e.g. Keynote, Tutorials).
  - `Book_Title`: Title of the abstract.
  - `Book_Authors`: List of authors (presenting speaker name is **bolded and underlined**).
  - `Book_Affiliations`: List of affiliations.
  - `Book_Body`: Main abstract description text.
  - `Book_SubHeader`: Section headers found inside the abstracts/descriptions (e.g., "Outline", "Biography").
  - `Book_List`: Bullet or numbered list items parsed from the abstract descriptions.
  - `Book_Prereqs`: Tutorial prerequisites and learning goals (if applicable).

