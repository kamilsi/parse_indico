# Project Goal: useR! 2026 Abstracts Export

The goal of this project is to export the **useR! 2026** conference abstracts from the contributions list at https://events.digital-research.academy/event/109/contributions/ into a tabular/database format.

Using this structured export, the project will then generate InDesign-friendly outputs (such as a DOCX file or XML) to compile the final conference book.

## Target Architecture
1. **Extraction**: Fetch data from the Indico JSON Export API.
2. **Storage**: Save parsed abstracts, authors, sessions, and metadata into a relational DB (DuckDB/SQLite) and tabular formats (CSV/XLSX).
3. **Compilation**: Convert the structured data into styled InDesign-compatible documents (DOCX/Markdown).
