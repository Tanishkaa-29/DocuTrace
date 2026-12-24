
# FontGhost – Invisible Changes Detector

## Project Description

FontGhost is a document integrity analysis application
that compares two digital documents and detects
visible and hidden differences.

## Technologies Used

- Python
- Streamlit
- PyMuPDF
- Python-docx
- Pandas
- ReportLab
- Unicode Analysis
- SequenceMatcher

## Features

1. PDF and DOCX Upload
2. Text Comparison
3. Invisible Unicode Detection
4. Lookalike Character Detection
5. DOCX Formatting Comparison
6. Metadata Comparison
7. SHA-256 File Integrity Check
8. PDF Report Generation

## Installation

Install dependencies:

pip install -r requirements.txt

## Run Application

streamlit run app.py

## Supported Documents

- PDF
- DOCX

## Project Goal

To identify hidden character-level and formatting-level
differences that may not be immediately visible
during ordinary document inspection.
