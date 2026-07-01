# RBA VAP Audit — Dual PDF to Excel Mapper

A desktop GUI tool that automates the extraction of RBA VAP audit data from two PDF sources and maps the results into a structured Excel output.

---

## What It Does

RBA VAP audits produce two separate PDF reports:

| PDF | Contains |
|-----|----------|
| **Audit Report PDF** | Finding ratings, conclusions, data points per VAP question |
| **Summary/Graph PDF** | Graph values, VAP-Info fields, audit history, working hours benchmarks |

This tool reads both PDFs, merges the data, and writes it into a keyed Excel template — eliminating manual copy-paste across hundreds of fields.

---

## Features

- Extracts all VAP-A through VAP-E question ratings, conclusions, and data points
- Parses VAP-Info fields (1.x through 19.x)
- Extracts audit history (up to 8 entries), normalized to `yyyy-mm-dd`
- Reads graph benchmark values (facility score, country avg, industry avg)
- Supports an Excel template with a key-to-row mapping scheme
- Falls back to a standalone Excel output when no template is provided
- Generates a QA text report per run
- Word-level PDF artifact correction via `wordninja`
- Dark-mode GUI built with `customtkinter`

---

## Installation

```bash
pip install -r requirements.txt
```

### Dependencies

| Package | Purpose |
|---------|---------|
| `pdfplumber` | Table and text extraction from Audit Report PDF |
| `pymupdf` | Text extraction from Summary/Graph PDF |
| `openpyxl` | Excel read/write |
| `customtkinter` | GUI framework |
| `wordninja` | Merged-word artifact correction in PDF text |

---

## Usage

```bash
python src/rba_vap_mapper.py
```

The GUI will open. Provide:

1. **Audit Report PDF** — the QS/audit management system export with findings
2. **Summary/Graph PDF** — the RBA-format report with graph data and VAP-Info
3. **Excel Template** *(optional)* — a pre-structured `.xlsx` with keys in column A
4. **Output folder** and **filename**

Click **Extract & Generate Excel**.

---

## Excel Template Format

The tool expects column A to contain numeric keys (e.g. `10`, `29`, `640`) and writes extracted values into **column H** of the matching row.

If no template is provided, a standalone Excel is generated with `Key` and `Answer` columns.

Key ranges:

| Range | Content |
|-------|---------|
| `0–18` | Header / conformance summary |
| `19–34` | Audit & facility information |
| `35–42` | Score percentages and comparison |
| `43–87` | Section scores (A–E) |
| `88–127` | Audit history (8 entries × 5 fields) |
| `128–131` | Working hours benchmarks |
| `135–596` | NC finding ratings + conclusions |
| `640–1102` | Detailed findings (rating, conclusion, data points) |
| `1608+` | VAP-Info detail fields |

---

## Configuration

One constant in `src/rba_vap_mapper.py` may need adjustment:

```python
# Text that appears as a watermark/footer in your audit PDF exports.
# Used as a hard-stop when parsing conclusions and data points.
PDF_WATERMARK_MARKER = 'Created with Amazon'
```

Change this to match whatever footer text your audit management system produces.

---

## Sample Files

The `sample_input/` and `sample_output/` directories contain README files describing the expected format. Actual audit PDFs and Excel outputs are excluded from this repository — they contain facility-specific audit data.

---

## Project Structure

```
rba-vap-mapper/
├── README.md
├── LICENSE
├── requirements.txt
├── .gitignore
├── src/
│   └── rba_vap_mapper.py       # main application
├── sample_input/
│   └── README.md               # describes expected PDF inputs
├── sample_output/
│   └── README.md               # describes output format
└── screenshots/
    └── README.md
```

---

## Notes

- The tool does not submit data anywhere — fully local/offline processing
- RBA protocol version assumed: **8.0 / 8.0.2**
- Audit history is sorted chronologically; the 8 most recent entries are written
- The blocked key range `1103–1607` is intentionally skipped during template writes

---

## License

MIT — see [LICENSE](LICENSE).
