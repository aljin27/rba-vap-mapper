"""
RBA VAP Audit Report - Dual PDF to Excel Mapper
==========================================================
Processes two PDF inputs:
  - Audit Report PDF  : conformance findings, question ratings, data points
  - Summary/Graph PDF : graph values, VAP-Info, audit history tables

Outputs a populated Excel file mapped to the RBA VAP template structure.

Usage:
    python rba_vap_mapper.py          # launches the GUI

Requirements: see requirements.txt
"""
__author__ = "ALJIN"
__version__ = "2.0.0"

import os
import re
import sys
import time
import logging
import threading
import traceback
from datetime import datetime
from pathlib import Path
try:
    import fitz  # PyMuPDF
    PYMUPDF_AVAILABLE = True
except ImportError:
    os.system(f"{sys.executable} -m pip install pymupdf")
    try:
        import fitz
        PYMUPDF_AVAILABLE = True
    except ImportError:
        PYMUPDF_AVAILABLE = False

try:
    import customtkinter as ctk
    from tkinter import filedialog, messagebox
    import tkinter as tk
except ImportError:
    os.system(f"{sys.executable} -m pip install customtkinter")
    import customtkinter as ctk
    from tkinter import filedialog, messagebox
    import tkinter as tk

try:
    import pdfplumber
except ImportError:
    os.system(f"{sys.executable} -m pip install pdfplumber")
    import pdfplumber

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill
except ImportError:
    os.system(f"{sys.executable} -m pip install openpyxl")
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill

try:
    import wordninja
    WORDNINJA_AVAILABLE = True
except ImportError:
    os.system(f"{sys.executable} -m pip install wordninja")
    try:
        import wordninja
        WORDNINJA_AVAILABLE = True
    except ImportError:
        WORDNINJA_AVAILABLE = False

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# ====================================================================
#  CONFIGURABLE CONSTANTS
# ====================================================================

# Text string that appears as a footer/watermark in audit PDFs generated
# by your audit management system. Used as a hard-stop truncation marker
# when parsing finding conclusions and data points.
# Change this to match whatever watermark text your system produces.
PDF_WATERMARK_MARKER = PDF_WATERMARK_MARKER

# ====================================================================
#  WORD SPLITTER UTILITY
# ====================================================================

PRESERVE_TERMS = [
    'Non-Conformance', 'NonConformance', 'QuickSuite', 'pdfplumber',
    'VAP', 'RBA', 'APSCA', 'OHS', 'HSE', 'EHS', 'ISO', 'OHSAS',
    'OSHA', 'ILO', 'UN', 'NGO', 'PPE', 'SOP', 'KPI', 'CAPA', 'CAP',
    'MNC', 'CSR', 'ESG', 'GRI', 'CDP',
    'occupationalhealth', 'healthsafety', 'workingconditions',
    'wagedocuments', 'employmentrecords', 'workinghours',
    'fireextinguisher', 'emergencyexit', 'firstaid',
    'hazardousmaterial', 'childlabor', 'forcedlabor',
    'discriminationharassment', 'freedomofassociation',
    'collectivebargaining',
]

_PLACEHOLDER_MAP = {}
for _i, _term in enumerate(PRESERVE_TERMS):
    _PLACEHOLDER_MAP[f'__PHOLD{_i}__'] = _term


def _protect_terms(text):
    for placeholder, term in _PLACEHOLDER_MAP.items():
        text = re.sub(re.escape(term), placeholder, text,
                      flags=re.IGNORECASE)
    return text


def _restore_terms(text):
    for placeholder, term in _PLACEHOLDER_MAP.items():
        text = text.replace(placeholder, term)
    return text


def smart_word_split(text):
    if not text or not isinstance(text, str):
        return text
    if not WORDNINJA_AVAILABLE:
        return text
    text = _protect_terms(text)
    chunks = re.split(r'([^a-zA-Z]+)', text)
    result = []
    for chunk in chunks:
        if (chunk.isalpha() and len(chunk) > 10
                and not chunk.startswith('__PHOLD')):
            was_upper = chunk[0].isupper()
            split = wordninja.split(chunk)
            avg_len = (
                sum(len(w) for w in split) / len(split) if split else 0
            )
            if len(split) > 1 and avg_len >= 3:
                joined = ' '.join(split)
                if was_upper and joined and joined[0].islower():
                    joined = joined[0].upper() + joined[1:]
                result.append(joined)
            else:
                result.append(chunk)
        else:
            result.append(chunk)
    text = ''.join(result)
    text = _restore_terms(text)
    text = re.sub(r' {2,}', ' ', text)
    return text.strip()


# ====================================================================
#  TEXT CLEANUP UTILITIES
# ====================================================================

def _strip_trailing_section_header(text):
    if not text:
        return text
    for _ in range(3):
        original = text
        text = re.sub(
            r'\s+[A-E]'
            r'(?:'
            r'\.M\.\d+(?:\.\d+)?'
            r'|'
            r'[.\s]?\d+(?:[.\s]\d+)*'
            r')?'
            r'\s*\)?'
            r'\s+[A-Z][A-Z\s&/]+$',
            '', text, flags=re.IGNORECASE
        ).strip()

        _QS_HEADINGS = (
            r'Conformance(?:\s+Results?)?(?:\s+Summary)?'
            r'|Facility\s+Inf(?:ormation)?'
            r'|Audit\s+Inf(?:ormation)?'
            r'|Audit\s+Score'
            r'|Compliance\s+Summary'
            r'|VAP\s*[-\s]?Inf(?:o|ormation)?(?:\s+Section)?'
            r'|Finding\s+Summary'
            r'|Non[-\s]?Conformance'
            r'|Working\s+Hours?'
            r'|Audit\s+History'
            r'|Section\s+Scores?'
            r'|Overall\s+Score'
            r'|DISCLAIMER'
        )
        text = re.sub(
            rf'[\s.]*\d+\.\d+[\s.]*(?:{_QS_HEADINGS})\S*'
            rf'(?:[\s]\S+){{0,8}}\s*$',
            '', text, flags=re.IGNORECASE
        ).strip()

        text = re.sub(r'[\s.]+1\.\d{1,2}\s*$', '', text).strip()

        text = re.sub(
            r'\s+Question\s*(?:#|No\.?|Number|Text|:)?\s*'
            r'(?:VAP-[A-E][\w.]*)?\s*$',
            '', text, flags=re.IGNORECASE
        ).strip()

        text = re.sub(
            r'\s+VAP-[A-E](?:\.M)?[\w.]+\s*$',
            '', text, flags=re.IGNORECASE
        ).strip()

        text = re.sub(
            r'\s*VAP[-\s]?Info\s*[\d.]+[a-z]?'
            r'(?:\s+\S+){0,8}\s*$',
            '', text, flags=re.IGNORECASE
        ).strip()

        text = re.sub(
            r'\s*[•\u2022]?\s*\|\s*(?:Management|Worker|Site)\s+'
            r'(?:Interview|Observation|Observation:).*$',
            '', text, flags=re.IGNORECASE | re.DOTALL
        ).strip()

        text = re.sub(r'\s*[•\u2022]\s*$', '', text).strip()

        if text == original:
            break
    return text


def post_process_key_1102(value: str) -> str:
    """Strip any 1.17 bleed from a data-point string."""
    if not value or not isinstance(value, str):
        return value
    value = re.sub(
        r'[\s.]*\b1\.17\b.*$', '',
        value, flags=re.IGNORECASE | re.DOTALL
    ).strip()
    sentences = re.split(r'(?<=[.!?])\s+', value)
    while sentences and re.match(
            r'^\s*1\.17\b', sentences[-1], re.IGNORECASE):
        sentences.pop()
    value = ' '.join(sentences).strip()
    value = re.sub(r'[,;:\s]+$', '', value).strip()
    return value


def clean_extracted_text(text):
    if not text or not isinstance(text, str):
        return text
    text = re.sub(r'([a-z])([A-Z])', r'\1 \2', text)
    text = re.sub(r'\.([A-Z])', r'. \1', text)
    text = re.sub(r',([A-Za-z])', r', \1', text)
    text = re.sub(r':([A-Za-z])', r': \1', text)
    text = re.sub(r';([A-Za-z])', r'; \1', text)
    text = re.sub(r'\s{2,}', ' ', text)
    text = smart_word_split(text)
    text = _strip_trailing_section_header(text)
    return text.strip()


def clean_percentage(value):
    if not value or not isinstance(value, str):
        return value
    cleaned = value.replace('%', '').strip()
    try:
        float(cleaned)
        return cleaned
    except ValueError:
        return value


def clean_data_point_text(text):
    if not text or not isinstance(text, str):
        return text
    text = re.sub(r'^[\s\-\*\u2022]+', '', text)
    text = re.sub(r'([a-z])([A-Z])', r'\1 \2', text)
    text = re.sub(r'([a-zA-Z])(\d)', r'\1 \2', text)
    text = re.sub(r'(\d)([a-zA-Z])', r'\1 \2', text)
    text = re.sub(r'\.([A-Z])', r'. \1', text)
    text = re.sub(r',([A-Za-z])', r', \1', text)
    text = re.sub(r':([A-Za-z])', r': \1', text)
    text = re.sub(re.escape(PDF_WATERMARK_MARKER) + r'.*$', '', text,
                  flags=re.IGNORECASE)
    text = re.sub(
        r'\b(?:Page|Pg\.?)\s*\d+\s*(?:of\s*\d+)?', '',
        text, flags=re.IGNORECASE
    )
    text = re.sub(r'\s{2,}', ' ', text)
    text = smart_word_split(text)
    text = _strip_trailing_section_header(text)
    return text.strip()


def safe_float(val):
    try:
        return float(str(val).strip())
    except (ValueError, TypeError):
        return 0.0


# ====================================================================
#  RBA PDF EXTRACTOR
# ====================================================================

class RBAPDFGraphExtractor:
    """Extracts chart/graph data AND VAP-Info from RBA PDF."""

    def __init__(self, pdf_path, progress_callback=None,
                 log_callback=None):
        self.pdf_path   = pdf_path
        self.full_text  = ""
        self.pages_text = []
        self.all_tables = []
        self.extracted  = {}
        self.progress_callback = progress_callback or (lambda p, m: None)
        self.log_callback      = log_callback      or (lambda m: None)

    def _log(self, msg):
        logger.info(msg)
        self.log_callback(msg)

    def _progress(self, pct, msg=""):
        self.progress_callback(pct, msg)

    # ----------------------------------------------------------------
    def extract_all(self):
        self._log("Reading RBA PDF for graph data + VAP-Info...")
        self._progress(5, "Reading RBA PDF...")
        with pdfplumber.open(self.pdf_path) as pdf:
            for i, page in enumerate(pdf.pages):
                text = page.extract_text() or ""
                self.pages_text.append(text)
                self.full_text += text + "\n\n"
                for t in page.extract_tables():
                    if t:
                        self.all_tables.append(t)
        self._log(
            f"RBA PDF: {len(self.pages_text)} pages, "
            f"{len(self.all_tables)} tables"
        )
        self._extract_audit_score_comparison()
        self._progress(7,  "Audit score comparison extracted")
        self._extract_working_hours()
        self._progress(9,  "Working hours extracted")
        self._extract_audit_history()
        self._progress(11, "Audit history extracted")
        self._extract_compliance_percentages()
        self._progress(12, "Compliance percentages extracted")
        self._extract_finding_summary()
        self._progress(13, "Finding summary extracted")
        self._extract_vap_info()
        self._progress(14, "VAP-Info extracted from RBA PDF")
        self._log(f"RBA PDF: {len(self.extracted)} total data points")
        return self.extracted

    # ----------------------------------------------------------------
    def _extract_audit_score_comparison(self):
        for table in self.all_tables:
            if not table or len(table) < 2:
                continue
            header = " ".join(str(c).lower() for c in table[0] if c)
            if 'facility' in header and (
                    'country' in header or 'industry' in header):
                for row in table:
                    vals = [str(v).strip() if v else '' for v in row]
                    nums = []
                    for v in vals:
                        try:
                            nums.append(float(v))
                        except ValueError:
                            continue
                    if len(nums) >= 4:
                        self.extracted['39'] = str(nums[0])
                        self.extracted['40'] = str(nums[1])
                        self.extracted['41'] = str(nums[2])
                        self.extracted['42'] = str(nums[3])
                        self._log(
                            f"Score comparison from table: "
                            f"F={nums[0]}, C={nums[1]}, "
                            f"I={nums[2]}, A={nums[3]}"
                        )
                        return
        block = re.search(
            r'Audit Score Comparison.*?'
            r'(?=Working Hours|Finding|Compliance Summary|$)',
            self.full_text, re.DOTALL | re.IGNORECASE,
        )
        search = block.group(0) if block else self.full_text
        for label, key in [
            ('Facility', '39'), ('Country', '40'),
            ('Industry', '41'), ('All audits', '42'),
        ]:
            m = re.search(
                rf'{re.escape(label)}[\s:]*([\d]+\.?[\d]*)',
                search, re.IGNORECASE
            )
            if m:
                self.extracted[key] = m.group(1)
        self._log(
            f"Score comparison: F={self.extracted.get('39','N/A')}, "
            f"C={self.extracted.get('40','N/A')}, "
            f"I={self.extracted.get('41','N/A')}, "
            f"A={self.extracted.get('42','N/A')}"
        )

    # ----------------------------------------------------------------
    def _extract_working_hours(self):
        """
        Extract working hours bar chart values using multiple strategies.

        Strategy 1: pdfplumber companion table
        Strategy 2: pdfplumber text labels near bars
        Strategy 3: PyMuPDF drawing path analysis
                    Reads actual bar rect coordinates and maps
                    Y position to chart value using axis scale
        Strategy 4: pdfplumber number sequence fallback
        """

        # ----------------------------------------------------------------
        # Shared helper
        # ----------------------------------------------------------------
        def _store(my_wh, country, industry, rba, source):
            self.extracted['128'] = str(my_wh)
            self.extracted['129'] = str(country)
            self.extracted['130'] = str(industry)
            self.extracted['131'] = str(rba)
            self._log(
                f"Working hours [{source}]: "
                f"My={my_wh}, Country={country}, "
                f"Industry={industry}, RBA={rba}"
            )

        # ----------------------------------------------------------------
        # Strategy 1: pdfplumber companion table
        # ----------------------------------------------------------------
        for table in self.all_tables:
            if not table or len(table) < 1:
                continue
            table_text = " ".join(
                str(c).lower()
                for row in table
                for c in (row or [])
                if c
            )
            if 'working' not in table_text and 'hours' not in table_text:
                continue
            for row in table:
                if not row:
                    continue
                nums = []
                for v in row:
                    try:
                        f = float(str(v).strip())
                        if 20 <= f <= 100:
                            nums.append(f)
                    except (ValueError, TypeError):
                        continue
                if len(nums) >= 4:
                    _store(nums[0], nums[1], nums[2], nums[3],
                           "companion table")
                    return

        # ----------------------------------------------------------------
        # Strategy 2: pdfplumber text labels
        # ----------------------------------------------------------------
        wh_block_match = re.search(
            r'Working\s+Hours.*?'
            r'(?=Audit\s+Score|Finding|Non-conformance|'
            r'Compliance|VAP-Info|$)',
            self.full_text,
            re.DOTALL | re.IGNORECASE,
        )
        wh_block = wh_block_match.group(0) if wh_block_match else ""

        if wh_block:
            label_patterns = [
                ('128', r'My\s+Working\s*[Hh]ours\s*[:\-]?\s*(\d+\.?\d*)'),
                ('129', r'Country\s*[:\-]?\s*(\d+\.?\d*)'),
                ('130', r'Industry\s*[:\-]?\s*(\d+\.?\d*)'),
                ('131', r'RBA\s*(?:Average|Avg)\s*[:\-]?\s*(\d+\.?\d*)'),
            ]
            found = {}
            for key, pat in label_patterns:
                m = re.search(pat, wh_block, re.IGNORECASE)
                if m:
                    try:
                        val = float(m.group(1))
                        if 20 <= val <= 100:
                            found[key] = str(val)
                    except ValueError:
                        pass
            if len(found) >= 4:
                self.extracted.update(found)
                self._log(
                    f"Working hours from text labels: "
                    f"My={found.get('128')}, "
                    f"Country={found.get('129')}, "
                    f"Industry={found.get('130')}, "
                    f"RBA={found.get('131')}"
                )
                return

        # ----------------------------------------------------------------
        # Strategy 3: PyMuPDF bar chart drawing analysis
        #
        # How it works:
        #   - Each bar is a filled rectangle in the PDF drawing stream
        #   - The rectangle's TOP edge Y coordinate maps to the bar value
        #   - We find the page containing "Working Hours" text
        #   - We read all filled rectangles on that page
        #   - We identify the chart area by the axis label positions
        #   - We map rect.y0 (top of bar) to chart value using:
        #       value = y_min + (y_max - y_min) *
        #               (chart_bottom - rect_top) /
        #               (chart_bottom - chart_top)
        #   - We match bars left-to-right to:
        #       My Working Hours, Country, Industry, RBA Average
        # ----------------------------------------------------------------
        try:
            import fitz  # PyMuPDF
            self._log("PyMuPDF available, attempting bar chart extraction...")

            doc = fitz.open(self.pdf_path)

            wh_page = None
            wh_page_num = -1

            # Find the page with the Working Hours chart
            for page_num in range(len(doc)):
                page = doc[page_num]
                page_text = page.get_text()
                if ('working hours' in page_text.lower()
                        and 'my working' in page_text.lower()):
                    wh_page = page
                    wh_page_num = page_num
                    self._log(
                        f"Working Hours chart on page {page_num + 1}"
                    )
                    break

            if wh_page is None:
                self._log(
                    "PyMuPDF: Working Hours page not found"
                )
                doc.close()
            else:
                page_height = wh_page.rect.height
                page_width = wh_page.rect.width

                # ----------------------------------------------------------
                # Step A: Find Y-axis scale from axis label text positions
                # pdfplumber gives us the text "38", "40" ... "52"
                # PyMuPDF gives us their exact Y coordinates on the page
                # We use two known points to build a linear scale:
                #   (y_pixel_1, value_1) and (y_pixel_2, value_2)
                # ----------------------------------------------------------
                axis_labels = {}  # value -> y_pixel (top of text bbox)
                blocks = wh_page.get_text("dict")["blocks"]

                for block in blocks:
                    for line in block.get("lines", []):
                        for span in line.get("spans", []):
                            txt = span["text"].strip()
                            try:
                                val = float(txt)
                                # Y-axis labels are 38,40,42,44,46,48,50,52
                                if (val % 2 == 0
                                        and 36 <= val <= 54):
                                    # origin is top-left in PyMuPDF
                                    y_mid = (
                                                    span["bbox"][1]
                                                    + span["bbox"][3]
                                            ) / 2
                                    axis_labels[val] = y_mid
                                    self._log(
                                        f"  Axis label {val} "
                                        f"at y={y_mid:.2f}"
                                    )
                            except ValueError:
                                continue

                # Find X positions of bar labels to define chart x range
                bar_label_x = {}
                bar_label_keywords = {
                    'my working': 'my',
                    'country': 'country',
                    'industry': 'industry',
                    'rba': 'rba',
                }
                for block in blocks:
                    for line in block.get("lines", []):
                        for span in line.get("spans", []):
                            txt_low = span["text"].strip().lower()
                            for kw, label in bar_label_keywords.items():
                                if kw in txt_low:
                                    x_mid = (
                                                    span["bbox"][0]
                                                    + span["bbox"][2]
                                            ) / 2
                                    if label not in bar_label_x:
                                        bar_label_x[label] = x_mid
                                        self._log(
                                            f"  Bar label '{label}' "
                                            f"at x={x_mid:.2f}"
                                        )

                # ----------------------------------------------------------
                # Step B: Build Y pixel -> chart value mapping
                # Need at least 2 axis labels to define the scale
                # ----------------------------------------------------------
                if len(axis_labels) < 2:
                    self._log(
                        "PyMuPDF: Not enough axis labels found "
                        f"(found {len(axis_labels)})"
                    )
                    doc.close()
                else:
                    # Pick two well-separated axis labels for accuracy
                    sorted_axis = sorted(axis_labels.items())
                    val_lo, y_lo = sorted_axis[0]  # e.g. 38, y=450
                    val_hi, y_hi = sorted_axis[-1]  # e.g. 52, y=200

                    # In PDF coordinates y increases downward
                    # Higher chart value = smaller y pixel (higher on page)
                    # Linear mapping:
                    #   chart_value = val_lo +
                    #     (val_hi - val_lo) * (y_lo - y_bar) /
                    #                        (y_lo - y_hi)
                    def y_to_value(y_bar):
                        if y_lo == y_hi:
                            return 0.0
                        return (
                                val_lo
                                + (val_hi - val_lo)
                                * (y_lo - y_bar)
                                / (y_lo - y_hi)
                        )

                    self._log(
                        f"Scale: val {val_lo}@y={y_lo:.1f} to "
                        f"val {val_hi}@y={y_hi:.1f}"
                    )

                    # ----------------------------------------------------------
                    # Step C: Extract filled rectangles (the bars)
                    # Filter to rectangles that:
                    #   - Have a meaningful width (bars are wide)
                    #   - Have height > 10px (not just lines)
                    #   - Are within the chart Y range
                    #   - Have a fill colour (not just outlines)
                    # ----------------------------------------------------------
                    chart_y_top = y_hi - 20  # a bit above top axis label
                    chart_y_bottom = y_lo + 20  # a bit below bottom axis label

                    # Get chart x boundaries from bar labels if available
                    if len(bar_label_x) >= 2:
                        all_x = list(bar_label_x.values())
                        chart_x_left = min(all_x) - 40
                        chart_x_right = max(all_x) + 40
                    else:
                        chart_x_left = 0
                        chart_x_right = page_width

                    bar_rects = []
                    drawings = wh_page.get_drawings()

                    for drawing in drawings:
                        # Only filled rectangles
                        if not drawing.get("fill"):
                            continue
                        rect = drawing.get("rect")
                        if rect is None:
                            continue

                        x0, y0, x1, y1 = rect

                        # Width check: bars are at least 20px wide
                        width = x1 - x0
                        height = y1 - y0
                        if width < 15 or height < 5:
                            continue

                        # Must be within chart area
                        if not (chart_x_left <= x0 <= chart_x_right):
                            continue
                        if not (chart_y_top <= y0 <= chart_y_bottom):
                            continue

                        # y0 is top of bar (highest value point)
                        bar_value = y_to_value(y0)
                        x_center = (x0 + x1) / 2

                        bar_rects.append({
                            'x0': x0,
                            'x1': x1,
                            'x_center': x_center,
                            'y_top': y0,
                            'value': round(bar_value, 1),
                            'fill': drawing.get("fill"),
                        })
                        self._log(
                            f"  Bar rect: x={x_center:.1f} "
                            f"y_top={y0:.1f} "
                            f"-> value={bar_value:.1f} "
                            f"fill={drawing.get('fill')}"
                        )

                    # Sort bars left to right
                    bar_rects.sort(key=lambda b: b['x0'])

                    self._log(
                        f"PyMuPDF: {len(bar_rects)} bar rects found"
                    )

                    if len(bar_rects) >= 4:
                        # Left to right: My WH, Country, Industry, RBA
                        _store(
                            bar_rects[0]['value'],
                            bar_rects[1]['value'],
                            bar_rects[2]['value'],
                            bar_rects[3]['value'],
                            "PyMuPDF bar chart"
                        )
                        doc.close()
                        return
                    elif len(bar_rects) == 3:
                        # Sometimes Country bar is very short and missed
                        # Try matching by x position to labels
                        if bar_label_x:
                            matched = {}
                            labels_sorted = sorted(
                                bar_label_x.items(),
                                key=lambda kv: kv[1]
                            )
                            for bar in bar_rects:
                                best_label = min(
                                    labels_sorted,
                                    key=lambda kv: abs(
                                        kv[1] - bar['x_center']
                                    )
                                )
                                matched[best_label[0]] = bar['value']
                            key_map = {
                                'my': '128', 'country': '129',
                                'industry': '130', 'rba': '131',
                            }
                            for label, val in matched.items():
                                if label in key_map:
                                    self.extracted[key_map[label]] = (
                                        str(val)
                                    )
                            self._log(
                                f"PyMuPDF partial match: {matched}"
                            )
                            doc.close()
                            return
                    else:
                        self._log(
                            f"PyMuPDF: Only {len(bar_rects)} bars "
                            f"found, need 4"
                        )
                    doc.close()

        except ImportError:
            self._log(
                "PyMuPDF not installed. "
                "Run: pip install pymupdf"
            )
        except Exception as e:
            self._log(f"PyMuPDF extraction error: {e}")
            import traceback
            self._log(traceback.format_exc())

        # ----------------------------------------------------------------
        # Strategy 4: pdfplumber number sequence fallback
        # ----------------------------------------------------------------
        if wh_block:
            y_axis_values = {
                                str(v) for v in range(36, 56, 2)
                            } | {
                                f"{v}.0" for v in range(36, 56, 2)
                            }
            all_nums = re.findall(r'\b(\d+\.?\d*)\b', wh_block)
            candidates = []
            for n in all_nums:
                if n in y_axis_values:
                    continue
                try:
                    f = float(n)
                    if 20 <= f <= 100:
                        candidates.append(n)
                except ValueError:
                    continue

            self._log(f"Fallback candidates: {candidates}")

            if len(candidates) >= 4:
                _store(
                    candidates[0], candidates[1],
                    candidates[2], candidates[3],
                    "number sequence fallback"
                )
                return

        self._log(
            "WARNING: Working hours values could not be extracted. "
            "Install PyMuPDF for chart extraction: pip install pymupdf"
        )

    # ----------------------------------------------------------------
    def _extract_audit_history(self):
        all_audits = []

        _INPUT_DATE_FMTS = [
            '%m/%d/%Y', '%d/%m/%Y', '%m/%d/%y', '%d/%m/%y',
            '%Y-%m-%d', '%Y/%m/%d',
            '%d.%m.%Y', '%m.%d.%Y', '%Y.%m.%d',
            '%d-%m-%Y', '%m-%d-%Y',
        ]

        def _parse_and_normalise(raw: str):
            """Parse any date string, return (datetime, 'yyyy-mm-dd')."""
            raw = (raw or '').strip()
            for fmt in _INPUT_DATE_FMTS:
                try:
                    dt = datetime.strptime(raw, fmt)
                    return dt, dt.strftime('%Y-%m-%d')
                except ValueError:
                    continue
            return datetime.min, raw

        # ----------------------------------------------------------------
        # Pass 1: pdfplumber table objects
        # Keeps Version 1 index logic (vals[1]=code, vals[2]=date etc.)
        # because the PDF table layout is fixed:
        #   col 0=#  col 1=Audit Code  col 2=Start Date
        #   col 3=Audit Type  col 4=Category  col 5=Score
        # ----------------------------------------------------------------
        for table in self.all_tables:
            if not table or len(table) < 2:
                continue
            header = " ".join(str(c).lower() for c in table[0] if c)

            # Accept the table if header contains 'audit' and 'code'
            # (covers "Audit Code", "AUDIT CODE", "audit code" etc.)
            if 'audit' not in header or 'code' not in header:
                continue

            self._log(f"Audit history table found, header: {header}")

            for row in table[1:]:
                if not row or not row[0]:
                    continue
                vals = [str(v).strip() if v else '' for v in row]

                # Skip header repetition rows
                if vals[0] == '#' or 'audit' in vals[0].lower():
                    continue

                entry = {}
                try:
                    if len(vals) >= 6:
                        # col0=#, col1=code, col2=date,
                        # col3=type, col4=category, col5=score
                        entry = {
                            'code': vals[1],
                            'date': vals[2],
                            'type': vals[3],
                            'category': vals[4],
                            'score': vals[5],
                        }
                    elif len(vals) >= 5:
                        # No # column
                        entry = {
                            'code': vals[0],
                            'date': vals[1],
                            'type': vals[2],
                            'category': vals[3],
                            'score': vals[4],
                        }
                except IndexError:
                    continue

                code = entry.get('code', '').strip()
                if not code:
                    continue
                # Skip if code looks like a header label
                if code.lower() in ('audit code', 'code', '#'):
                    continue
                # Must contain letters (real audit code like G-AU-10001339)
                if not re.search(r'[A-Za-z]', code):
                    continue

                all_audits.append(entry)
                self._log(
                    f"  Row: {entry['code']} | {entry['date']} | "
                    f"{entry['type']} | {entry['category']} | "
                    f"{entry['score']}"
                )

            if all_audits:
                self._log(
                    f"Audit history from table: "
                    f"{len(all_audits)} entries found"
                )
                break

        # ----------------------------------------------------------------
        # Pass 2: Regex fallback - NO audit type restriction
        # Version 1 restricted to Initial Audit|Follow-up|Closure
        # which missed "Closure Audit". Now accepts any type text.
        # ----------------------------------------------------------------
        if not all_audits:
            self._log(
                "No audit history table found, "
                "trying regex on full text..."
            )
            pat = re.compile(
                r'(G-AU-[\d\w\-]+)'  # audit code
                r'\s+'
                r'(\d{1,2}[/.\-]\d{1,2}[/.\-]\d{2,4})'  # date
                r'\s+'
                r'([A-Za-z][A-Za-z\s\-]{2,40}?)'  # ANY audit type
                r'\s+'
                r'([A-Z]{2,10})'  # category
                r'\s+'
                r'(\d+\.?\d*)',  # score
                re.IGNORECASE,
            )
            for m in pat.finditer(self.full_text):
                all_audits.append({
                    'code': m.group(1).strip(),
                    'date': m.group(2).strip(),
                    'type': m.group(3).strip(),
                    'category': m.group(4).strip(),
                    'score': m.group(5).strip(),
                })
            if all_audits:
                self._log(
                    f"Audit history from regex: "
                    f"{len(all_audits)} entries found"
                )

        # ----------------------------------------------------------------
        # Pass 3: Loose regex fallback (score only, no type/category)
        # ----------------------------------------------------------------
        if not all_audits:
            self._log(
                "Trying loose audit code + date + score pattern..."
            )
            pat_loose = re.compile(
                r'(G-AU-[\d\w\-]+)'
                r'[\s|]+'
                r'(\d{1,2}[/.\-]\d{1,2}[/.\-]\d{2,4})'
                r'[\s\S]{0,80}?'
                r'(\d{2,3}\.\d|\d{3})',
                re.IGNORECASE,
            )
            for m in pat_loose.finditer(self.full_text):
                all_audits.append({
                    'code': m.group(1).strip(),
                    'date': m.group(2).strip(),
                    'type': '',
                    'category': '',
                    'score': m.group(3).strip(),
                })

        if not all_audits:
            self._log("No audit history found in RBA PDF")
            return

        # ----------------------------------------------------------------
        # Deduplicate by audit code (keep last = most complete entry)
        # ----------------------------------------------------------------
        seen = {}
        for entry in all_audits:
            code = entry.get('code', '').strip()
            if code:
                seen[code] = entry
        all_audits = list(seen.values())

        # ----------------------------------------------------------------
        # Normalise all dates to yyyy-mm-dd and sort chronologically
        # so [-8:] always gives the 8 most recent by actual date
        # ----------------------------------------------------------------
        for entry in all_audits:
            dt_obj, normalised = _parse_and_normalise(
                entry.get('date', '')
            )
            entry['_dt'] = dt_obj  # used for sort only
            entry['date'] = normalised  # yyyy-mm-dd written to Excel

        all_audits.sort(key=lambda e: e['_dt'])

        latest = all_audits[-8:] if len(all_audits) > 8 else all_audits

        self._log(
            f"Audit history: {len(all_audits)} unique entries, "
            f"writing latest {len(latest)}"
        )

        # ----------------------------------------------------------------
        # Write to keys 88-127 (base 88, stride 5)
        #   base+0 = Audit Code
        #   base+1 = Start Date  (yyyy-mm-dd)
        #   base+2 = Audit Type
        #   base+3 = Category
        #   base+4 = Score
        # ----------------------------------------------------------------
        for i, a in enumerate(latest):
            base = 88 + (i * 5)
            self.extracted[str(base)] = a.get('code', '')
            self.extracted[str(base + 1)] = a.get('date', '')
            self.extracted[str(base + 2)] = a.get('type', '')
            self.extracted[str(base + 3)] = a.get('category', '')
            self.extracted[str(base + 4)] = a.get('score', '')
            self._log(
                f"  Audit {i + 1}: {a.get('code', '')} | "
                f"{a.get('date', '')} | {a.get('type', '')} | "
                f"{a.get('category', '')} | {a.get('score', '')}"
            )

    # ----------------------------------------------------------------
    def _extract_compliance_percentages(self):
        pct_line = re.search(
            r'(\d+[\d.]*) %?\s*Compliant',
            self.full_text, re.IGNORECASE
        )
        if pct_line:
            self.extracted['35'] = pct_line.group(1)
        for label, key in [
            ('Minor', '36'), ('Major', '37'), ('Priority', '38'),
        ]:
            m = re.search(
                rf'(\d+[\d.]*) %?\s*{label}',
                self.full_text, re.IGNORECASE
            )
            if m:
                self.extracted[key] = m.group(1)

    # ----------------------------------------------------------------
    def _extract_finding_summary(self):
        section_map = {
            'A) LABOR':   (43, 44, 45, 46, 47, 48, 49, 50, 51),
            'B) HEALTH':  (52, 53, 54, 55, 56, 57, 58, 59, 60),
            'C) ENVIRON': (61, 62, 63, 64, 65, 66, 67, 68, 69),
            'D) ETHICS':  (70, 71, 72, 73, 74, 75, 76, 77, 78),
            'E) SUPPLY':  (79, 80, 81, 82, 83, 84, 85, 86, 87),
        }
        found_in_table = False
        for table in self.all_tables:
            if not table or len(table) < 2:
                continue
            header = " ".join(
                str(c).lower() for c in table[0] if c
            )
            if not ('section' in header and (
                    'conformance' in header or 'score' in header
                    or 'compliance' in header)):
                continue
            for row in table[1:]:
                if not row or not row[0]:
                    continue
                raw  = str(row[0]).strip().upper()
                vals = [str(v).strip() if v else '' for v in row]
                for sk, keys in section_map.items():
                    if sk[:6].upper() in raw:
                        # keys[0] (43/52/61/70/79) intentionally
                        # skipped - not present in PDF
                        for i, k in enumerate(keys[1:], 1):
                            if i < len(vals) and vals[i]:
                                self.extracted[str(k)] = vals[i]
                        found_in_table = True
                        break
        if found_in_table:
            self._log(
                "Finding summary from RBA table (raw counts only)"
            )
            return

        block = ""
        for pat in [
            r'(?:Finding Summary by Section|Compliance Summary)\s*'
            r'(.+?)(?:Facility Audit|Non-conformance|Audit Score)',
        ]:
            m = re.search(pat, self.full_text,
                          re.DOTALL | re.IGNORECASE)
            if m:
                block = m.group(1)
                break
        if not block:
            block = self.full_text

        for sk, keys in section_map.items():
            row_pat = re.compile(
                re.escape(sk[:6]) + r'[^0-9]*?'
                r'(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+'
                r'(\d+)\s+(\d+)\s+(\d+)',
                re.IGNORECASE | re.DOTALL,
            )
            rm = row_pat.search(block)
            if rm:
                # keys[0] intentionally skipped
                for i, k in enumerate(keys[1:], 1):
                    self.extracted[str(k)] = rm.group(i)

    # ----------------------------------------------------------------
    def _extract_vap_info(self):
        """Extract ALL VAP-Info data from RBA PDF."""

        # Sub-pass 1: inline text pattern
        table_pattern = re.compile(
            r'(VAP-Info[\d.]+[a-z]?)\s*-\s*[^\n|]+?'
            r'(?:\s{2,}|\|)\s*(.+?)(?:\n|$)'
        )
        for m in table_pattern.finditer(self.full_text):
            ref   = m.group(1).strip()
            value = m.group(2).strip()
            if (value and not value.startswith('VAP-')
                    and value.lower() != 'response'):
                self.extracted[f'_info_{ref}'] = value

        # Sub-pass 2: pdfplumber table rows
        for table in self.all_tables:
            if not table or len(table) < 2:
                continue
            for row in table:
                if not row or len(row) < 2:
                    continue
                cell0 = str(row[0]).strip()  if row[0]  else ''
                cell1 = str(row[-1]).strip() if row[-1] else ''
                info_match = re.match(
                    r'(VAP-Info[\d.]+[a-z]?)\s*-\s*', cell0
                )
                if (info_match and cell1
                        and cell1.lower() != 'response'):
                    ref = info_match.group(1)
                    key = f'_info_{ref}'
                    if (key not in self.extracted
                            or not self.extracted[key]):
                        self.extracted[key] = cell1

        # Sub-pass 3: named summary patterns for VAP-Info19.x
        summary_patterns = {
            'VAP-Info19.1': (
                r'VAP-Info19\.1\s+Management\s+attitude\s+'
                r'(.+?)(?=VAP-Info19\.|$)'
            ),
            'VAP-Info19.2': (
                r'VAP-Info19\.2\s+Worker\s+attitude\s+'
                r'(.+?)(?=VAP-Info19\.|$)'
            ),
            'VAP-Info19.3': (
                r'VAP-Info19\.3\s+Process\s+[Ii]ntegrity\s+'
                r'(.+?)(?=VAP-Info19\.|$)'
            ),
            'VAP-Info19.4': (
                r'VAP-Info19\.4\s+Closing\s+meeting\s+'
                r'(.+?)(?=VAP-Info19\.|$)'
            ),
            'VAP-Info19.5': (
                r'VAP-Info19\.5\s+Exception\s+management\s+'
                r'(.+?)(?=VAP-Info19\.|Full Listing|$)'
            ),
        }
        for ref, pat in summary_patterns.items():
            key = f'_info_{ref}'
            if key not in self.extracted or not self.extracted[key]:
                m = re.search(pat, self.full_text, re.DOTALL)
                if m:
                    val = re.sub(r'\s+', ' ', m.group(1)).strip()
                    val = clean_extracted_text(val)
                    if val:
                        self.extracted[key] = val

        # Sub-pass 4: executive summary (VAP-Info19.7)
        key_exec = '_info_VAP-Info19.7'
        if (key_exec not in self.extracted
                or not self.extracted.get(key_exec)):
            for ep in [
                r'Process and summary:\s*Executive summary\s*\n'
                r'(.+?)(?=Question\s*#\s*Process|$)',
                r'VAP-Info19\.7\s*\n\s*Process and summary:\s*'
                r'Executive summary\s*\n(.+?)'
                r'(?=Question\s*#|VAP-Info19\.|$)',
            ]:
                exec_match = re.search(ep, self.full_text, re.DOTALL)
                if exec_match:
                    val = re.sub(
                        r'\s+', ' ', exec_match.group(1)
                    ).strip()
                    val = clean_extracted_text(val)
                    if val:
                        self.extracted[key_exec] = val
                        break

        info_count = sum(
            1 for k in self.extracted if k.startswith('_info_')
        )
        self._log(f"VAP-Info: {info_count} entries from RBA PDF")
        self._extract_findings_from_rba()


    # ----------------------------------------------------------------
    def _extract_findings_from_rba(self):
        """Extract conclusion + data points from real RBA PDF - VERBATIM."""
        sorted_refs = sorted(QSPDFExtractor.ALL_VAP_REFS, key=len, reverse=True)
        ref_pat = '|'.join(re.escape(r) for r in sorted_refs)
        all_m = list(re.finditer(rf'(?<!\w)({ref_pat})(?!\w)', self.full_text))

        if not all_m:
            self._log("No VAP refs found in RBA PDF for findings extraction")
            return

        all_starts = sorted(set(m.start() for m in all_m))
        ref_occ = {}
        for m in all_m:
            ref_occ.setdefault(m.group(1), []).append(m.start())

        findings = {}
        for ref in sorted_refs:
            if ref not in ref_occ:
                continue
            for pos in ref_occ[ref]:
                end = len(self.full_text)
                for s in all_starts:
                    if s > pos + len(ref) + 5:
                        end = s
                        break
                block = self.full_text[pos:end]

                # Conclusion - verbatim, whitespace normalized only
                conclusion = ""
                cm = re.search(r'Conclusion\s+(.+?)(?=Data\s+points?|$)', block, re.DOTALL)
                if cm:
                    conclusion = re.sub(r'\s+', ' ', cm.group(1)).strip()

                # Data Points - verbatim, whitespace normalized only
                data_points = []
                for dp in re.finditer(r'Data Point:\s*(.+?)(?=Data Point:|Question\s*#|$)', block, re.DOTALL):
                    dt = re.sub(r'\s+', ' ', dp.group(1)).strip()
                    if dt and len(dt) > 3:
                        data_points.append(dt)

                if conclusion or data_points:
                    findings[ref] = {'conclusion': conclusion, 'data_points': data_points}
                    break  # take first (best) occurrence per ref

        self.extracted['_rba_findings'] = findings
        self._log(f"RBA findings: {len(findings)} refs with conclusion/DPs from real PDF")


# ====================================================================
#  QUICKSUITE PDF EXTRACTOR
# ====================================================================

class QSPDFExtractor:
    """Extracts structured text data from QuickSuite PDF."""

    ALL_VAP_REFS = [
        'VAP-A1.1',  'VAP-A1.2',  'VAP-A1.3',
        'VAP-A2.1',  'VAP-A2.2',  'VAP-A2.3',
        'VAP-A3.1',  'VAP-A3.2',  'VAP-A3.3',
        'VAP-A4.1',  'VAP-A4.2',  'VAP-A4.3',
        'VAP-A5.1',  'VAP-A5.2',  'VAP-A5.3',  'VAP-A5.4',
        'VAP-A6.1',  'VAP-A6.2',  'VAP-A6.3',
        'VAP-A.M.1.1', 'VAP-A.M.1.2',
        'VAP-A.M.2.1', 'VAP-A.M.2.2', 'VAP-A.M.2.3',
        'VAP-A.M.3.1', 'VAP-A.M.3.2',
        'VAP-A.M.4.1', 'VAP-A.M.4.2', 'VAP-A.M.4.3',
        'VAP-B1.1',  'VAP-B1.2',  'VAP-B1.3',
        'VAP-B2.1',  'VAP-B2.2',  'VAP-B2.3',  'VAP-B2.4',
        'VAP-B3.1',  'VAP-B3.2',
        'VAP-B4.1',  'VAP-B5.1',  'VAP-B6.1',
        'VAP-B7.1',  'VAP-B7.2',
        'VAP-B.M.1.1', 'VAP-B.M.1.2',
        'VAP-B.M.2.1', 'VAP-B.M.2.2', 'VAP-B.M.2.3',
        'VAP-B.M.3.1', 'VAP-B.M.3.2',
        'VAP-B.M.4.1', 'VAP-B.M.4.2', 'VAP-B.M.4.3',
        'VAP-C1.1',  'VAP-C2.1',  'VAP-C3.1',
        'VAP-C4.1',  'VAP-C4.2',  'VAP-C5.1',  'VAP-C6.1',
        'VAP-C.M.1.1', 'VAP-C.M.1.2',
        'VAP-C.M.2.1', 'VAP-C.M.2.2', 'VAP-C.M.2.3',
        'VAP-C.M.3.1', 'VAP-C.M.3.2',
        'VAP-C.M.4.1', 'VAP-C.M.4.2', 'VAP-C.M.4.3',
        'VAP-D1.1',  'VAP-D2.1',  'VAP-D3.1',
        'VAP-D4.1',  'VAP-D5.1',  'VAP-D6.1',
        'VAP-D.M.1.1', 'VAP-D.M.1.2',
        'VAP-D.M.2.1', 'VAP-D.M.2.2', 'VAP-D.M.2.3',
        'VAP-D.M.3.1', 'VAP-D.M.3.2',
        'VAP-D.M.4.1', 'VAP-D.M.4.2', 'VAP-D.M.4.3',
        'VAP-E1.1',  'VAP-E2.1',  'VAP-E3.1',
        'VAP-E4.1',  'VAP-E4.2',  'VAP-E4.3',  'VAP-E4.4',
    ]

    def __init__(self, pdf_path, progress_callback=None,
                 log_callback=None):
        self.pdf_path       = pdf_path
        self.full_text      = ""
        self.pages_text     = []
        self.all_tables     = []
        self.extracted_data = {}
        self.progress_callback = progress_callback or (lambda p, m: None)
        self.log_callback      = log_callback      or (lambda m: None)

    def _log(self, msg):
        logger.info(msg)
        self.log_callback(msg)

    def _progress(self, pct, msg=""):
        self.progress_callback(pct, msg)

    def _search(self, pattern, text=None, group=1, default=""):
        text = text or self.full_text
        m = re.search(pattern, text, re.IGNORECASE | re.DOTALL)
        return m.group(group).strip() if m else default

    def _search_field(self, field_name, text=None):
        text = text or self.full_text
        for p in [
            rf'{re.escape(field_name)}\s*[:=]\s*(.+?)(?:\n|$)',
            rf'{re.escape(field_name)}\s+(.+?)(?:\n|$)',
        ]:
            m = re.search(p, text, re.IGNORECASE)
            if m:
                return m.group(1).strip()
        return ""

    def _normalize_date(self, date_str):
        if not date_str:
            return date_str
        date_str = date_str.strip('"').strip("'").strip()
        for fmt in [
            '%Y-%m-%d', '%m/%d/%Y', '%d/%m/%Y', '%Y/%m/%d',
            '%B %d, %Y', '%b %d, %Y', '%d %B %Y', '%d %b %Y',
            '%m-%d-%Y', '%d-%m-%Y', '%Y.%m.%d',
        ]:
            try:
                return datetime.strptime(
                    date_str.strip(), fmt
                ).strftime('%Y-%m-%d')
            except ValueError:
                continue
        return date_str

    # ----------------------------------------------------------------
    def extract_text(self):
        self._log("Reading QS PDF file...")
        self._progress(16, "Reading QS PDF...")
        with pdfplumber.open(self.pdf_path) as pdf:
            total = len(pdf.pages)
            for i, page in enumerate(pdf.pages):
                text = page.extract_text() or ""
                self.pages_text.append(text)
                self.full_text += text + "\n\n"
                for t in page.extract_tables():
                    if t:
                        self.all_tables.append(t)
                pct = 16 + int((i + 1) / total * 15)
                self._progress(pct, f"QS page {i+1}/{total}...")
        self._log(
            f"QS PDF: {len(self.pages_text)} pages, "
            f"{len(self.all_tables)} tables"
        )

    # ----------------------------------------------------------------
    def extract_all(self):
        steps = [
            (self.extract_text,                    30,
             "QS text extracted"),
            (self.extract_header_info,             35,
             "Header info"),
            (self.extract_conformance_results,     40,
             "Conformance"),
            (self.extract_audit_information,       45,
             "Audit info"),
            (self.extract_facility_information,    50,
             "Facility info"),
            (self.extract_audit_score_percentages, 53,
             "Percentages"),
            (self.extract_section_scores,          58,
             "Section scores"),
            (self.extract_all_findings_robust,     75,
             "All findings"),
        ]
        for func, pct, msg in steps:
            func()
            self._progress(pct, msg)
            self._log(msg)
        self._log(
            f"QS total: {len(self.extracted_data)} data points"
        )
        return self.extracted_data

    # ----------------------------------------------------------------
    def extract_header_info(self):
        self.extracted_data['M1'] = '2.1.0'
        self.extracted_data['M2'] = 'RBA'
        self.extracted_data['M3'] = '2'
        self.extracted_data['M4'] = 'RBA'
        self.extracted_data['M5'] = '8.0'
        self.extracted_data['M6'] = 'RBA Protocol 8.0 - 8.0.2'
        ref = self._search(
            r'Audit Reference Number\s*[:=]\s*(.+?)(?:\n|$)'
        )
        if not ref:
            ref = self._search(r'(VAR-[\w\-]+)')
        self.extracted_data['M8'] = ref
        self.extracted_data['0']  = self._search(
            r'Audited Facility\s*[:=]\s*(.+?)(?:\n|$)'
        )
        self.extracted_data['8_header'] = self._search(
            r'Overall Audit Score\s*[:=]\s*([\d.]+)'
        )

    # ----------------------------------------------------------------
    def extract_conformance_results(self):
        block = ""
        for pat in [
            r'(?:1\.4\s+)?CONFORMANCE RESULTS\s*'
            r'(?:Overall Score Summary\s*)?(.+?)'
            r'(?:1\.5|AUDIT INFORMATION|Audit Information|'
            r'Conformance Percentage|Facility Information)',
            r'(?:Conformance Results Summary|CONFORMANCE RESULTS)\s*'
            r'(?:Category\s+Score\s*)?(.+?)'
            r'(?:Conformance Percentage|Facility Information|1\.4|'
            r'1\.5|AUDIT INFORMATION)',
            r'(?:1\.3\s+)?Conformance Results\s*(?:Summary\s*)?'
            r'(.+?)(?:Conformance Percentage|1\.4\s+Facility|'
            r'1\.5|Facility Information)',
        ]:
            tm = re.search(pat, self.full_text,
                           re.IGNORECASE | re.DOTALL)
            if tm:
                block = tm.group(1)
                break
        st = block if block else self.full_text
        colon_patterns = {
            '10': r'Overall\s+Score\s*:\s*(\d+\.?\d*)',
            '11': r'Conformance\s*:\s*(\d+)',
            '12': r'Risk\s+of\s+NC\s*:\s*(\d+)',
            '13': r'Minor\s+NC\s*:\s*(\d+)',
            '14': r'Major\s+NC\s*:\s*(\d+)',
            '15': r'Priority\s+NC\s*:\s*(\d+)',
            '16': r'Opportunity\s+for\s+Improvement\s*:\s*(\d+)',
            '17': r'Total\s+Scored\s+Questions\s*:\s*(\d+)',
            '18': r'Not\s+Applicable\s+Questions\s*:\s*(\d+)',
        }
        for key, pat in colon_patterns.items():
            m = re.search(pat, st, re.IGNORECASE)
            if m:
                self.extracted_data[key] = m.group(1)
        table_patterns = {
            '10': r'Overall\s+Score\s+(\d+\.?\d*)',
            '11': r'(?<!\w)Conformance\s+(\d+)',
            '12': r'Risk\s+of\s+NC\s+(\d+)',
            '13': r'Minor\s+NC\s+(\d+)',
            '14': r'Major\s+NC\s+(\d+)',
            '15': r'Priority\s+NC\s+(\d+)',
            '16': r'Opportunity\s+for\s+Improvement\s+(\d+)',
            '17': r'Total\s+Scored\s+Questions\s+(\d+)',
            '18': r'Not\s+Applicable\s+Questions\s+(\d+)',
        }
        for key, pat in table_patterns.items():
            if key not in self.extracted_data:
                m = re.search(pat, st, re.IGNORECASE)
                if m:
                    self.extracted_data[key] = m.group(1)
        self._log(
            f"Conformance: "
            f"Score={self.extracted_data.get('10','N/A')}, "
            f"Conf={self.extracted_data.get('11','N/A')}, "
            f"Total={self.extracted_data.get('17','N/A')}"
        )

    # ----------------------------------------------------------------
    def extract_audit_information(self):
        date_fields = {'20', '21', '22'}
        for key, field in {
            '19': 'Audit ID',
            '20': 'QC Completed Date',
            '21': 'Audit Start Date',
            '22': 'Closing Meeting Date',
            '23': 'Audit Type',
            '24': 'Audit Firm',
            '25': 'Audit Category',
            '26': 'Business Type',
            '27': 'VAP Version',
            '28': 'Auditor Information',
        }.items():
            val = self._search_field(field)
            if val:
                if key in date_fields:
                    val = self._normalize_date(val)
                self.extracted_data[key] = val

    # ----------------------------------------------------------------
    def extract_facility_information(self):
        for key, field in {
            '29': 'Company Name',
            '30': 'Facility Name',
            '31': 'RBA Facility ID',
            '33': 'Facility Country',
            '34': 'Total Number Of Workers',
        }.items():
            val = self._search_field(field)
            if val:
                self.extracted_data[key] = val

        addr = self._search(
            r'Facility Address\s*[:=]?\s*(.+?)'
            r'(?=Facility\s+Country\s*[:=]|Facility\s+Point\s+Of\s+Contact|'
            r'Total\s+Number\s+Of\s+Workers|Business\s+Type)',
            group=1,
        )

        if not addr:
            addr = self._search(
                r'Facility Address\s*[:=]\s*(.+?)'
                r'(?:\n\n|\n[A-Z][a-z]+\s*[:=])',
                group=1,
            )
        if addr:
            addr = re.sub(r'\s+', ' ', addr).strip()
            addr = re.sub(
                r'\s*(?:Province|Country|Facility\s+Point|'
                r'Facility\s+Country).*$', '', addr
            ).strip()
            self.extracted_data['32'] = addr

        country = self._search(
            r'Country\s*[:=]\s*([A-Za-z\s]+?)(?:\n|$|Facility)',
            group=1,
        )
        if not country:
            country = self._search_field('Country')
        if not country:
            country = self._search_field('Facility Country')
        if country:
            country = re.sub(
                r'\s*(?:Facility|Total|Business|Point).*$',
                '', country
            ).strip()
            self.extracted_data['33'] = country

        audited = self._search(
            r'Audited Facility\s*[:=]\s*(.+?)(?:\n|$)', group=1
        )
        self.extracted_data['0'] = self.extracted_data.get(
            '30', self.extracted_data.get(
                '29', self.extracted_data.get('0', '')
            )
        )
        if not self.extracted_data.get('0') and audited:
            self.extracted_data['0'] = audited

        self.extracted_data['1'] = self.extracted_data.get('32', '')
        self.extracted_data['2'] = self.extracted_data.get('33', '')
        self.extracted_data['3'] = self.extracted_data.get('31', '')
        self.extracted_data['4'] = self.extracted_data.get('21', '')
        self.extracted_data['5'] = self.extracted_data.get('22', '')
        self.extracted_data['6'] = self.extracted_data.get('M8', '')
        self.extracted_data['7'] = (
            audited if audited else self.extracted_data.get(
                '30', self.extracted_data.get('29', '')
            )
        )

        hs     = self.extracted_data.get('8_header', '')
        os_val = self.extracted_data.get('10', '')
        if hs:
            self.extracted_data['8'] = (
                f"{hs}/200" if '/200' not in hs else hs
            )
        elif os_val:
            self.extracted_data['8'] = f"{os_val}/200"

        # ---- DISCLAIMER --------------------------------------------
        disclaimer = ""
        for table in self.all_tables:
            if not table:
                continue
            for row in table:
                if not row:
                    continue
                first = str(row[0]).strip() if row[0] else ""
                if re.match(r'^\s*Disclaimer\s*$', first,
                             re.IGNORECASE):
                    for cell in reversed(row[1:]):
                        val = str(cell).strip() if cell else ""
                        if val and val.lower() not in (
                                "disclaimer", "response", ""):
                            disclaimer = val
                            break
                if disclaimer:
                    break
            if disclaimer:
                break

        if not disclaimer:
            inline_patterns = [
                r'Disclaimer\s*\n\s*(.+?)(?:\n\s*(?:Conformance|'
                r'1\.\d|Overall|Audit\s+Reference|Audited\s+Facility|'
                r'SECTION|$))',
                r'Disclaimer\s*:?\s{2,}(.+?)(?:\n\n|\n(?=[A-Z]))',
                r'Disclaimer\s+(.+?)(?=\n\s*(?:Conformance Results|'
                r'1\.3|1\.4|Audited Facility|Overall Audit Score|'
                r'SECTION|\Z))',
            ]
            for pat in inline_patterns:
                m = re.search(pat, self.full_text,
                              re.IGNORECASE | re.DOTALL)
                if m:
                    candidate = re.sub(
                        r'\s+', ' ', m.group(1)
                    ).strip()
                    if (len(candidate) > 20
                            and 'conformance results'
                            not in candidate.lower()[:50]):
                        disclaimer = candidate
                        break

        if not disclaimer:
            legacy_patterns = [
                r'DISCLAIMER\s+(?:SECTION\s+)?'
                r'(?:\(Complete\s+Extract\)\s*)?'
                r'(.+?)(?:1\.3\s+Conformance|Conformance\s+Results)',
                r'DISCLAIMER\s+(.+?)(?:1\.3|Conformance\s+Results)',
                r'DISCLAIMER.*?\n(.+?)(?:1\.3|Conformance)',
            ]
            for dp in legacy_patterns:
                m = re.search(dp, self.full_text,
                              re.IGNORECASE | re.DOTALL)
                if m:
                    candidate = m.group(1).strip()
                    candidate = re.sub(
                        r'\(Complete\s+Extract\)\s*', '', candidate
                    )
                    candidate = re.sub(
                        r'\s+', ' ', candidate
                    ).strip()
                    candidate = re.sub(
                        r'\s*1\.\d+\s*$', '', candidate
                    ).strip()
                    if candidate:
                        disclaimer = candidate
                        break

        if disclaimer:
            anchor = re.search(
                r'To\s+the\s+knowledge', disclaimer, re.IGNORECASE
            )
            if anchor:
                disclaimer = disclaimer[anchor.start():].strip()
        self.extracted_data['9'] = disclaimer
        if disclaimer:
            self._log(
                f"Disclaimer extracted ({len(disclaimer)} chars): "
                f"{disclaimer[:80]}..."
            )
        else:
            self._log("WARNING: Disclaimer not found in QS PDF")

    # ----------------------------------------------------------------
    def extract_audit_score_percentages(self):
        pct = re.search(
            r'Conformance Percentage\s*[:=]?\s*(.+?)(?:\n|$)',
            self.full_text, re.IGNORECASE,
        )
        if pct:
            txt = pct.group(1)
            for label, key in [
                ('Compliant', '35'), ('Minor', '36'),
                ('Major', '37'),    ('Priority', '38'),
            ]:
                m = re.search(
                    rf'([\d.]+)%?\s*{label}', txt, re.IGNORECASE
                )
                if m:
                    self.extracted_data[key] = m.group(1)
        else:
            for label, key in [
                ('Compliant', '35'), ('Minor', '36'),
                ('Major', '37'),    ('Priority', '38'),
            ]:
                m = re.search(
                    rf'{label}\s*[:=]\s*([\d.]+)%?',
                    self.full_text, re.IGNORECASE,
                )
                if m:
                    self.extracted_data[key] = m.group(1)

    # ----------------------------------------------------------------
    def extract_section_scores(self):
        section_map = {
            'A) LABOR':   (43, 44, 45, 46, 47, 48, 49, 50, 51),
            'B) HEALTH':  (52, 53, 54, 55, 56, 57, 58, 59, 60),
            'C) ENVIRON': (61, 62, 63, 64, 65, 66, 67, 68, 69),
            'D) ETHICS':  (70, 71, 72, 73, 74, 75, 76, 77, 78),
            'E) SUPPLY':  (79, 80, 81, 82, 83, 84, 85, 86, 87),
        }
        block = ""
        for pat in [
            r'(?:Compliance Summary by Section|COMPLIANCE SUMMARY)\s*'
            r'(.+?)(?:Non-conformance|1\.6|Major Non)',
            r'(?:1\.5\s+)?Compliance Summary\s+by\s+Section\s*'
            r'(.+?)(?:1\.6|Non-conformance)',
        ]:
            m = re.search(pat, self.full_text,
                          re.IGNORECASE | re.DOTALL)
            if m:
                block = m.group(1)
                break
        if not block:
            block = self.full_text
        for sk, keys in section_map.items():
            rp = re.compile(
                re.escape(sk[:6]) + r'[^0-9]*?'
                r'(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+'
                r'(\d+)\s+(\d+)\s+(\d+)',
                re.IGNORECASE | re.DOTALL,
            )
            rm = rp.search(block)
            if rm:
                # keys[0] (43/52/61/70/79) intentionally skipped
                for i, k in enumerate(keys[1:], 1):
                    self.extracted_data[str(k)] = rm.group(i)

    # ----------------------------------------------------------------
    def extract_all_findings_robust(self):
        findings    = {}
        nc_findings = {}
        sorted_refs = sorted(self.ALL_VAP_REFS, key=len, reverse=True)
        ref_pat     = '|'.join(re.escape(r) for r in sorted_refs)
        all_m       = list(re.finditer(
            rf'(?<!\w)({ref_pat})(?!\w)', self.full_text
        ))
        if not all_m:
            self._log("WARNING: No VAP refs in QS PDF")
            self.extracted_data['_detailed_findings'] = {}
            self.extracted_data['_nc_findings']       = {}
            return
        self._log(f"Found {len(all_m)} VAP ref occurrences")
        all_starts = sorted(set(m.start() for m in all_m))
        ref_occ = {}
        for m in all_m:
            ref_occ.setdefault(m.group(1), []).append(m.start())

        for ref in self.ALL_VAP_REFS:
            if ref not in ref_occ:
                continue
            best    = None
            best_sc = -1
            for pos in ref_occ[ref]:
                end = len(self.full_text)
                for s in all_starts:
                    if s > pos + len(ref) + 5:
                        end = s
                        break
                block = self.full_text[pos:end]
                f  = self._extract_from_block(block, ref)
                sc = (
                    (1 if f['rating']       else 0) +
                    (2 if f['conclusion']    else 0) +
                    (3 if f['data_points']   else 0) +
                    (1 if f['question_text'] else 0)
                )
                if sc > best_sc:
                    best_sc = sc
                    best    = f
            if best and best.get('rating'):
                findings[ref] = best
                rl      = best['rating'].lower()
                is_conf = 'conformance' in rl and 'non' not in rl
                is_na   = 'not applicable' in rl
                if not is_conf and not is_na:
                    nc_findings[ref] = best

        self.extracted_data['_detailed_findings'] = findings
        self.extracted_data['_nc_findings']       = nc_findings
        tdp = sum(
            len(f.get('data_points', [])) for f in findings.values()
        )
        self._log(
            f"Findings: {len(findings)}, "
            f"NC: {len(nc_findings)}, DPs: {tdp}"
        )

    # ----------------------------------------------------------------
    def _extract_from_block(self, block, ref):
        def trunc(text, markers):
            mi = len(text)
            for mk in markers:
                try:
                    m = re.search(mk, text)
                    if m and m.start() > 10:
                        mi = min(mi, m.start())
                except Exception:
                    idx = text.find(mk)
                    if idx > 10:
                        mi = min(mi, idx)
            return text[:mi].strip() if mi < len(text) else text

        # Rating
        rating = ""
        rm = re.search(
            r'Rating\s*[:=]\s*(.+?)(?:\n|$)', block, re.IGNORECASE
        )
        if rm:
            rating = rm.group(1).strip().split('\n')[0].strip()
        if not rating:
            for kw in [
                'Major Non-Conformance',
                'Minor Non-Conformance',
                'Priority Non-Conformance',
                'Risk of Non-Conformance',
                'Not Applicable',
                'Conformance',
            ]:
                if kw.lower() in block.lower()[:500]:
                    rating = kw
                    break

        # Question text
        qt  = ""
        qtm = re.search(
            r'Question Text\s*[:=]?\s*(.+?)(?=Rating|$)',
            block, re.DOTALL,
        )
        if qtm:
            qt = re.sub(r'\s+', ' ', qtm.group(1)).strip()


        # Conclusion
        conclusion = ""
        cm = re.search(
            r'Conclusion\s*[:=]\s*(.+?)'
            r'(?:Data Point|Data point|$)',
            block, re.DOTALL,
        )
        if cm:
            conclusion = re.sub(r'\s+', ' ', cm.group(1)).strip()
            conclusion = trunc(conclusion, [
                'Question Text', 'Question #', PDF_WATERMARK_MARKER
            ])
            vm = re.search(
                r'VAP-[A-E]',
                conclusion[10:] if len(conclusion) > 10 else ''
            )
            if vm:
                conclusion = conclusion[:10 + vm.start()].strip()
            sm = re.search(
                r'\s+[A-E](?:\.M)?\.?\d+\)\s+[A-Z]{2,}', conclusion
            )
            if sm and sm.start() > 20:
                conclusion = conclusion[:sm.start()].strip()
            conclusion = _strip_trailing_section_header(conclusion)
            conclusion = clean_extracted_text(conclusion)

        # Data points
        data_points = []
        dpm = list(re.finditer(
            r'Data Point\s*[:=]\s*(.+?)(?=Data Point\s*[:=]|$)',
            block, re.DOTALL,
        ))
        if dpm:
            for dp in dpm:
                dt = re.sub(r'\s+', ' ', dp.group(1)).strip()
                dt = trunc(dt, [
                    PDF_WATERMARK_MARKER, 'VAP-Info',
                    'Finding Summary', 'COMPLETE SECTION DATA',
                ])
                sm = re.search(
                    r'\s+[A-E](?:\.M)?\.?\d+\)\s+[A-Z]{2,}', dt
                )
                if sm and sm.start() > 20:
                    dt = dt[:sm.start()].strip()
                dt = _strip_trailing_section_header(dt)
                dt = clean_data_point_text(dt)
                if dt and len(dt) > 3:
                    data_points.append(dt)

        if not data_points:
            dps = re.search(
                r'Data Points?\s*[:=]?\s*\n(.*?)'
                r'(?=VAP-[A-E]|Question #|Created with|$)',
                block, re.DOTALL,
            )
            if dps:
                dt = dps.group(1).strip()
                if dt and len(dt) > 10:
                    parts = re.split(r'\n\s*[*\u2022]\s*', dt)
                    for p in parts:
                        c = clean_data_point_text(p)
                        if c and len(c) > 3:
                            data_points.append(c)
                    if not data_points:
                        c = clean_data_point_text(dt)
                        if c:
                            data_points.append(c)

        if not data_points:
            dpi = re.search(
                r'Data Points?\s*[:=]\s*(.+?)'
                r'(?:\n\n|VAP-[A-E]|Created with|$)',
                block, re.DOTALL,
            )
            if dpi:
                dt = re.sub(r'\s+', ' ', dpi.group(1)).strip()
                if dt and len(dt) > 10:
                    if ' | ' in dt:
                        for p in dt.split(' | '):
                            p = clean_data_point_text(p)
                            if p:
                                data_points.append(p)
                    else:
                        dt = clean_data_point_text(dt)
                        if dt:
                            data_points.append(dt)

        if data_points:
            last = data_points[-1]
            for pat in [
                r'\s+[A-E](?:\.M)?\.?\d+\)\s+[A-Z]{2,}',
                r'\s+1\.\d+\s+[A-E]\)\s+',
            ]:
                sm = re.search(pat, last)
                if sm and sm.start() > 20:
                    data_points[-1] = last[:sm.start()].strip()
                    break
            data_points[-1] = post_process_key_1102(data_points[-1])

        return {
            'rating':        rating,
            'conclusion':    conclusion,
            'data_points':   data_points,
            'question_text': qt,
        }


# ====================================================================
#  EXCEL TEMPLATE WRITER
# ====================================================================

class ExcelTemplateWriter:

    # Keys 1103-1607 inclusive must never be written
    _BLOCKED_MIN = 1103
    _BLOCKED_MAX = 1607

    NC_FINDINGS_MAP = {
        'VAP-A1.1':    {'rating': 135,  'conclusion': 136},
        'VAP-A1.2':    {'rating': 140,  'conclusion': 141},
        'VAP-A1.3':    {'rating': 145,  'conclusion': 146},
        'VAP-A2.1':    {'rating': 150,  'conclusion': 151},
        'VAP-A2.2':    {'rating': 155,  'conclusion': 156},
        'VAP-A2.3':    {'rating': 160,  'conclusion': 161},
        'VAP-A3.1':    {'rating': 165,  'conclusion': 166},
        'VAP-A3.2':    {'rating': 170,  'conclusion': 171},
        'VAP-A3.3':    {'rating': 175,  'conclusion': 176},
        'VAP-A4.1':    {'rating': 180,  'conclusion': 181},
        'VAP-A4.2':    {'rating': 185,  'conclusion': 186},
        'VAP-A4.3':    {'rating': 190,  'conclusion': 191},
        'VAP-A5.1':    {'rating': 195,  'conclusion': 196},
        'VAP-A5.2':    {'rating': 200,  'conclusion': 201},
        'VAP-A5.3':    {'rating': 205,  'conclusion': 206},
        'VAP-A5.4':    {'rating': 210,  'conclusion': 211},
        'VAP-A6.1':    {'rating': 215,  'conclusion': 216},
        'VAP-A6.2':    {'rating': 220,  'conclusion': 221},
        'VAP-A6.3':    {'rating': 225,  'conclusion': 226},
        'VAP-A.M.1.1': {'rating': 230,  'conclusion': 231},
        'VAP-A.M.1.2': {'rating': 235,  'conclusion': 236},
        'VAP-A.M.2.1': {'rating': 240,  'conclusion': 241},
        'VAP-A.M.2.2': {'rating': 245,  'conclusion': 246},
        'VAP-A.M.2.3': {'rating': 250,  'conclusion': 251},
        'VAP-A.M.3.1': {'rating': 255,  'conclusion': 256},
        'VAP-A.M.3.2': {'rating': 260,  'conclusion': 261},
        'VAP-A.M.4.1': {'rating': 265,  'conclusion': 266},
        'VAP-A.M.4.2': {'rating': 270,  'conclusion': 271},
        'VAP-A.M.4.3': {'rating': 275,  'conclusion': 276},
        'VAP-B1.1':    {'rating': 280,  'conclusion': 281},
        'VAP-B1.2':    {'rating': 285,  'conclusion': 286},
        'VAP-B1.3':    {'rating': 290,  'conclusion': 291},
        'VAP-B2.1':    {'rating': 295,  'conclusion': 296},
        'VAP-B2.2':    {'rating': 300,  'conclusion': 301},
        'VAP-B2.3':    {'rating': 305,  'conclusion': 306},
        'VAP-B2.4':    {'rating': 310,  'conclusion': 311},
        'VAP-B3.1':    {'rating': 315,  'conclusion': 316},
        'VAP-B3.2':    {'rating': 320,  'conclusion': 321},
        'VAP-B4.1':    {'rating': 325,  'conclusion': 326},
        'VAP-B5.1':    {'rating': 330,  'conclusion': 331},
        'VAP-B6.1':    {'rating': 335,  'conclusion': 336},
        'VAP-B7.1':    {'rating': 340,  'conclusion': 341},
        'VAP-B7.2':    {'rating': 345,  'conclusion': 346},
        'VAP-B.M.1.1': {'rating': 350,  'conclusion': 351},
        'VAP-B.M.1.2': {'rating': 355,  'conclusion': 356},
        'VAP-B.M.2.1': {'rating': 360,  'conclusion': 361},
        'VAP-B.M.2.2': {'rating': 365,  'conclusion': 366},
        'VAP-B.M.2.3': {'rating': 370,  'conclusion': 371},
        'VAP-B.M.3.1': {'rating': 375,  'conclusion': 376},
        'VAP-B.M.3.2': {'rating': 380,  'conclusion': 381},
        'VAP-B.M.4.1': {'rating': 385,  'conclusion': 386},
        'VAP-B.M.4.2': {'rating': 390,  'conclusion': 391},
        'VAP-B.M.4.3': {'rating': 395,  'conclusion': 396},
        'VAP-C1.1':    {'rating': 400,  'conclusion': 401},
        'VAP-C2.1':    {'rating': 405,  'conclusion': 406},
        'VAP-C3.1':    {'rating': 410,  'conclusion': 411},
        'VAP-C4.1':    {'rating': 415,  'conclusion': 416},
        'VAP-C4.2':    {'rating': 420,  'conclusion': 421},
        'VAP-C5.1':    {'rating': 425,  'conclusion': 426},
        'VAP-C6.1':    {'rating': 430,  'conclusion': 431},
        'VAP-C.M.1.1': {'rating': 435,  'conclusion': 436},
        'VAP-C.M.1.2': {'rating': 440,  'conclusion': 441},
        'VAP-C.M.2.1': {'rating': 445,  'conclusion': 446},
        'VAP-C.M.2.2': {'rating': 450,  'conclusion': 451},
        'VAP-C.M.2.3': {'rating': 455,  'conclusion': 456},
        'VAP-C.M.3.1': {'rating': 460,  'conclusion': 461},
        'VAP-C.M.3.2': {'rating': 465,  'conclusion': 466},
        'VAP-C.M.4.1': {'rating': 470,  'conclusion': 471},
        'VAP-C.M.4.2': {'rating': 475,  'conclusion': 476},
        'VAP-C.M.4.3': {'rating': 480,  'conclusion': 481},
        'VAP-D1.1':    {'rating': 485,  'conclusion': 486},
        'VAP-D2.1':    {'rating': 490,  'conclusion': 491},
        'VAP-D3.1':    {'rating': 495,  'conclusion': 496},
        'VAP-D4.1':    {'rating': 500,  'conclusion': 501},
        'VAP-D5.1':    {'rating': 505,  'conclusion': 506},
        'VAP-D6.1':    {'rating': 510,  'conclusion': 511},
        'VAP-D.M.1.1': {'rating': 515,  'conclusion': 516},
        'VAP-D.M.1.2': {'rating': 520,  'conclusion': 521},
        'VAP-D.M.2.1': {'rating': 525,  'conclusion': 526},
        'VAP-D.M.2.2': {'rating': 530,  'conclusion': 531},
        'VAP-D.M.2.3': {'rating': 535,  'conclusion': 536},
        'VAP-D.M.3.1': {'rating': 540,  'conclusion': 541},
        'VAP-D.M.3.2': {'rating': 545,  'conclusion': 546},
        'VAP-D.M.4.1': {'rating': 550,  'conclusion': 551},
        'VAP-D.M.4.2': {'rating': 555,  'conclusion': 556},
        'VAP-D.M.4.3': {'rating': 560,  'conclusion': 561},
        'VAP-E1.1':    {'rating': 565,  'conclusion': 566},
        'VAP-E2.1':    {'rating': 570,  'conclusion': 571},
        'VAP-E3.1':    {'rating': 575,  'conclusion': 576},
        'VAP-E4.1':    {'rating': 580,  'conclusion': 581},
        'VAP-E4.2':    {'rating': 585,  'conclusion': 586},
        'VAP-E4.3':    {'rating': 590,  'conclusion': 591},
        'VAP-E4.4':    {'rating': 595,  'conclusion': 596},
    }

    DETAILED_FINDINGS_MAP = {
        'VAP-A1.1':    {'rating': 640,  'conclusion': 641,
                        'data_points': 642},
        'VAP-A1.2':    {'rating': 645,  'conclusion': 646,
                        'data_points': 647},
        'VAP-A1.3':    {'rating': 650,  'conclusion': 651,
                        'data_points': 652},
        'VAP-A2.1':    {'rating': 655,  'conclusion': 656,
                        'data_points': 657},
        'VAP-A2.2':    {'rating': 660,  'conclusion': 661,
                        'data_points': 662},
        'VAP-A2.3':    {'rating': 665,  'conclusion': 666,
                        'data_points': 667},
        'VAP-A3.1':    {'rating': 670,  'conclusion': 671,
                        'data_points': 672},
        'VAP-A3.2':    {'rating': 675,  'conclusion': 676,
                        'data_points': 677},
        'VAP-A3.3':    {'rating': 680,  'conclusion': 681,
                        'data_points': 682},
        'VAP-A4.1':    {'rating': 685,  'conclusion': 686,
                        'data_points': 687},
        'VAP-A4.2':    {'rating': 690,  'conclusion': 691,
                        'data_points': 692},
        'VAP-A4.3':    {'rating': 695,  'conclusion': 696,
                        'data_points': 697},
        'VAP-A5.1':    {'rating': 700,  'conclusion': 701,
                        'data_points': 702},
        'VAP-A5.2':    {'rating': 705,  'conclusion': 706,
                        'data_points': 707},
        'VAP-A5.3':    {'rating': 710,  'conclusion': 711,
                        'data_points': 712},
        'VAP-A5.4':    {'rating': 715,  'conclusion': 716,
                        'data_points': 717},
        'VAP-A6.1':    {'rating': 720,  'conclusion': 721,
                        'data_points': 722},
        'VAP-A6.2':    {'rating': 725,  'conclusion': 726,
                        'data_points': 727},
        'VAP-A6.3':    {'rating': 730,  'conclusion': 731,
                        'data_points': 732},
        'VAP-A.M.1.1': {'rating': 735,  'conclusion': 736,
                        'data_points': 737},
        'VAP-A.M.1.2': {'rating': 740,  'conclusion': 741,
                        'data_points': 742},
        'VAP-A.M.2.1': {'rating': 745,  'conclusion': 746,
                        'data_points': 747},
        'VAP-A.M.2.2': {'rating': 750,  'conclusion': 751,
                        'data_points': 752},
        'VAP-A.M.2.3': {'rating': 755,  'conclusion': 756,
                        'data_points': 757},
        'VAP-A.M.3.1': {'rating': 760,  'conclusion': 761,
                        'data_points': 762},
        'VAP-A.M.3.2': {'rating': 765,  'conclusion': 766,
                        'data_points': 767},
        'VAP-A.M.4.1': {'rating': 770,  'conclusion': 771,
                        'data_points': 772},
        'VAP-A.M.4.2': {'rating': 775,  'conclusion': 776,
                        'data_points': 777},
        'VAP-A.M.4.3': {'rating': 780,  'conclusion': 781,
                        'data_points': 782},
        'VAP-B1.1':    {'rating': 785,  'conclusion': 786,
                        'data_points': 787},
        'VAP-B1.2':    {'rating': 790,  'conclusion': 791,
                        'data_points': 792},
        'VAP-B1.3':    {'rating': 795,  'conclusion': 796,
                        'data_points': 797},
        'VAP-B2.1':    {'rating': 800,  'conclusion': 801,
                        'data_points': 802},
        'VAP-B2.2':    {'rating': 805,  'conclusion': 806,
                        'data_points': 807},
        'VAP-B2.3':    {'rating': 810,  'conclusion': 811,
                        'data_points': 812},
        'VAP-B2.4':    {'rating': 815,  'conclusion': 816,
                        'data_points': 817},
        'VAP-B3.1':    {'rating': 820,  'conclusion': 821,
                        'data_points': 822},
        'VAP-B3.2':    {'rating': 825,  'conclusion': 826,
                        'data_points': 827},
        'VAP-B4.1':    {'rating': 830,  'conclusion': 831,
                        'data_points': 832},
        'VAP-B5.1':    {'rating': 835,  'conclusion': 836,
                        'data_points': 837},
        'VAP-B6.1':    {'rating': 840,  'conclusion': 841,
                        'data_points': 842},
        'VAP-B7.1':    {'rating': 845,  'conclusion': 846,
                        'data_points': 847},
        'VAP-B7.2':    {'rating': 850,  'conclusion': 851,
                        'data_points': 852},
        'VAP-B.M.1.1': {'rating': 855,  'conclusion': 856,
                        'data_points': 857},
        'VAP-B.M.1.2': {'rating': 860,  'conclusion': 861,
                        'data_points': 862},
        'VAP-B.M.2.1': {'rating': 865,  'conclusion': 866,
                        'data_points': 867},
        'VAP-B.M.2.2': {'rating': 870,  'conclusion': 871,
                        'data_points': 872},
        'VAP-B.M.2.3': {'rating': 875,  'conclusion': 876,
                        'data_points': 877},
        'VAP-B.M.3.1': {'rating': 880,  'conclusion': 881,
                        'data_points': 882},
        'VAP-B.M.3.2': {'rating': 885,  'conclusion': 886,
                        'data_points': 887},
        'VAP-B.M.4.1': {'rating': 890,  'conclusion': 891,
                        'data_points': 892},
        'VAP-B.M.4.2': {'rating': 895,  'conclusion': 896,
                        'data_points': 897},
        'VAP-B.M.4.3': {'rating': 900,  'conclusion': 901,
                        'data_points': 902},
        'VAP-C1.1':    {'rating': 905,  'conclusion': 906,
                        'data_points': 907},
        'VAP-C2.1':    {'rating': 910,  'conclusion': 911,
                        'data_points': 912},
        'VAP-C3.1':    {'rating': 915,  'conclusion': 916,
                        'data_points': 917},
        'VAP-C4.1':    {'rating': 920,  'conclusion': 921,
                        'data_points': 922},
        'VAP-C4.2':    {'rating': 925,  'conclusion': 926,
                        'data_points': 927},
        'VAP-C5.1':    {'rating': 930,  'conclusion': 931,
                        'data_points': 932},
        'VAP-C6.1':    {'rating': 935,  'conclusion': 936,
                        'data_points': 937},
        'VAP-C.M.1.1': {'rating': 940,  'conclusion': 941,
                        'data_points': 942},
        'VAP-C.M.1.2': {'rating': 945,  'conclusion': 946,
                        'data_points': 947},
        'VAP-C.M.2.1': {'rating': 950,  'conclusion': 951,
                        'data_points': 952},
        'VAP-C.M.2.2': {'rating': 955,  'conclusion': 956,
                        'data_points': 957},
        'VAP-C.M.2.3': {'rating': 960,  'conclusion': 961,
                        'data_points': 962},
        'VAP-C.M.3.1': {'rating': 965,  'conclusion': 966,
                        'data_points': 967},
        'VAP-C.M.3.2': {'rating': 970,  'conclusion': 971,
                        'data_points': 972},
        'VAP-C.M.4.1': {'rating': 975,  'conclusion': 976,
                        'data_points': 977},
        'VAP-C.M.4.2': {'rating': 980,  'conclusion': 981,
                        'data_points': 982},
        'VAP-C.M.4.3': {'rating': 985,  'conclusion': 986,
                        'data_points': 987},
        'VAP-D1.1':    {'rating': 990,  'conclusion': 991,
                        'data_points': 992},
        'VAP-D2.1':    {'rating': 995,  'conclusion': 996,
                        'data_points': 997},
        'VAP-D3.1':    {'rating': 1000, 'conclusion': 1001,
                        'data_points': 1002},
        'VAP-D4.1':    {'rating': 1005, 'conclusion': 1006,
                        'data_points': 1007},
        'VAP-D5.1':    {'rating': 1010, 'conclusion': 1011,
                        'data_points': 1012},
        'VAP-D6.1':    {'rating': 1015, 'conclusion': 1016,
                        'data_points': 1017},
        'VAP-D.M.1.1': {'rating': 1020, 'conclusion': 1021,
                        'data_points': 1022},
        'VAP-D.M.1.2': {'rating': 1025, 'conclusion': 1026,
                        'data_points': 1027},
        'VAP-D.M.2.1': {'rating': 1030, 'conclusion': 1031,
                        'data_points': 1032},
        'VAP-D.M.2.2': {'rating': 1035, 'conclusion': 1036,
                        'data_points': 1037},
        'VAP-D.M.2.3': {'rating': 1040, 'conclusion': 1041,
                        'data_points': 1042},
        'VAP-D.M.3.1': {'rating': 1045, 'conclusion': 1046,
                        'data_points': 1047},
        'VAP-D.M.3.2': {'rating': 1050, 'conclusion': 1051,
                        'data_points': 1052},
        'VAP-D.M.4.1': {'rating': 1055, 'conclusion': 1056,
                        'data_points': 1057},
        'VAP-D.M.4.2': {'rating': 1060, 'conclusion': 1061,
                        'data_points': 1062},
        'VAP-D.M.4.3': {'rating': 1065, 'conclusion': 1066,
                        'data_points': 1067},
        'VAP-E1.1':    {'rating': 1070, 'conclusion': 1071,
                        'data_points': 1072},
        'VAP-E2.1':    {'rating': 1075, 'conclusion': 1076,
                        'data_points': 1077},
        'VAP-E3.1':    {'rating': 1080, 'conclusion': 1081,
                        'data_points': 1082},
        'VAP-E4.1':    {'rating': 1085, 'conclusion': 1086,
                        'data_points': 1087},
        'VAP-E4.2':    {'rating': 1090, 'conclusion': 1091,
                        'data_points': 1092},
        'VAP-E4.3':    {'rating': 1095, 'conclusion': 1096,
                        'data_points': 1097},
        'VAP-E4.4':    {'rating': 1100, 'conclusion': 1101,
                        'data_points': 1102},
    }

    INFO_MAP = {
        'VAP-Info1.1':   1105, 'VAP-Info1.2':   1110,
        'VAP-Info1.3':   1115, 'VAP-Info1.3a':  1120,
        'VAP-Info2.1':   1125, 'VAP-Info2.2':   1130,
        'VAP-Info2.3':   1135, 'VAP-Info2.3a':  1140,
        'VAP-Info2.3b':  1145,
        'VAP-Info3.1':   1150, 'VAP-Info3.2':   1155,
        'VAP-Info3.3':   1160, 'VAP-Info3.4':   1165,
        'VAP-Info3.5':   1170, 'VAP-Info3.6':   1175,
        'VAP-Info3.7':   1180, 'VAP-Info3.8':   1185,
        'VAP-Info3.9':   1190, 'VAP-Info3.10':  1195,
        'VAP-Info4.1':   1200, 'VAP-Info4.2':   1205,
        'VAP-Info4.3':   1210, 'VAP-Info4.4':   1215,
        'VAP-Info4.5':   1220,
        'VAP-Info5.1':   1405, 'VAP-Info5.2':   1410,
        'VAP-Info5.3':   1415, 'VAP-Info5.4':   1420,
        'VAP-Info6.1':   1430, 'VAP-Info6.2':   1435,
        'VAP-Info6.3':   1440, 'VAP-Info6.4':   1445,
        'VAP-Info6.5':   1450, 'VAP-Info6.6':   1455,
        'VAP-Info6.7':   1460, 'VAP-Info6.8':   1465,
        'VAP-Info6.9':   1470, 'VAP-Info6.10':  1475,
        'VAP-Info7.0':   1480, 'VAP-Info8.0':   1485,
        'VAP-Info9.0':   1490,
        'VAP-Info17.1':  1520, 'VAP-Info17.2':  1525,
        'VAP-Info17.3':  1530, 'VAP-Info17.4':  1535,
        'VAP-Info17.5':  1540, 'VAP-Info17.6':  1545,
        'VAP-Info17.7':  1550, 'VAP-Info17.8':  1555,
        'VAP-Info17.9':  1560, 'VAP-Info17.10': 1565,
        'VAP-Info18.1':  1570,
        'VAP-Info19.1':  1575, 'VAP-Info19.2':  1580,
        'VAP-Info19.3':  1585, 'VAP-Info19.4':  1590,
        'VAP-Info19.5':  1595, 'VAP-Info19.6':  1600,
        'VAP-Info19.7':  1605,
    }

    INFO_DETAILS_MAP = {
        'VAP-Info1.1':   1608, 'VAP-Info1.2':   1609,
        'VAP-Info1.3':   1610, 'VAP-Info1.3a':  1611,
        'VAP-Info2.1':   1612, 'VAP-Info2.2':   1613,
        'VAP-Info2.3':   1614, 'VAP-Info2.3a':  1615,
        'VAP-Info2.3b':  1616,
        'VAP-Info3.1':   1617, 'VAP-Info3.2':   1618,
        'VAP-Info3.3':   1619, 'VAP-Info3.4':   1620,
        'VAP-Info3.5':   1621, 'VAP-Info3.6':   1622,
        'VAP-Info3.7':   1623, 'VAP-Info3.8':   1624,
        'VAP-Info3.9':   1625, 'VAP-Info3.10':  1626,
        'VAP-Info4.1':   1627, 'VAP-Info4.2':   1628,
        'VAP-Info4.3':   1629, 'VAP-Info4.4':   1630,
        'VAP-Info4.5':   1631,
        'VAP-Info5.1':   1668, 'VAP-Info5.2':   1669,
        'VAP-Info5.3':   1670, 'VAP-Info5.4':   1671,
        'VAP-Info5.5':   1672,
        'VAP-Info6.1':   1673, 'VAP-Info6.2':   1674,
        'VAP-Info6.3':   1675, 'VAP-Info6.4':   1676,
        'VAP-Info6.5':   1677, 'VAP-Info6.6':   1678,
        'VAP-Info6.7':   1679, 'VAP-Info6.8':   1680,
        'VAP-Info6.9':   1681, 'VAP-Info6.10':  1682,
        'VAP-Info7.0':   1683, 'VAP-Info8.0':   1684,
        'VAP-Info9.0':   1685,
        'VAP-Info17.1':  1691, 'VAP-Info17.2':  1692,
        'VAP-Info17.3':  1693, 'VAP-Info17.4':  1694,
        'VAP-Info17.5':  1695, 'VAP-Info17.6':  1696,
        'VAP-Info17.7':  1697, 'VAP-Info17.8':  1698,
        'VAP-Info17.9':  1699, 'VAP-Info17.10': 1700,
        'VAP-Info18.1':  1701,
        'VAP-Info19.1':  1702, 'VAP-Info19.2':  1703,
        'VAP-Info19.3':  1704, 'VAP-Info19.4':  1705,
        'VAP-Info19.5':  1706, 'VAP-Info19.6':  1707,
        'VAP-Info19.7':  1708,
    }

    def __init__(self, merged_data, template_path=None,
                 progress_callback=None, log_callback=None):
        self.data              = merged_data
        self.template_path     = template_path
        self.key_to_row        = {}
        self.progress_callback = progress_callback or (lambda p, m: None)
        self.log_callback      = log_callback      or (lambda m: None)
        self.cells_written     = 0
        self.failed_writes     = []

    def _log(self, msg):
        logger.info(msg)
        self.log_callback(msg)

    def _progress(self, pct, msg=""):
        self.progress_callback(pct, msg)

    def _is_blocked(self, key_int: int) -> bool:
        return self._BLOCKED_MIN <= key_int <= self._BLOCKED_MAX

    # ----------------------------------------------------------------
    def write_output(self, output_path):
        if self.template_path and os.path.exists(self.template_path):
            self._write_to_template(output_path)
        else:
            self._write_standalone(output_path)
        return self.cells_written

    # ----------------------------------------------------------------
    def _clean_value(self, value):
        if not isinstance(value, str):
            return value
        value = value.strip()
        if len(value) >= 2 and value[0] == '"' and value[-1] == '"':
            value = value[1:-1].strip()
        if len(value) >= 2 and value[0] == "'" and value[-1] == "'":
            value = value[1:-1].strip()
        if value.endswith('%'):
            c = value[:-1].strip()
            try:
                return float(c) if '.' in c else int(c)
            except ValueError:
                pass
        if (value and '/' not in value and '%' not in value
                and ' ' not in value):
            c = value.lstrip('-')
            if c and all(ch in '0123456789.' for ch in c):
                try:
                    return float(value) if '.' in value else int(value)
                except (ValueError, AttributeError):
                    pass
        return value

    # ----------------------------------------------------------------
    def _write_value(self, ws, key, value, col):
        """Write value to template, honouring the blocked range."""
        ks = str(key)
        try:
            ki = int(ks)
            if self._is_blocked(ki):
                return False
        except ValueError:
            pass
        if ks in self.key_to_row:
            ws.cell(
                row=self.key_to_row[ks], column=col,
                value=self._clean_value(value)
            )
            self.cells_written += 1
            return True
        self.failed_writes.append(ks)
        return False

    # ----------------------------------------------------------------
    def _build_key_row_map(self, ws):
        for row in range(1, ws.max_row + 1):
            kv = ws.cell(row=row, column=1).value
            if kv is not None:
                self.key_to_row[str(kv)] = row
        self._log(
            f"Key-to-row map: {len(self.key_to_row)} entries"
        )

    # ----------------------------------------------------------------
    def _write_to_template(self, output_path):
        self._log(f"Loading template: {self.template_path}")
        self._progress(91, "Loading template...")
        wb = openpyxl.load_workbook(self.template_path)
        ws = wb.active
        self._build_key_row_map(ws)
        self._progress(93, "Writing data...")
        col = 8
        for key in self.data:
            if not key.startswith('_') and key != '8_header':
                self._write_value(ws, key, self.data[key], col)
        self._progress(95, "Writing findings...")
        self._write_findings(ws, col)
        self._progress(97, "Writing VAP-Info...")
        self._write_info(ws, col)
        if self.failed_writes:
            self._log(
                f"WARNING: {len(self.failed_writes)} failed keys"
            )
        self._progress(98, "Saving...")
        wb.save(output_path)
        self._log(
            f"Saved: {output_path} ({self.cells_written} cells)"
        )

    # ----------------------------------------------------------------
    def _write_standalone(self, output_path):
        self._log("Creating standalone Excel...")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "RBA Audit Data"
        headers = [
            'Key', 'Section', 'Subsection', 'Reference',
            'Data Field', 'Data Field Detail',
            'Answer Type', 'Answer',
        ]
        hf = PatternFill(
            start_color='1F4E79', end_color='1F4E79',
            fill_type='solid'
        )
        for c, h in enumerate(headers, 1):
            cell      = ws.cell(row=1, column=c, value=h)
            cell.fill = hf
            cell.font = Font(bold=True, color='FFFFFF', size=11)
        row = 2
        for key in sorted(
            self.data.keys(),
            key=lambda x: (not x.startswith('M'),
                           x.startswith('_'), x),
        ):
            if key.startswith('_'):
                continue
            ws.cell(row=row, column=1, value=key)
            ws.cell(row=row, column=8,
                    value=self._clean_value(self.data[key]))
            row += 1
        ws.column_dimensions['H'].width = 65
        wb.save(output_path)

    # ----------------------------------------------------------------
    def _fill_nc_metadata(self, ws, rk, vap_ref, finding=None):
        rks = str(rk)
        if rks not in self.key_to_row:
            return
        rr = self.key_to_row[rks]
        h  = 8
        if rr - 3 > 0 and not ws.cell(row=rr-3, column=h).value:
            v = ws.cell(row=rr-3, column=4).value or vap_ref
            ws.cell(row=rr-3, column=h, value=v)
            self.cells_written += 1
        if rr - 2 > 0 and not ws.cell(row=rr-2, column=h).value:
            v = (ws.cell(row=rr-2, column=3).value
                 or ws.cell(row=rr, column=3).value)
            if v:
                ws.cell(row=rr-2, column=h, value=v)
                self.cells_written += 1
        if rr - 1 > 0 and not ws.cell(row=rr-1, column=h).value:
            v = ws.cell(row=rr-1, column=5).value
            if not v and finding and finding.get('question_text'):
                v = finding['question_text']
            if v:
                ws.cell(row=rr-1, column=h, value=v)
                self.cells_written += 1

    # ----------------------------------------------------------------
    def _fill_detailed_metadata(self, ws, rk, vap_ref, finding=None):
        rks = str(rk)
        if rks not in self.key_to_row:
            return
        rr = self.key_to_row[rks]
        h  = 8
        if rr - 2 > 0 and not ws.cell(row=rr-2, column=h).value:
            v = (ws.cell(row=rr-2, column=4).value
                 or ws.cell(row=rr, column=4).value
                 or vap_ref)
            ws.cell(row=rr-2, column=h, value=v)
            self.cells_written += 1
        if rr - 1 > 0 and not ws.cell(row=rr-1, column=h).value:
            v = ws.cell(row=rr-1, column=5).value
            if not v and finding and finding.get('question_text'):
                v = finding['question_text']
            if v:
                ws.cell(row=rr-1, column=h, value=v)
                self.cells_written += 1

    # ----------------------------------------------------------------
    def _write_findings(self, ws, col):
        nc  = self.data.get('_nc_findings',       {})
        det = self.data.get('_detailed_findings', {})

        for vr, f in nc.items():
            if vr in self.NC_FINDINGS_MAP:
                km = self.NC_FINDINGS_MAP[vr]
                self._write_value(
                    ws, str(km['rating']),
                    f.get('rating', ''), col)


        for vr, f in det.items():
            if vr in self.DETAILED_FINDINGS_MAP:
                km = self.DETAILED_FINDINGS_MAP[vr]
                self._write_value(
                    ws, str(km['rating']),
                    f.get('rating', ''), col)
                self._write_value(
                    ws, str(km['conclusion']),
                    f.get('conclusion', ''), col)
                self._fill_detailed_metadata(ws, km['rating'], vr, f)
                dp = f.get('data_points', [])
                if dp:
                    raw_dp = ' | '.join(dp)
                    if str(km['data_points']) == '1102':
                        raw_dp = post_process_key_1102(raw_dp)
                    self._write_value(
                        ws, str(km['data_points']), raw_dp, col)

    # ----------------------------------------------------------------
    def _write_info(self, ws, col):
        """
        Write VAP-Info values to Excel.
        INFO_MAP keys (1105-1605) are inside the blocked range
        1103-1607 so _write_value silently skips them.
        INFO_DETAILS_MAP keys (1608+) are the real write targets.
        """
        written_count  = 0
        notfound_count = 0

        all_info_refs = set(self.INFO_MAP.keys()) | set(
            self.INFO_DETAILS_MAP.keys()
        )

        for ref in sorted(all_info_refs):
            v = self.data.get(f'_info_{ref}', '')
            if not v:
                continue

            # INFO_MAP write - blocked by _write_value (1103-1607)
            if ref in self.INFO_MAP:
                self._write_value(
                    ws, str(self.INFO_MAP[ref]), v, col
                )

            # INFO_DETAILS_MAP write - real target (1608+)
            if ref in self.INFO_DETAILS_MAP:
                target_key = self.INFO_DETAILS_MAP[ref]
                success = self._write_value(
                    ws, str(target_key), v, col
                )
                if success:
                    written_count += 1
                    self._log(
                        f"  VAP-Info: {ref} -> "
                        f"key {target_key} = {str(v)[:60]}"
                    )
                else:
                    notfound_count += 1
                    self._log(
                        f"  VAP-Info key not in template: "
                        f"{ref} -> key {target_key}"
                    )

        self._log(
            f"VAP-Info write complete: "
            f"{written_count} written, "
            f"{notfound_count} key not in template"
        )


# ====================================================================
#  DATA MERGER
# ====================================================================
def merge_data(qs_data, rba_data, log_fn=None):
    log = log_fn or (lambda m: None)
    merged = dict(qs_data)
    rba_graph_keys = set()
    for i in range(39, 43):
        rba_graph_keys.add(str(i))
    for i in range(88, 128):
        rba_graph_keys.add(str(i))
    for i in range(128, 132):
        rba_graph_keys.add(str(i))

    rba_applied      = 0
    rba_info_applied = 0
    for key, val in rba_data.items():
        if not val:
            continue
        if str(key) in rba_graph_keys:
            merged[str(key)] = val
            rba_applied += 1
        elif key.startswith('_info_'):
            merged[key] = val
            rba_info_applied += 1
        elif str(key) not in merged:
            merged[str(key)] = val
            rba_applied += 1

    # ── Override conclusion/data_points from real RBA PDF ──
    rba_findings = rba_data.get('_rba_findings', {})
    det = merged.get('_detailed_findings', {})
    overridden = 0
    for ref, rba_f in rba_findings.items():
        if ref in det:
            if rba_f.get('conclusion'):
                det[ref]['conclusion'] = rba_f['conclusion']
            if rba_f.get('data_points'):
                det[ref]['data_points'] = rba_f['data_points']
            overridden += 1

    log(f"Merge: QS={len(qs_data)}, RBA={len(rba_data)}")
    log(f"  RBA graph: {rba_applied}, RBA info: {rba_info_applied}")
    log(f"  RBA findings override: {overridden} refs (conclusion+DPs from real PDF)")
    log(f"  Total: {len(merged)}")
    return merged


# ====================================================================
#  GUI APPLICATION
# ====================================================================

class RBAExtractorApp(ctk.CTk):

    def __init__(self):
        super().__init__()
        self.title("RBA VAP Audit - Dual PDF to Excel Mapper")
        self.geometry("950x820")
        self.minsize(850, 700)
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")
        self.qs_pdf_path    = ctk.StringVar()
        self.rba_pdf_path   = ctk.StringVar()
        self.template_path  = ctk.StringVar()
        self.output_folder  = ctk.StringVar(
            value=str(Path.home() / "Desktop")
        )
        self.output_filename = ctk.StringVar(
            value="RBA_Audit_Output.xlsx"
        )
        self.is_processing  = False
        self._build_ui()

    # ----------------------------------------------------------------
    def _build_ui(self):
        main = ctk.CTkFrame(self, fg_color="transparent")
        main.pack(fill="both", expand=True, padx=20, pady=15)

        tf = ctk.CTkFrame(main, fg_color="#1a1a2e", corner_radius=12)
        tf.pack(fill="x", pady=(0, 12))
        ctk.CTkLabel(
            tf, text="RBA VAP Audit - Dual PDF Extractor",
            font=ctk.CTkFont(size=22, weight="bold"),
            text_color="#00d4ff",
        ).pack(pady=(15, 2))
        ctk.CTkLabel(
            tf,
            text="QS PDF = Findings Data | RBA PDF = Graphs + VAP-Info",
            font=ctk.CTkFont(size=12), text_color="#888888",
        ).pack(pady=(0, 12))

        ff = ctk.CTkFrame(main, corner_radius=10)
        ff.pack(fill="x", pady=(0, 8))
        ctk.CTkLabel(
            ff, text="INPUT FILES",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#00d4ff",
        ).pack(anchor="w", padx=15, pady=(12, 8))
        self._file_row(ff, "QuickSuite PDF  *",
                       self.qs_pdf_path,   self._browse_qs,
                       "QS report with findings data...")
        self._file_row(ff, "RBA PDF Report  *",
                       self.rba_pdf_path,  self._browse_rba,
                       "RBA report with graphs + VAP-Info...")
        self._file_row(ff, "Excel Template (opt)",
                       self.template_path, self._browse_tmpl,
                       "Excel template file...")
        ctk.CTkFrame(ff, height=6, fg_color="transparent").pack()

        of = ctk.CTkFrame(main, corner_radius=10)
        of.pack(fill="x", pady=(0, 8))
        ctk.CTkLabel(
            of, text="OUTPUT",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#00d4ff",
        ).pack(anchor="w", padx=15, pady=(12, 8))
        self._file_row(of, "Output Folder",
                       self.output_folder, self._browse_out,
                       is_folder=True)
        fr = ctk.CTkFrame(of, fg_color="transparent")
        fr.pack(fill="x", padx=15, pady=(0, 12))
        ctk.CTkLabel(
            fr, text="Filename:", width=160, anchor="w"
        ).pack(side="left")
        ctk.CTkEntry(
            fr, textvariable=self.output_filename, height=36
        ).pack(side="left", fill="x", expand=True)

        pf = ctk.CTkFrame(main, corner_radius=10)
        pf.pack(fill="x", pady=(0, 8))
        ph = ctk.CTkFrame(pf, fg_color="transparent")
        ph.pack(fill="x", padx=15, pady=(12, 6))
        self.status_lbl = ctk.CTkLabel(
            ph, text="Ready", text_color="#aaaaaa"
        )
        self.status_lbl.pack(side="left")
        self.pct_lbl = ctk.CTkLabel(
            ph, text="0%",
            font=ctk.CTkFont(weight="bold"), text_color="#00d4ff",
        )
        self.pct_lbl.pack(side="right")
        self.pbar = ctk.CTkProgressBar(
            pf, height=20, corner_radius=8
        )
        self.pbar.pack(fill="x", padx=15, pady=(0, 4))
        self.pbar.set(0)

        sf = ctk.CTkFrame(pf, fg_color="transparent")
        sf.pack(fill="x", padx=15, pady=(0, 10))
        self.stats = {}
        for n, c in [
            ("QS Pages",  "#4fc3f7"), ("RBA Pages", "#81c784"),
            ("Findings",  "#ffb74d"), ("Cells",     "#ce93d8"),
        ]:
            f = ctk.CTkFrame(sf, fg_color="transparent")
            f.pack(side="left", expand=True)
            ctk.CTkLabel(
                f, text=n,
                font=ctk.CTkFont(size=10), text_color="#888",
            ).pack()
            lbl = ctk.CTkLabel(
                f, text="--",
                font=ctk.CTkFont(size=16, weight="bold"),
                text_color=c,
            )
            lbl.pack()
            self.stats[n] = lbl

        bf = ctk.CTkFrame(main, fg_color="transparent")
        bf.pack(fill="x", pady=(0, 8))
        self.ext_btn = ctk.CTkButton(
            bf, text="Extract & Generate Excel",
            font=ctk.CTkFont(size=15, weight="bold"),
            height=48, corner_radius=10,
            fg_color="#0066cc", hover_color="#0052a3",
            command=self._start,
        )
        self.ext_btn.pack(
            side="left", expand=True, fill="x", padx=(0, 5)
        )
        self.open_btn = ctk.CTkButton(
            bf, text="Open Output",
            height=48, width=140, corner_radius=10,
            fg_color="#2e7d32", hover_color="#1b5e20",
            state="disabled", command=self._open_output,
        )
        self.open_btn.pack(side="left", padx=(5, 0))

        lf = ctk.CTkFrame(main, corner_radius=10)
        lf.pack(fill="both", expand=True)
        ctk.CTkLabel(
            lf, text="PROCESSING LOG",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#00d4ff",
        ).pack(anchor="w", padx=15, pady=(10, 5))
        self.log_box = ctk.CTkTextbox(
            lf, font=ctk.CTkFont(size=11, family="Consolas"),
            height=100, corner_radius=6,
            fg_color="#0d1117", text_color="#c9d1d9",
        )
        self.log_box.pack(
            fill="both", expand=True, padx=15, pady=(0, 12)
        )

    # ----------------------------------------------------------------
    def _file_row(self, parent, label, var, cmd,
                  placeholder="", is_folder=False):
        r = ctk.CTkFrame(parent, fg_color="transparent")
        r.pack(fill="x", padx=15, pady=(0, 6))
        ctk.CTkLabel(
            r, text=label, width=160, anchor="w"
        ).pack(side="left")
        ctk.CTkEntry(
            r, textvariable=var,
            placeholder_text=placeholder, height=34,
        ).pack(side="left", fill="x", expand=True, padx=(0, 8))
        ctk.CTkButton(
            r, text="Browse", width=80, height=34,
            corner_radius=6, command=cmd,
        ).pack(side="left")

    def _browse_qs(self):
        p = filedialog.askopenfilename(
            title="Select QuickSuite PDF",
            filetypes=[("PDF", "*.pdf")],
        )
        if p:
            self.qs_pdf_path.set(p)
            self.output_filename.set(
                f"{Path(p).stem}_extracted.xlsx"
            )
            self._logm(f"QS PDF: {Path(p).name}")

    def _browse_rba(self):
        p = filedialog.askopenfilename(
            title="Select RBA PDF Report",
            filetypes=[("PDF", "*.pdf")],
        )
        if p:
            self.rba_pdf_path.set(p)
            self._logm(f"RBA PDF: {Path(p).name}")

    def _browse_tmpl(self):
        p = filedialog.askopenfilename(
            title="Select Template",
            filetypes=[("Excel", "*.xlsx")],
        )
        if p:
            self.template_path.set(p)
            self._logm(f"Template: {Path(p).name}")

    def _browse_out(self):
        p = filedialog.askdirectory()
        if p:
            self.output_folder.set(p)

    def _logm(self, msg):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_box.insert("end", f"[{ts}] {msg}\n")
        self.log_box.see("end")

    def _uprog(self, pct, msg=""):
        self.pbar.set(pct / 100)
        self.pct_lbl.configure(text=f"{pct}%")
        if msg:
            self.status_lbl.configure(text=msg)

    def _ustat(self, name, val):
        if name in self.stats:
            self.stats[name].configure(text=str(val))

    # ----------------------------------------------------------------
    def _start(self):
        if not self.qs_pdf_path.get():
            messagebox.showwarning(
                "Missing", "Select QuickSuite PDF."
            )
            return
        if not self.rba_pdf_path.get():
            messagebox.showwarning(
                "Missing", "Select RBA PDF Report."
            )
            return
        if not os.path.exists(self.qs_pdf_path.get()):
            messagebox.showerror("Error", "QS PDF not found.")
            return
        if not os.path.exists(self.rba_pdf_path.get()):
            messagebox.showerror("Error", "RBA PDF not found.")
            return
        od = self.output_folder.get()
        if not os.path.isdir(od):
            messagebox.showerror("Error", "Output folder invalid.")
            return
        self.output_path = os.path.join(
            od, self.output_filename.get()
        )
        self.is_processing = True
        self.ext_btn.configure(
            state="disabled", text="Processing..."
        )
        self.open_btn.configure(state="disabled")
        self.log_box.delete("1.0", "end")
        self.pbar.set(0)
        for n in self.stats:
            self._ustat(n, "--")
        threading.Thread(target=self._run, daemon=True).start()

    # ----------------------------------------------------------------
    def _run(self):
        try:
            t0 = time.time()

            def prog(p, m=""):
                self.after(0, self._uprog, p, m)

            def log(m):
                self.after(0, self._logm, m)

            log("=== Phase 1: RBA PDF (Graphs + VAP-Info) ===")
            rba_ext = RBAPDFGraphExtractor(
                self.rba_pdf_path.get(),
                progress_callback=prog, log_callback=log,
            )
            rba_data = rba_ext.extract_all()
            self.after(0, self._ustat, "RBA Pages",
                       len(rba_ext.pages_text))

            log("=== Phase 2: QuickSuite PDF (Findings) ===")
            qs_ext = QSPDFExtractor(
                self.qs_pdf_path.get(),
                progress_callback=prog, log_callback=log,
            )
            qs_data = qs_ext.extract_all()
            self.after(0, self._ustat, "QS Pages",
                       len(qs_ext.pages_text))
            dc = len(qs_data.get('_detailed_findings', {}))
            self.after(0, self._ustat, "Findings", dc)

            log("=== Phase 3: Merging Data ===")
            prog(89, "Merging QS + RBA data...")
            merged = merge_data(qs_data, rba_data, log_fn=log)

            log("=== Phase 4: Writing Excel ===")
            tmpl   = self.template_path.get() or None
            writer = ExcelTemplateWriter(
                merged, template_path=tmpl,
                progress_callback=prog, log_callback=log,
            )
            cw = writer.write_output(self.output_path)
            self.after(0, self._ustat, "Cells", cw)

            prog(99, "QA report...")
            rp = self.output_path.rsplit('.', 1)[0] + '_QA.txt'
            self._qa(merged, rp, cw, rba_data, qs_data)
            log(f"QA: {Path(rp).name}")

            elapsed = time.time() - t0
            prog(100, f"Done in {elapsed:.1f}s")
            log(f"Complete! {cw} cells in {elapsed:.1f}s")
            self.after(0, self._done, True)

        except Exception as e:
            self.after(0, self._logm,
                       f"ERROR: {e}\n{traceback.format_exc()}")
            self.after(0, self._uprog, 0, "Error")
            self.after(0, self._done, False)

    # ----------------------------------------------------------------
    def _done(self, ok):
        self.is_processing = False
        self.ext_btn.configure(
            state="normal", text="Extract & Generate Excel"
        )
        if ok:
            self.open_btn.configure(state="normal")
            self.status_lbl.configure(text_color="#4caf50")
        else:
            self.status_lbl.configure(text_color="#f44336")

    # ----------------------------------------------------------------
    def _open_output(self):
        if hasattr(self, 'output_path') and \
                os.path.exists(self.output_path):
            if sys.platform == 'win32':
                os.startfile(self.output_path)
            elif sys.platform == 'darwin':
                os.system(f'open "{self.output_path}"')
            else:
                os.system(f'xdg-open "{self.output_path}"')

    # ----------------------------------------------------------------
    def _qa(self, data, path, cw, rba, qs):
        with open(path, 'w', encoding='utf-8') as f:
            f.write("=" * 70 + "\n")
            f.write("RBA VAP AUDIT - DUAL PDF QA REPORT\n")
            f.write(
                f"Generated: "
                f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
            )
            f.write(f"QS PDF:  {self.qs_pdf_path.get()}\n")
            f.write(f"RBA PDF: {self.rba_pdf_path.get()}\n")
            f.write("=" * 70 + "\n\n")
            f.write(f"Facility:      {data.get('0',  'N/A')}\n")
            f.write(f"Score:         {data.get('10', 'N/A')}\n")
            f.write(f"Cells Written: {cw}\n\n")
            disc = data.get('9', '')
            disc_preview = (
                (disc[:120] + '...') if len(disc) > 120 else disc
            )
            f.write(
                f"Disclaimer ({len(disc)} chars): "
                f"{disc_preview}\n\n"
            )
            f.write("DATA SOURCE SUMMARY:\n")
            f.write(f"  QS keys:  {len(qs)}\n")
            f.write(f"  RBA keys: {len(rba)}\n")
            rba_info = sum(
                1 for k in rba if k.startswith('_info_')
            )
            f.write(f"  RBA VAP-Info entries: {rba_info}\n\n")
            f.write("FROM RBA PDF (Graphs):\n")
            f.write(f"  Facility:    {data.get('39',  'N/A')}\n")
            f.write(f"  Country:     {data.get('40',  'N/A')}\n")
            f.write(f"  Industry:    {data.get('41',  'N/A')}\n")
            f.write(f"  All audits:  {data.get('42',  'N/A')}\n")
            f.write(f"  My WH:       {data.get('128', 'N/A')}\n")
            f.write(f"  WH Country:  {data.get('129', 'N/A')}\n")
            f.write(f"  WH Industry: {data.get('130', 'N/A')}\n")
            f.write(f"  WH RBA Avg:  {data.get('131', 'N/A')}\n\n")
            f.write("AUDIT HISTORY (from RBA, latest 8):\n")
            for i in range(8):
                b    = 88 + (i * 5)
                code = data.get(str(b), '')
                if code:
                    f.write(
                        f"  #{i+1}: {code} | "
                        f"{data.get(str(b+1), '')} | "
                        f"{data.get(str(b+2), '')} | "
                        f"{data.get(str(b+3), '')} | "
                        f"{data.get(str(b+4), '')}\n"
                    )
            f.write("\n")
            f.write("FROM RBA PDF (VAP-Info sample):\n")
            for ref in [
                'VAP-Info1.1',  'VAP-Info2.3',
                'VAP-Info3.9',  'VAP-Info19.7',
            ]:
                v = data.get(f'_info_{ref}', 'N/A')
                if len(str(v)) > 80:
                    v = str(v)[:80] + "..."
                f.write(f"  {ref}: {v}\n")
            f.write("\n")
            nc  = data.get('_nc_findings',       {})
            det = data.get('_detailed_findings', {})
            f.write("FROM QS PDF:\n")
            f.write(f"  NC Findings:  {len(nc)}\n")
            f.write(f"  All Findings: {len(det)}\n")
            tdp = sum(
                len(v.get('data_points', [])) for v in det.values()
            )
            f.write(f"  Data Points:  {tdp}\n")
            f.write(
                f"\nWordNinja: "
                f"{'Enabled' if WORDNINJA_AVAILABLE else 'Disabled'}\n"
            )


# ====================================================================
#  ENTRY POINT
# ====================================================================

def main():
    app = RBAExtractorApp()
    app.mainloop()


if __name__ == '__main__':
    main()
