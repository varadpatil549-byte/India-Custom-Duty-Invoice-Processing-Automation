#!/usr/bin/env python3

"""
Axalta Custom Invoices V2 - Phase 1

Batch structure:
    Axalta Custom Invoices V2/
    ├── Invoice & BOE/          # user input; one subfolder = one batch
    │   └── 1/
    │       ├── one BOE PDF
    │       └── one or more Invoice PDFs
    ├── SQL PO Database/        # daily SQL PO Excel extract; latest file is used
    ├── Working_components/     # this script and future modules
    ├── Output/                 # generated consolidated Excel files
    ├── Processed/              # successfully processed batch folders
    ├── Failed/                 # failed batch folders + error log
    └── Logs/                   # run logs

The complete demo version extracts both sources and consolidates them.
It creates one workbook per batch containing:
    1. Consolidated   - BOE + Invoice matched data
    2. BOE Extract    - raw BOE extraction output
    3. Invoice Extract - raw Invoice extraction output
    4. Run Summary    - files and validation status
    5. SAP Posting    - posting-ready format
    6. PO DB Lookup   - SQL PO lookup / matching audit

The existing BOE extraction logic is carried forward into this new project;
the old V1 project is not modified.
"""

import os
import re
import sys
import shutil
import logging
from datetime import datetime

# PyInstaller / Windows native-DLL bootstrap.
# pdfminer.six -> cryptography uses the native _rust extension.
# In a frozen app, make the extracted package directories visible to
# the Windows DLL loader before pdfplumber/pdfminer is imported.
def _prepare_frozen_dll_paths():
    if not getattr(sys, "frozen", False):
        return
    try:
        base = Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
        dll_dirs = [
            base,
            base / "_internal",
            base / "cryptography",
            base / "cryptography" / "hazmat" / "bindings",
            base / "cryptography.libs",
            base / "pypdfium2",
            base / "pypdfium2.libs",
        ]
        existing = []
        for d in dll_dirs:
            if d.exists() and d.is_dir():
                existing.append(str(d))
                try:
                    os.add_dll_directory(str(d))
                except (AttributeError, OSError):
                    pass
        if existing:
            os.environ["PATH"] = os.pathsep.join(existing) + os.pathsep + os.environ.get("PATH", "")
    except Exception:
        # Never prevent the application from starting because of a DLL-path hint.
        pass

_prepare_frozen_dll_paths()

import pandas as pd
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TABLE_SETTINGS = {
    "vertical_strategy": "lines",
    "horizontal_strategy": "lines",
    "snap_tolerance": 3,
    "join_tolerance": 3,
}


# ============================================================
# PROJECT PATHS
# ============================================================

def project_root():
    """
    Resolve the actual Axalta project root robustly.

    The application may be launched as:
      1. .py from Working_components
      2. .py from the project root
      3. a frozen EXE from Working_components
      4. a frozen EXE from the project root

    Do not assume a fixed number of parent folders.
    """
    candidates = []

    try:
        candidates.append(Path(__file__).resolve().parent)
        candidates.append(Path(__file__).resolve().parent.parent)
        candidates.append(Path(__file__).resolve().parent.parent.parent)
    except Exception:
        pass

    try:
        candidates.append(Path.cwd().resolve())
        candidates.append(Path.cwd().resolve().parent)
        candidates.append(Path.cwd().resolve().parent.parent)
    except Exception:
        pass

    if getattr(sys, "frozen", False):
        try:
            exe_dir = Path(sys.executable).resolve().parent
            candidates.extend([
                exe_dir,
                exe_dir.parent,
                exe_dir.parent.parent,
            ])
        except Exception:
            pass

    # Prefer a folder that actually contains the expected project folders.
    seen = set()
    for candidate in candidates:
        candidate = candidate.resolve()
        if candidate in seen:
            continue
        seen.add(candidate)

        invoice_root = candidate / "Invoice & BOE"
        po_root = candidate / "SQL PO Database"

        if invoice_root.exists() or po_root.exists():
            return candidate

    # Last-resort fallback: preserve the original expected structure.
    return Path(__file__).resolve().parent.parent


ROOT = project_root()
INPUT_ROOT = ROOT / "Invoice & BOE"
SQL_PO_ROOT = ROOT / "SQL PO Database"
WORKING_ROOT = ROOT / "Working_components"
OUTPUT_ROOT = ROOT / "Output"
PROCESSED_ROOT = ROOT / "Processed"
FAILED_ROOT = ROOT / "Failed"
LOG_ROOT = ROOT / "Logs"

for folder in [INPUT_ROOT, SQL_PO_ROOT, WORKING_ROOT, OUTPUT_ROOT, PROCESSED_ROOT, FAILED_ROOT, LOG_ROOT]:
    folder.mkdir(parents=True, exist_ok=True)

LOG_FILE = LOG_ROOT / "axalta_v2_phase1.log"
logging.basicConfig(
    filename=LOG_FILE,
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
)


def clean(value):
    """
    Convert PDF cell value to clean single-line text.
    """
    if value is None:
        return ""

    value = str(value)

    value = value.replace("\n", " ")

    value = re.sub(
        r"\s+",
        " ",
        value
    )

    return value.strip()

def normalize(value):
    """
    Uppercase and remove punctuation/spaces.
    Used for reliable header matching.
    """
    return re.sub(
        r"[^A-Z0-9]",
        "",
        clean(value).upper()
    )

def to_excel_text(value):
    """
    Store a value explicitly as text in Excel.
    """
    if value is None:
        return ""
    return str(value)

def row_text(row):
    """
    Join all non-empty cells from a PDF row.
    """
    return " ".join(
        clean(cell).upper()
        for cell in row
        if clean(cell)
    )

def get_cell(row, index):
    """
    Safely get one cell from a row.
    """
    if row is None:
        return ""

    if index is None:
        return ""

    if index < 0 or index >= len(row):
        return ""

    return clean(
        row[index]
    )

def find_col(row, label):
    """
    Find the column containing the requested header.
    """
    target = normalize(label)

    for index, cell in enumerate(row):
        if target and target in normalize(cell):
            return index

    return None

def extract_number(value):
    """
    Extract the first number from a PDF cell.

    Examples:
        '7.5' -> '7.5'
        'E 10' -> '10'
        'Y 12197.813084 P' -> '12197.813084'
        '0' -> '0'
    """
    value = clean(value)

    if not value:
        return ""

    value = value.replace(",", "")

    match = re.search(
        r"-?\d+(?:\.\d+)?",
        value
    )

    if match:
        return match.group(0)

    return ""

def extract_first_valid_be_number(table, header_row_index):
    """
    Find the BE No value below a BE No header.
    """
    header = table[header_row_index]

    be_col = find_col(
        header,
        "BE No"
    )

    if be_col is None:
        return ""

    for row_index in range(
        header_row_index + 1,
        min(
            header_row_index + 6,
            len(table)
        )
    ):

        value = get_cell(
            table[row_index],
            be_col
        )

        # Actual BE number is numeric.
        # Avoid the BE Type / QR-like value.
        if re.fullmatch(
            r"\d{5,12}",
            value
        ):
            return value

    return ""

def clean_description(value):
    """
    Remove OCR noise that sometimes appears before
    '(PAINT RELATED MATERIAL)' in the PDF table.
    """
    value = clean(value)

    match = re.search(
        r"\(?PAINT RELATED MATERIAL\)?",
        value,
        flags=re.IGNORECASE
    )

    if match:
        value = value[match.start():]

    return clean(value)

def extract_part_ii_data(pdf_path):
    """
    Extract:
        BE Number
        Invoice Number
        Item Serial Number
        Material Description

    Returns:
        {
            "be_number": "...",
            "invoice_map": {
                (invoice_serial, item_serial): {
                    "Invoice Number": "...",
                    "Material Description": "..."
                }
            }
        }
    """

    be_number = ""

    invoice_map = {}

    invoice_numbers = {}

    current_invoice_serial = ""

    with pdfplumber.open(pdf_path) as pdf:

        for page_number, page in enumerate(
            pdf.pages,
            start=1
        ):

            tables = page.extract_tables(
                table_settings=TABLE_SETTINGS
            )

            for table in tables:

                for row_index, row in enumerate(table):

                    current_text = row_text(
                        row
                    )

                    normalized = normalize(
                        current_text
                    )

                    # ------------------------------------------------
                    # BE NUMBER
                    # ------------------------------------------------

                    if "BENO" in normalized:

                        found_be = extract_first_valid_be_number(
                            table,
                            row_index
                        )

                        if found_be:
                            be_number = found_be


                    # ------------------------------------------------
                    # PART II / INVOICE TITLE
                    # ------------------------------------------------

                    if (
                        "PARTIIINVOICEVALUATIONDETAILS"
                        in normalized
                    ):

                        invoice_match = re.search(
                            r"Invoice\s+(\d+)\s+\d+",
                            current_text,
                            flags=re.IGNORECASE
                        )

                        if invoice_match:
                            current_invoice_serial = (
                                invoice_match.group(1)
                            )


                    # ------------------------------------------------
                    # INVOICE NUMBER HEADER
                    # ------------------------------------------------

                    if (
                        "1SNO" in normalized
                        and "2INVOICENO" in normalized
                        and "3PURCHASEORDERNO" in normalized
                    ):

                        invoice_serial_col = find_col(
                            row,
                            "1.S.NO"
                        )

                        invoice_number_col = find_col(
                            row,
                            "2.INVOICE NO"
                        )

                        if row_index + 1 < len(table):

                            data_row = table[
                                row_index + 1
                            ]

                            invoice_serial = get_cell(
                                data_row,
                                invoice_serial_col
                            )

                            invoice_number = get_cell(
                                data_row,
                                invoice_number_col
                            )

                            if invoice_serial:
                                current_invoice_serial = (
                                    invoice_serial
                                )

                            if invoice_serial:
                                current_invoice_serial = clean(
                                    invoice_serial
                                )

                                if invoice_number:
                                    invoice_numbers[
                                        current_invoice_serial
                                    ] = clean(
                                        invoice_number
                                    )


                    # ------------------------------------------------
                    # ITEM DETAILS HEADER
                    # ------------------------------------------------

                    if (
                        "1SNO" in normalized
                        and "2CTH" in normalized
                        and "3DESCRIPTION" in normalized
                        and "4UNITPRICE" in normalized
                        and "5QUANTITY" in normalized
                        and "6UQC" in normalized
                        and "7AMOUNT" in normalized
                    ):

                        item_col = find_col(
                            row,
                            "1.S.NO"
                        )

                        description_col = find_col(
                            row,
                            "3.DESCRIPTION"
                        )

                        # In some PDF pages the item table is
                        # shortened or the vertical side label
                        # shifts the visual layout. These fallbacks
                        # use the standard positions for this table.
                        if item_col is None:
                            item_col = 2

                        if description_col is None:
                            description_col = 4

                        # ------------------------------------------------
                        # Determine invoice number for this section.
                        # Search the preceding rows of this table.
                        # ------------------------------------------------

                        section_invoice_serial = (
                            current_invoice_serial
                        )

                        section_invoice_number = (
                            invoice_numbers.get(
                                section_invoice_serial,
                                ""
                            )
                        )

                        for back_index in range(
                            max(0, row_index - 6),
                            row_index
                        ):

                            back_row = table[back_index]

                            back_normalized = normalize(
                                " ".join(
                                    clean(c)
                                    for c in back_row
                                    if clean(c)
                                )
                            )

                            if (
                                "1SNO" in back_normalized
                                and "2INVOICENO" in back_normalized
                            ):

                                inv_serial_col = find_col(
                                    back_row,
                                    "1.S.NO"
                                )

                                inv_no_col = find_col(
                                    back_row,
                                    "2.INVOICE NO"
                                )

                                if back_index + 1 < len(table):

                                    inv_data = table[
                                        back_index + 1
                                    ]

                                    possible_serial = get_cell(
                                        inv_data,
                                        inv_serial_col
                                    )

                                    possible_number = get_cell(
                                        inv_data,
                                        inv_no_col
                                    )

                                    if possible_serial:
                                        section_invoice_serial = clean(
                                            possible_serial
                                        )

                                    if possible_number:
                                        section_invoice_number = clean(
                                            possible_number
                                        )

                                    if (
                                        section_invoice_serial
                                        and section_invoice_number
                                    ):
                                        invoice_numbers[
                                            section_invoice_serial
                                        ] = section_invoice_number

                        # ------------------------------------------------
                        # Read item rows below the header.
                        # ------------------------------------------------

                        for data_index in range(
                            row_index + 1,
                            len(table)
                        ):

                            data_row = table[
                                data_index
                            ]

                            if not any(
                                clean(c)
                                for c in data_row
                            ):
                                break

                            data_text = row_text(
                                data_row
                            )

                            data_normalized = normalize(
                                data_text
                            )

                            # Stop at glossary or non-item section
                            if "GLOSSARY" in data_normalized:
                                break

                            # Find item number.
                            # Primary: same column as 1.S.NO.
                            item_serial = get_cell(
                                data_row,
                                item_col
                            )

                            # Fallback: first small integer in row.
                            if not re.fullmatch(
                                r"\d{1,4}",
                                item_serial
                            ):

                                item_serial = ""

                                for cell in data_row:

                                    value = clean(
                                        cell
                                    )

                                    if re.fullmatch(
                                        r"\d{1,4}",
                                        value
                                    ):

                                        item_serial = value
                                        break

                            if not item_serial:
                                continue

                            # CTH is immediately after item number
                            # in the source table. It is not needed,
                            # but helps validate that this is an item row.
                            non_empty = [
                                (
                                    idx,
                                    clean(cell)
                                )
                                for idx, cell in enumerate(data_row)
                                if clean(cell)
                            ]

                            cth_found = False

                            for _, value in non_empty:

                                if re.fullmatch(
                                    r"\d{6,8}",
                                    value
                                ):

                                    cth_found = True
                                    break

                            if not cth_found:
                                continue

                            description = clean_description(
                                get_cell(
                                    data_row,
                                    description_col
                                )
                            )

                            # If description column did not work,
                            # find the first long text cell after CTH.
                            if not description:

                                cth_position = None

                                for idx, value in non_empty:

                                    if re.fullmatch(
                                        r"\d{6,8}",
                                        value
                                    ):

                                        cth_position = idx
                                        break

                                if cth_position is not None:

                                    for idx, value in non_empty:

                                        if (
                                            idx > cth_position
                                            and len(value) > 10
                                            and not re.fullmatch(
                                                r"\d+(?:\.\d+)?",
                                                value
                                            )
                                        ):

                                            description = (
                                                clean_description(
                                                    value
                                                )
                                            )
                                            break

                            if not description:
                                continue

                            # Use current section invoice serial.
                            if not section_invoice_serial:
                                section_invoice_serial = "1"

                            invoice_number = (
                                section_invoice_number
                            )

                            key = (
                                clean(section_invoice_serial),
                                clean(item_serial)
                            )

                            invoice_map[key] = {
                                "Invoice Number":
                                    clean(
                                        invoice_numbers.get(
                                            section_invoice_serial,
                                            section_invoice_number
                                        )
                                    ),

                                "Material Description":
                                    description
                            }

    return {
        "be_number": clean(be_number),
        "invoice_map": invoice_map
    }

def extract_part_iii_data(pdf_path):
    """
    Extract one record per Part III item.

    Required source fields:
        A. ITEM DETAILS
            1.INVSNO
            2.ITEMSN
            13.C.QTY
            29.ASSESS VALUE
            30.TOTAL DUTY

        B. ITEM DUTY
            1.BCD -> Rate, Amount
            3.SWS -> Rate, Amount
    """

    items = []

    part_iii_started = False

    with pdfplumber.open(pdf_path) as pdf:

        for page_number, page in enumerate(
            pdf.pages,
            start=1
        ):

            tables = page.extract_tables(
                table_settings=TABLE_SETTINGS
            )

            for table in tables:

                table_has_part_iii = any(
                    "PARTIIIDUTIES" in normalize(
                        row_text(row)
                    )
                    for row in table
                )

                table_has_item_details = any(
                    (
                        "INVSNO" in normalize(
                            row_text(row)
                        )
                        and "ITEMSN" in normalize(
                            row_text(row)
                        )
                        and "ITEMDESCRIPTION" in normalize(
                            row_text(row)
                        )
                    )
                    for row in table
                )

                if table_has_part_iii:
                    part_iii_started = True

                if (
                    not part_iii_started
                    and not table_has_item_details
                ):
                    continue

                current_item = None

                for row_index, row in enumerate(table):

                    normalized = normalize(
                        row_text(row)
                    )


                    # ====================================================
                    # A. ITEM DETAILS HEADER
                    # ====================================================

                    if (
                        "INVSNO" in normalized
                        and "ITEMSN" in normalized
                        and "ITEMDESCRIPTION" in normalized
                    ):

                        # Finalize previous item in this table
                        if current_item is not None:
                            items.append(
                                current_item
                            )

                        current_item = {
                            "Invoice Serial Number": "",
                            "Item Serial Number": "",
                            "Qty": "",
                            "ASSESABLE VALUE": "",
                            "Total Duty": "",
                            "BCD Rate": "",
                            "BCD Amount": "",
                            "SWS Rate": "",
                            "SWS Amount": ""
                        }

                        # Next row is the data row.
                        if row_index + 1 < len(table):

                            data_row = table[
                                row_index + 1
                            ]

                            non_empty = [
                                clean(c)
                                for c in data_row
                                if clean(c)
                            ]

                            # First two small integer values are
                            # INVSNO and ITEMSN.
                            small_numbers = [
                                value
                                for value in non_empty
                                if re.fullmatch(
                                    r"\d{1,4}",
                                    value
                                )
                            ]

                            if len(small_numbers) >= 2:

                                current_item[
                                    "Invoice Serial Number"
                                ] = small_numbers[0]

                                current_item[
                                    "Item Serial Number"
                                ] = small_numbers[1]


                    # ====================================================
                    # 13.C.QTY
                    # ====================================================

                    if (
                        current_item is not None
                        and "13CQTY" in normalized
                        and "14CUQC" in normalized
                    ):

                        qty_col = find_col(
                            row,
                            "13.C.QTY"
                        )

                        if (
                            qty_col is not None
                            and row_index + 1 < len(table)
                        ):

                            current_item[
                                "Qty"
                            ] = extract_number(
                                get_cell(
                                    table[row_index + 1],
                                    qty_col
                                )
                            )


                    # ====================================================
                    # 29.ASSESS VALUE + 30.TOTAL DUTY
                    # ====================================================

                    if (
                        current_item is not None
                        and "ASSESSVALUE" in normalized
                        and "TOTALDUTY" in normalized
                    ):

                        assess_col = find_col(
                            row,
                            "29.ASSESS VALUE"
                        )

                        total_duty_col = find_col(
                            row,
                            "30. TOTAL DUTY"
                        )

                        if row_index + 1 < len(table):

                            value_row = table[
                                row_index + 1
                            ]

                            if assess_col is not None:
                                current_item[
                                    "ASSESABLE VALUE"
                                ] = extract_number(
                                    get_cell(
                                        value_row,
                                        assess_col
                                    )
                                )

                            if total_duty_col is not None:
                                current_item[
                                    "Total Duty"
                                ] = extract_number(
                                    get_cell(
                                        value_row,
                                        total_duty_col
                                    )
                                )


                    # ====================================================
                    # B. ITEM DUTY - BCD + SWS
                    # ====================================================

                    if (
                        current_item is not None
                        and "DUTY" in normalized
                        and "BCD" in normalized
                        and "SWS" in normalized
                    ):

                        bcd_col = None
                        sws_col = None

                        for col_index, cell in enumerate(row):

                            cell_normalized = normalize(
                                cell
                            )

                            if (
                                "BCD" in cell_normalized
                                and bcd_col is None
                            ):
                                bcd_col = col_index

                            if (
                                "SWS" in cell_normalized
                                and sws_col is None
                            ):
                                sws_col = col_index

                        for duty_row_index in range(
                            row_index + 1,
                            min(
                                row_index + 10,
                                len(table)
                            )
                        ):

                            duty_row = table[
                                duty_row_index
                            ]

                            duty_normalized = normalize(
                                row_text(
                                    duty_row
                                )
                            )

                            # RATE
                            if duty_normalized.startswith(
                                "RATE"
                            ):

                                if bcd_col is not None:

                                    current_item[
                                        "BCD Rate"
                                    ] = extract_number(
                                        get_cell(
                                            duty_row,
                                            bcd_col
                                        )
                                    )

                                if sws_col is not None:

                                    current_item[
                                        "SWS Rate"
                                    ] = extract_number(
                                        get_cell(
                                            duty_row,
                                            sws_col
                                        )
                                    )


                            # AMOUNT
                            if duty_normalized.startswith(
                                "AMOUNT"
                            ):

                                if bcd_col is not None:

                                    current_item[
                                        "BCD Amount"
                                    ] = extract_number(
                                        get_cell(
                                            duty_row,
                                            bcd_col
                                        )
                                    )

                                if sws_col is not None:

                                    current_item[
                                        "SWS Amount"
                                    ] = extract_number(
                                        get_cell(
                                            duty_row,
                                            sws_col
                                        )
                                    )

                                break

                # Final item in table
                if current_item is not None:

                    items.append(
                        current_item
                    )

    return items

def merge_part_ii_and_part_iii(
    part_ii,
    part_iii_items
):
    """
    Join using:
        Invoice Serial Number + Item Serial Number
    """

    be_number = part_ii[
        "be_number"
    ]

    invoice_map = part_ii[
        "invoice_map"
    ]

    output_rows = []

    for item in part_iii_items:

        key = (
            clean(
                item[
                    "Invoice Serial Number"
                ]
            ),
            clean(
                item[
                    "Item Serial Number"
                ]
            )
        )

        part_ii_item = invoice_map.get(
            key,
            {}
        )

        invoice_number = clean(
            part_ii_item.get(
                "Invoice Number",
                ""
            )
        )

        description = clean(
            part_ii_item.get(
                "Material Description",
                ""
            )
        )


        # ====================================================
        # BCD
        # ====================================================

        output_rows.append({
            "Invoice Number":
                invoice_number,

            "Material Description":
                description,

            "Invoice Serial Number":
                item[
                    "Invoice Serial Number"
                ],

            "Item Serial Number":
                item[
                    "Item Serial Number"
                ],

            "Duty":
                "BCD",

            "Qty":
                item[
                    "Qty"
                ],

            "Rate":
                item[
                    "BCD Rate"
                ],

            "Amount":
                item[
                    "BCD Amount"
                ],

            "ASSESABLE VALUE":
                item[
                    "ASSESABLE VALUE"
                ],

            "Total Duty":
                item[
                    "Total Duty"
                ]
        })


        # ====================================================
        # SWS
        # ====================================================

        output_rows.append({
            "Invoice Number":
                invoice_number,

            "Material Description":
                description,

            "Invoice Serial Number":
                item[
                    "Invoice Serial Number"
                ],

            "Item Serial Number":
                item[
                    "Item Serial Number"
                ],

            "Duty":
                "SWS",

            "Qty":
                item[
                    "Qty"
                ],

            "Rate":
                item[
                    "SWS Rate"
                ],

            "Amount":
                item[
                    "SWS Amount"
                ],

            "ASSESABLE VALUE":
                "",

            "Total Duty":
                ""
        })


    return be_number, output_rows

# ============================================================
# INVOICE EXTRACTION - NEW IN V2
# ============================================================

INVOICE_COLUMNS = [
    "Invoice Number",
    "Customer Order Reference",
    "Invoice Item",
    "Material Number",
    "Product Code",
    "Material Description",
    "Order Quantity",
    "Billed Quantity",
    "Customer Part No",
    "Country of Origin",
    "INR Unit Price",
    "INR Amount",
]


def normalize_invoice_line(value):
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).replace("\xa0", " ")).strip()


def extract_invoice_header(text, pdf_path=None):
    """Extract invoice-level fields. Prefer PDF table cells because the
    invoice header is laid out in separate visual boxes; use text regex as
    fallback.
    """
    invoice_number = ""
    customer_order_reference = ""

    if pdf_path:
        try:
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages[:2]:
                    for table in page.extract_tables():
                        for row in table:
                            for cell in row:
                                value = normalize_invoice_line(cell)
                                if not value:
                                    continue
                                compact_cell = re.sub(r"\s+", "", value)

                                if not invoice_number and "INVOICENUMBER" in compact_cell.upper():
                                    m = re.search(r"INVOICENUMBER.*?([0-9]{6,20})$", compact_cell, re.IGNORECASE)
                                    if m:
                                        invoice_number = m.group(1)

                                if not customer_order_reference and "CUSTOMERORDERREFERENCE" in compact_cell.upper():
                                    m = re.search(r"CUSTOMERORDERREFERENCE.*?([0-9]{4,20})$", compact_cell, re.IGNORECASE)
                                    if m:
                                        customer_order_reference = m.group(1)
        except Exception:
            pass

    compact = re.sub(r"\s+", "", text)

    if not invoice_number:
        m = re.search(
            r"InvoiceNumber(?:[0-9]{1,2}-[A-Za-z]{3}-[0-9]{4})?([0-9]{6,20})",
            compact,
            flags=re.IGNORECASE,
        )
        if m:
            invoice_number = m.group(1)

    if not customer_order_reference:
        # The label/value can be separated by neighbouring header labels in
        # the flattened PDF text, so search for the known header sequence and
        # capture the first numeric token after CustomerOrderReference.
        m = re.search(
            r"CustomerOrderReference.*?([0-9]{6,20})(?=OurOrderReference|CountryofDestination)",
            compact,
            flags=re.IGNORECASE,
        )
        if m:
            customer_order_reference = m.group(1)

    return {
        "Invoice Number": invoice_number,
        "Customer Order Reference": customer_order_reference,
    }


def parse_invoice_items(text):
    lines = [normalize_invoice_line(x) for x in text.splitlines()]
    lines = [x for x in lines if x]

    items = []
    item_start_re = re.compile(
        r"^(?P<item>\d{4})\s+"
        r"(?P<material>\d{8,20})\s+"
        r"(?P<cansize>[0-9.,]+\s*KG)\s+"
        r"(?P<order>[0-9.,]+\s*KG)\s+"
        r"(?P<billed>[0-9.,]+\s*KG)\s+"
        r"(?P<unit>[0-9.,]+)\s+"
        r"(?P<amount>[0-9.,]+)$",
        re.IGNORECASE,
    )

    i = 0
    while i < len(lines):
        m = item_start_re.match(lines[i])
        if not m:
            i += 1
            continue

        record = {
            "Invoice Item": m.group("item"),
            "Material Number": m.group("material"),
            "Order Quantity": m.group("order"),
            "Billed Quantity": m.group("billed"),
            "INR Unit Price": m.group("unit"),
            "INR Amount": m.group("amount"),
            "Product Code": "",
            "Material Description": "",
            "Customer Part No": "",
            "Country of Origin": "",
        }

        j = i + 1
        description_parts = []

        while j < len(lines):
            line = lines[j]

            if item_start_re.match(line):
                break
            if line.startswith("NET TOTAL") or line.startswith("AMOUNT DUE"):
                break
            if line.startswith("THERMOSETTING POWDER"):
                break

            cp = re.search(r"Customer\s*Part\s*No\.\s*(.+)$", line, re.IGNORECASE)
            if cp:
                record["Customer Part No"] = cp.group(1).strip()
                j += 1
                continue

            coo = re.search(r"Country\s*of\s*origin\s*:?\s*(.+)$", line, re.IGNORECASE)
            if coo:
                record["Country of Origin"] = coo.group(1).strip()
                j += 1
                continue

            if not record["Product Code"]:
                # Product code is normally EP... at the beginning of the next line.
                pm = re.match(r"^(EP[A-Z0-9-]+)(.*)$", line, re.IGNORECASE)
                if pm:
                    record["Product Code"] = pm.group(1).strip()
                    rest = pm.group(2).strip()
                    if rest:
                        description_parts.append(rest)
                    j += 1
                    continue

            # Ignore invoice-level shipping/logistics lines after the item block.
            if re.match(r"^(BDP|Delivery Note|NOTIFY PARTY|IEC:|GST:|Our VAT Number)", line, re.IGNORECASE):
                break

            # Once the product code is found, remaining short textual lines are description.
            if record["Product Code"] and not re.search(r"\b(Invoice|Customer|Country|Net|Gross|Thermosetting|NON-DANGEROUS)\b", line, re.IGNORECASE):
                description_parts.append(line)

            j += 1

        record["Material Description"] = " ".join(description_parts).strip()
        items.append(record)
        i = j

    return items


def extract_invoice_data(pdf_path):
    text_pages = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text_pages.append(page.extract_text(x_tolerance=1, y_tolerance=3) or "")

    full_text = "\n".join(text_pages)
    header = extract_invoice_header(full_text, pdf_path)
    items = parse_invoice_items(full_text)

    rows = []
    for item in items:
        row = {**header, **item}
        rows.append(row)

    return {
        "invoice_number": header["Invoice Number"],
        "customer_order_reference": header["Customer Order Reference"],
        "items": rows,
    }


# ============================================================
# DOCUMENT CLASSIFICATION
# ============================================================

def pdf_text_preview(pdf_path, max_pages=2):
    chunks = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages[:max_pages]:
            chunks.append(page.extract_text() or "")
    return "\n".join(chunks)


def classify_pdf(pdf_path):
    name = pdf_path.name.upper()
    text = pdf_text_preview(pdf_path).upper()
    compact = re.sub(r"\s+", "", text)

    boe_score = 0
    invoice_score = 0

    if "BILL OF ENTRY" in text:
        boe_score += 5
    if "PART - II - INVOICE & VALUATION DETAILS" in text or "PART-II-INVOICE&VALUATIONDETAILS" in compact:
        boe_score += 4
    if "PART III DUTIES" in text or "PARTIIIDUTIES" in compact:
        boe_score += 4
    if re.search(r"\bBE\s*NO\b", text):
        boe_score += 2
    if "BE" in name and boe_score > 0:
        boe_score += 1

    if "INVOICENUMBER" in compact:
        invoice_score += 5
    if "CUSTOMERORDERREFERENCE" in compact:
        invoice_score += 3
    if "AMOUNTDUE" in compact:
        invoice_score += 2
    if name.startswith("INV") or " INVOICE" in name:
        invoice_score += 1

    if boe_score >= invoice_score and boe_score >= 5:
        return "BOE"
    if invoice_score > boe_score and invoice_score >= 5:
        return "INVOICE"
    return "UNKNOWN"


# ============================================================
# PHASE 1 EXCEL OUTPUT
# ============================================================

def style_cell(cell, fill=None, font=None, alignment=None, border=None):
    if fill:
        cell.fill = fill
    if font:
        cell.font = font
    if alignment:
        cell.alignment = alignment
    if border:
        cell.border = border



# ============================================================
# FINAL CONSOLIDATED OUTPUT - PHASE 1 + PHASE 2
# ============================================================

FINAL_COLUMNS = [
    "BE Number",
    "Invoice Number",
    "Invoice Item",
    "Material Number",
    "Product Code",
    "Invoice Material Description",
    "Customer Order Reference",
    "Customer Part No",
    "Country of Origin",
    "Order Quantity",
    "Billed Quantity",
    "INR Unit Price",
    "INR Amount",
    "Invoice Serial Number",
    "Item Serial Number",
    "Duty",
    "Qty",
    "Rate",
    "Amount",
    "ASSESABLE VALUE",
    "Total Duty",
]

# SQL PO database fields are appended to the Consolidated sheet with this
# prefix so they cannot overwrite any existing BOE / Invoice columns.
PO_DB_PREFIX = "PO DB - "

# SQL PO lookup:
#   Consolidated Customer Order Reference -> SQL PO_No
#   Consolidated Customer Part No         -> SQL customer-part field
#
# The SQL extract can use slightly different names for the customer-part
# column depending on the export/query.  We prefer an explicit customer-part
# field and only fall back to Material_No when no explicit customer-part
# field exists.  This keeps the automation compatible with the current SQL
# extract while changing the BUSINESS lookup key to PO + Customer Part No.
PO_DB_PO_COLUMN = "PO_No"
PO_DB_CUSTOMER_PART_CANDIDATES = [
    "Customer_Part_No",
    "Customer Part No",
    "Customer_Part_Number",
    "Customer Part Number",
    "CustomerPartNo",
    "CustomerPartNumber",
    "Customer_Part",
    "Customer Part",
    "Material_No",       # compatibility fallback for the current SQL export
]

# SrnNo is a row/sequence identifier in the SQL extract and is not part of
# the business record.  It is deliberately excluded from the lookup payload.
PO_DB_EXCLUDE_COLUMNS = {"SrnNo"}


def normalize_po_key(value):
    """Normalize PO/material values so Excel numeric/text differences do not break matching."""
    if value is None:
        return ""

    if isinstance(value, float) and value.is_integer():
        value = int(value)

    text = str(value).strip()

    # Handle values such as 4500050861.0 created by Excel/pandas.
    if re.fullmatch(r"\d+\.0", text):
        text = text[:-2]

    return text.upper()


def find_latest_po_database():
    """Return the newest Excel file in SQL PO Database."""
    if not SQL_PO_ROOT.exists():
        raise RuntimeError(f"SQL PO Database folder not found: {SQL_PO_ROOT}")

    candidates = [
        p for p in SQL_PO_ROOT.iterdir()
        if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm", ".xls"}
        and not p.name.startswith("~$")
    ]

    if not candidates:
        raise RuntimeError(
            f"No SQL PO database Excel file found in: {SQL_PO_ROOT}"
        )

    return max(candidates, key=lambda p: p.stat().st_mtime)


def resolve_po_customer_part_column(columns):
    """Find the SQL column representing Customer Part No.

    Prefer an explicit Customer Part field.  Material_No is retained only as
    a compatibility fallback for the current SQL export if no explicit
    customer-part field exists.
    """
    normalized = {str(c).strip().lower(): c for c in columns}

    for candidate in PO_DB_CUSTOMER_PART_CANDIDATES:
        actual = normalized.get(str(candidate).strip().lower())
        if actual:
            return actual

    raise RuntimeError(
        "The latest SQL PO database does not contain a Customer Part field. "
        "Expected one of: " + ", ".join(PO_DB_CUSTOMER_PART_CANDIDATES[:-1])
        + " (or Material_No for the current export)."
    )


def load_sql_po_database():
    """
    Load the latest SQL PO database and prepare a safe:
        PO Number + Customer Part Number
    lookup.

    Duplicate physical rows are removed using the business columns while
    ignoring SrnNo.  If one PO + Customer Part key still maps to multiple
    distinct SQL records, it is marked AMBIGUOUS rather than guessing.
    """
    latest_file = find_latest_po_database()

    try:
        po_df = pd.read_excel(latest_file, sheet_name="PO Master")
    except ValueError:
        po_df = pd.read_excel(latest_file)

    po_df.columns = [str(c).strip() for c in po_df.columns]

    if PO_DB_PO_COLUMN not in po_df.columns:
        raise RuntimeError(
            f"SQL PO database '{latest_file.name}' is missing required column: "
            f"{PO_DB_PO_COLUMN}"
        )

    customer_part_column = resolve_po_customer_part_column(po_df.columns)

    original_rows = len(po_df)

    # Remove rows that are identical in all business columns except SrnNo.
    dedup_columns = [c for c in po_df.columns if c not in PO_DB_EXCLUDE_COLUMNS]
    po_df = po_df.drop_duplicates(subset=dedup_columns, keep="first").copy()
    duplicate_rows_removed = original_rows - len(po_df)

    # Normalize the NEW business lookup key.
    po_df["_PO_KEY"] = po_df[PO_DB_PO_COLUMN].map(normalize_po_key)
    po_df["_CUSTOMER_PART_KEY"] = po_df[customer_part_column].map(normalize_po_key)

    po_df = po_df[
        (po_df["_PO_KEY"] != "") &
        (po_df["_CUSTOMER_PART_KEY"] != "")
    ].copy()

    lookup = {}
    ambiguous = {}

    for key, group in po_df.groupby(
        ["_PO_KEY", "_CUSTOMER_PART_KEY"], sort=False
    ):
        records = group.drop(
            columns=["_PO_KEY", "_CUSTOMER_PART_KEY"]
        ).to_dict("records")

        if len(records) == 1:
            lookup[key] = records[0]
        else:
            ambiguous[key] = records

    unique_key_count = po_df[
        ["_PO_KEY", "_CUSTOMER_PART_KEY"]
    ].drop_duplicates().shape[0]

    return {
        "file": latest_file,
        "dataframe": po_df.drop(
            columns=["_PO_KEY", "_CUSTOMER_PART_KEY"]
        ),
        "lookup": lookup,
        "ambiguous": ambiguous,
        "original_rows": original_rows,
        "dedup_rows": len(po_df),
        "duplicate_rows_removed": duplicate_rows_removed,
        "unique_key_count": unique_key_count,
        "usable_key_count": len(lookup),
        "ambiguous_key_count": len(ambiguous),
        "customer_part_column": customer_part_column,
    }

def enrich_with_sql_po(consolidated_rows, po_db):
    """
    Enrich the existing BOE + Invoice rows using the NEW lookup key:

        Customer Order Reference (PO number) + Customer Part No

    The SQL-side customer-part column is detected from the latest database
    and stored in po_db["customer_part_column"].

    Existing extraction/consolidation remains unchanged.  SQL fields are
    appended only after the existing consolidation is complete.
    """
    lookup = po_db["lookup"]
    ambiguous = po_db["ambiguous"]

    enriched_rows = []
    audit_rows = []

    for row in consolidated_rows:
        po_no = normalize_po_key(row.get("Customer Order Reference", ""))
        customer_part_no = normalize_po_key(row.get("Customer Part No", ""))
        key = (po_no, customer_part_no)

        match_status = ""
        match_reason = ""
        matched_record = None

        if not po_no or not customer_part_no:
            match_status = "UNMATCHED"
            match_reason = "Missing PO number or customer part number"
        elif key in lookup:
            matched_record = lookup[key]
            match_status = "MATCHED"
            match_reason = "Unique PO + Customer Part key"
        elif key in ambiguous:
            match_status = "AMBIGUOUS"
            match_reason = (
                "Multiple distinct PO database records for PO + Customer Part"
            )
        else:
            match_status = "UNMATCHED"
            match_reason = (
                "PO + Customer Part key not found in latest SQL database"
            )

        if matched_record:
            for column, value in matched_record.items():
                if column in PO_DB_EXCLUDE_COLUMNS:
                    continue
                row[f"{PO_DB_PREFIX}{column}"] = to_excel_text(value)

        row["PO DB Match Status"] = match_status
        row["PO DB Match Reason"] = match_reason

        audit_rows.append({
            "PO Number": to_excel_text(po_no),
            "Customer Part Number": to_excel_text(customer_part_no),
            "SQL Customer Part Column": to_excel_text(
                po_db.get("customer_part_column", "")
            ),
            "Match Status": match_status,
            "Match Reason": match_reason,
            "SQL PO Records For Key": (
                len(ambiguous.get(key, []))
                if key in ambiguous
                else (1 if key in lookup else 0)
            ),
        })

        enriched_rows.append(row)

    return enriched_rows, audit_rows

def extract_product_code(value):
    """Find an EP... product code inside the BOE material description."""
    value = clean(value)
    match = re.search(r"\b(EP[A-Z0-9-]+)", value, flags=re.IGNORECASE)
    return match.group(1).upper() if match else ""


def build_invoice_lookup(invoice_rows):
    """
    Build two lookup levels:
      1. Invoice Number + Product Code  (primary)
      2. Invoice Number + Invoice Item   (fallback)
    """
    by_product = {}
    by_item = {}

    for row in invoice_rows:
        invoice_no = clean(row.get("Invoice Number", ""))
        product_code = extract_product_code(row.get("Product Code", ""))
        invoice_item = clean(row.get("Invoice Item", ""))

        if invoice_no and product_code:
            by_product[(invoice_no, product_code)] = row

        if invoice_no and invoice_item:
            by_item[(invoice_no, invoice_item)] = row

    return by_product, by_item


def consolidate_data(boe_number, boe_rows, invoice_rows):
    """
    Combine the existing V1 BOE duty rows with the new invoice rows.

    Primary match:
        Invoice Number + Product Code

    Fallback:
        Invoice Number + Item Serial Number / Invoice Item

    One invoice item normally creates two BOE rows (BCD and SWS), so the
    invoice information is intentionally repeated on both duty rows.
    """
    by_product, by_item = build_invoice_lookup(invoice_rows)
    consolidated = []
    unmatched = []

    for boe_row in boe_rows:
        invoice_no = clean(boe_row.get("Invoice Number", ""))
        boe_product_code = extract_product_code(boe_row.get("Material Description", ""))
        item_serial = clean(boe_row.get("Item Serial Number", ""))

        invoice_row = None
        match_method = ""

        if invoice_no and boe_product_code:
            invoice_row = by_product.get((invoice_no, boe_product_code))
            if invoice_row:
                match_method = "Invoice No + Product Code"

        if invoice_row is None and invoice_no and item_serial:
            # BOE item serial is normally 1/2/3 while invoice item is 0010/0020/0030.
            candidates = [item_serial, item_serial.zfill(4)]
            for candidate in candidates:
                invoice_row = by_item.get((invoice_no, candidate))
                if invoice_row:
                    match_method = "Invoice No + Item"
                    break

        if invoice_row is None:
            unmatched.append({
                "Invoice Number": invoice_no,
                "BOE Item Serial": item_serial,
                "BOE Product Code": boe_product_code,
            })

        invoice_row = invoice_row or {}

        consolidated.append({
            "BE Number": to_excel_text(boe_number),
            "Invoice Number": to_excel_text(invoice_no),
            "Invoice Item": to_excel_text(invoice_row.get("Invoice Item", "")),
            "Material Number": to_excel_text(invoice_row.get("Material Number", "")),
            "Product Code": to_excel_text(invoice_row.get("Product Code", "") or boe_product_code),
            "Invoice Material Description": to_excel_text(invoice_row.get("Material Description", "")),
            "Customer Order Reference": to_excel_text(invoice_row.get("Customer Order Reference", "")),
            "Customer Part No": to_excel_text(invoice_row.get("Customer Part No", "")),
            "Country of Origin": to_excel_text(invoice_row.get("Country of Origin", "")),
            "Order Quantity": to_excel_text(invoice_row.get("Order Quantity", "")),
            "Billed Quantity": to_excel_text(invoice_row.get("Billed Quantity", "")),
            "INR Unit Price": to_excel_text(invoice_row.get("INR Unit Price", "")),
            "INR Amount": to_excel_text(invoice_row.get("INR Amount", "")),
            "Invoice Serial Number": to_excel_text(boe_row.get("Invoice Serial Number", "")),
            "Item Serial Number": to_excel_text(boe_row.get("Item Serial Number", "")),
            "Duty": to_excel_text(boe_row.get("Duty", "")),
            "Qty": to_excel_text(boe_row.get("Qty", "")),
            "Rate": to_excel_text(boe_row.get("Rate", "")),
            "Amount": to_excel_text(boe_row.get("Amount", "")),
            "ASSESABLE VALUE": to_excel_text(boe_row.get("ASSESABLE VALUE", "")),
            "Total Duty": to_excel_text(boe_row.get("Total Duty", "")),
            "_match_method": match_method,
        })

    return consolidated, unmatched


def create_final_workbook(
    batch_name,
    boe_number,
    consolidated_rows,
    boe_rows,
    invoice_rows,
    pdf_status,
    unmatched,
    po_db,
    po_audit_rows,
    output_path,
):
    wb = Workbook()
    ws = wb.active
    ws.title = "Consolidated"

    navy = PatternFill("solid", fgColor="17365D")
    white_font = Font(color="FFFFFF", bold=True)
    bold_font = Font(bold=True)
    border = Border(
        left=Side(style="thin", color="B7B7B7"),
        right=Side(style="thin", color="B7B7B7"),
        top=Side(style="thin", color="B7B7B7"),
        bottom=Side(style="thin", color="B7B7B7"),
    )

    # Build the final header list from the existing fixed columns plus every
    # SQL PO database field that was actually loaded.
    po_db_columns = []
    if po_db and not po_db["dataframe"].empty:
        for column in po_db["dataframe"].columns:
            if column not in PO_DB_EXCLUDE_COLUMNS and column not in po_db_columns:
                po_db_columns.append(f"{PO_DB_PREFIX}{column}")

    final_output_columns = [
        *FINAL_COLUMNS,
        *po_db_columns,
        "PO DB Match Status",
        "PO DB Match Reason",
    ]

    for col, header in enumerate(final_output_columns, 1):
        cell = ws.cell(1, col, header)
        cell.fill = navy
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    # Deliberately keep the BOE financial/duty fields as TEXT, as required by V1.
    text_headers = {
        "Duty", "Qty", "Rate", "Amount", "ASSESABLE VALUE", "Total Duty",
        "BE Number", "Invoice Number", "Invoice Item", "Material Number",
        "Product Code", "Customer Order Reference", "Customer Part No",
        "Order Quantity", "Billed Quantity", "INR Unit Price", "INR Amount",
        "Invoice Serial Number", "Item Serial Number",
        "PO DB Match Status", "PO DB Match Reason",
    }

    for r_idx, row in enumerate(consolidated_rows, 2):
        for col, header in enumerate(final_output_columns, 1):
            cell = ws.cell(r_idx, col, to_excel_text(row.get(header, "")))
            cell.border = border
            cell.alignment = Alignment(
                vertical="center",
                horizontal="center" if header not in {"Invoice Material Description"} else "left",
                wrap_text=True,
            )
            if header in text_headers:
                cell.number_format = "@"

    widths = [
        14, 18, 14, 20, 22, 48, 24, 20, 18, 18, 18,
        16, 16, 20, 18, 10, 12, 12, 15, 18, 15,
    ]
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width

    # SQL PO database columns are added after the existing columns.
    for c in range(len(FINAL_COLUMNS) + 1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(c)].width = 22

    ws.row_dimensions[1].height = 42
    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = 38
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    # ------------------------------------------------------------
    # SAP Posting format
    # This is a clean posting-ready sheet built from the final
    # consolidated rows.  The blank third column is intentionally
    # preserved because the supplied SAP format shows that column
    # without a header/value.
    # ------------------------------------------------------------
    sap_ws = wb.create_sheet("SAP Posting", 1)

    sap_headers = [
        "PO DB - PO_No",
        "PO DB - PO_Line_No",
        "",
        "Order Quantity",
        "Duty",
        "Qty",
        "Rate",
        "Amount",
        "ASSESABLE VALUE",
    ]

    for c, header in enumerate(sap_headers, 1):
        cell = sap_ws.cell(1, c, header)
        cell.fill = navy
        cell.font = white_font
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )
        cell.border = border

    for r, row in enumerate(consolidated_rows, 2):
        sap_values = [
            row.get("PO DB - PO_No", ""),
            row.get("PO DB - PO_Line_No", ""),
            "",
            row.get("Order Quantity", ""),
            row.get("Duty", ""),
            row.get("Qty", ""),
            row.get("Rate", ""),
            row.get("Amount", ""),
            row.get("ASSESABLE VALUE", ""),
        ]

        for c, value in enumerate(sap_values, 1):
            cell = sap_ws.cell(r, c, to_excel_text(value))
            cell.border = border
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )
            cell.number_format = "@"

    sap_widths = [22, 24, 8, 20, 14, 14, 14, 18, 22]
    for c, width in enumerate(sap_widths, 1):
        sap_ws.column_dimensions[get_column_letter(c)].width = width

    sap_ws.row_dimensions[1].height = 42
    for r in range(2, sap_ws.max_row + 1):
        sap_ws.row_dimensions[r].height = 30
    sap_ws.freeze_panes = "A2"
    sap_ws.auto_filter.ref = sap_ws.dimensions

    # ------------------------------------------------------------
    # Source sheet 1: BOE Extract
    # This is the exact BOE data used by the consolidation logic.
    # ------------------------------------------------------------
    boe_ws = wb.create_sheet("BOE Extract")
    boe_headers = [
        "BE Number", "Invoice Number", "Invoice Serial Number",
        "Item Serial Number", "Description", "Product Code",
        "Duty", "Qty", "Rate", "Amount", "ASSESABLE VALUE", "Total Duty"
    ]
    # Preserve any additional BOE fields if they exist in the V1 rows.
    extra_boe_headers = []
    for row in boe_rows:
        for key in row.keys():
            if key not in boe_headers and not key.startswith("_") and key not in extra_boe_headers:
                extra_boe_headers.append(key)
    boe_headers.extend(extra_boe_headers)

    for c, header in enumerate(boe_headers, 1):
        cell = boe_ws.cell(1, c, header)
        cell.fill = navy
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for r, row in enumerate(boe_rows, 2):
        for c, header in enumerate(boe_headers, 1):
            value = row.get(header, "")
            cell = boe_ws.cell(r, c, to_excel_text(value))
            cell.border = border
            cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
            if header in {"Duty", "Qty", "Rate", "Amount", "ASSESABLE VALUE", "Total Duty",
                          "BE Number", "Invoice Number", "Invoice Serial Number", "Item Serial Number"}:
                cell.number_format = "@"

    for c in range(1, boe_ws.max_column + 1):
        boe_ws.column_dimensions[get_column_letter(c)].width = min(max(len(str(boe_ws.cell(1, c).value or "")) + 4, 15), 45)
    boe_ws.freeze_panes = "A2"
    boe_ws.auto_filter.ref = boe_ws.dimensions

    # ------------------------------------------------------------
    # Source sheet 2: Invoice Extract
    # ------------------------------------------------------------
    inv_ws = wb.create_sheet("Invoice Extract")
    inv_headers = []
    for row in invoice_rows:
        for key in row.keys():
            if key not in inv_headers and not key.startswith("_"):
                inv_headers.append(key)

    for c, header in enumerate(inv_headers, 1):
        cell = inv_ws.cell(1, c, header)
        cell.fill = navy
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for r, row in enumerate(invoice_rows, 2):
        for c, header in enumerate(inv_headers, 1):
            cell = inv_ws.cell(r, c, to_excel_text(row.get(header, "")))
            cell.border = border
            cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
            cell.number_format = "@"

    for c in range(1, inv_ws.max_column + 1):
        inv_ws.column_dimensions[get_column_letter(c)].width = min(max(len(str(inv_ws.cell(1, c).value or "")) + 4, 15), 45)
    inv_ws.freeze_panes = "A2"
    inv_ws.auto_filter.ref = inv_ws.dimensions

    # ------------------------------------------------------------
    # SQL PO lookup audit
    # ------------------------------------------------------------
    po_ws = wb.create_sheet("PO DB Lookup")
    po_audit_headers = [
        "PO Number", "Customer Part Number", "SQL Customer Part Column",
        "Match Status", "Match Reason", "SQL PO Records For Key"
    ]
    for c, header in enumerate(po_audit_headers, 1):
        cell = po_ws.cell(1, c, header)
        cell.fill = navy
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for r, audit in enumerate(po_audit_rows, 2):
        for c, header in enumerate(po_audit_headers, 1):
            cell = po_ws.cell(r, c, to_excel_text(audit.get(header, "")))
            cell.border = border
            cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)

    for c, width in enumerate([20, 24, 24, 18, 55, 22], 1):
        po_ws.column_dimensions[get_column_letter(c)].width = width
    po_ws.freeze_panes = "A2"
    po_ws.auto_filter.ref = po_ws.dimensions

    # Summary / validation sheet
    summary = wb.create_sheet("Run Summary")
    summary_data = [
        ("Batch", batch_name),
        ("Processed At", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("BOE Number", boe_number),
        ("Invoice Item Rows", len(invoice_rows)),
        ("Consolidated Duty Rows", len(consolidated_rows)),
        ("Matched Rows", len(consolidated_rows) - len(unmatched)),
        ("Unmatched BOE Rows", len(unmatched)),
        ("SQL PO Database Used", po_db["file"].name if po_db else ""),
        ("SQL PO Database Original Rows", po_db["original_rows"] if po_db else 0),
        ("SQL PO Duplicate Rows Removed", po_db["duplicate_rows_removed"] if po_db else 0),
        ("SQL PO Rows After Duplicate Cleanup", po_db["dedup_rows"] if po_db else 0),
        ("SQL PO Unique PO + Customer Part Keys", po_db["unique_key_count"] if po_db else 0),
        ("SQL PO Usable PO + Customer Part Keys", po_db["usable_key_count"] if po_db else 0),
        ("SQL PO Ambiguous PO + Customer Part Keys", po_db["ambiguous_key_count"] if po_db else 0),
        ("SQL PO Matched Rows (PO + Customer Part)", sum(1 for r in po_audit_rows if r["Match Status"] == "MATCHED")),
        ("SQL PO Ambiguous Rows (PO + Customer Part)", sum(1 for r in po_audit_rows if r["Match Status"] == "AMBIGUOUS")),
        ("SQL PO Unmatched Rows (PO + Customer Part)", sum(1 for r in po_audit_rows if r["Match Status"] == "UNMATCHED")),
    ]
    for r, (key, value) in enumerate(summary_data, 1):
        summary.cell(r, 1, key).font = bold_font
        summary.cell(r, 2, to_excel_text(value))
        summary.cell(r, 1).border = border
        summary.cell(r, 2).border = border

    start = len(summary_data) + 2
    for c, header in enumerate(["PDF", "Type", "Status"], 1):
        cell = summary.cell(start, c, header)
        cell.fill = navy
        cell.font = white_font
        cell.border = border

    for r, status in enumerate(pdf_status, start + 1):
        for c, key in enumerate(("file", "type", "status"), 1):
            summary.cell(r, c, to_excel_text(status.get(key, ""))).border = border

    if unmatched:
        ustart = start + len(pdf_status) + 2
        summary.cell(ustart, 1, "UNMATCHED BOE ROWS").fill = navy
        summary.cell(ustart, 1).font = white_font
        summary.cell(ustart, 1).border = border
        for c, header in enumerate(["Invoice Number", "BOE Item Serial", "BOE Product Code"], 1):
            cell = summary.cell(ustart + 1, c, header)
            cell.fill = navy
            cell.font = white_font
            cell.border = border
        for r, row in enumerate(unmatched, ustart + 2):
            for c, key in enumerate(["Invoice Number", "BOE Item Serial", "BOE Product Code"], 1):
                summary.cell(r, c, to_excel_text(row.get(key, ""))).border = border

    summary.column_dimensions["A"].width = 32
    summary.column_dimensions["B"].width = 45
    summary.column_dimensions["C"].width = 45

    wb.save(output_path)


def safe_move_batch(batch_dir, destination_root):
    destination_root.mkdir(parents=True, exist_ok=True)
    target = destination_root / batch_dir.name
    if target.exists():
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        target = destination_root / f"{batch_dir.name}_{stamp}"
    shutil.move(str(batch_dir), str(target))
    return target


def process_batch(batch_dir):
    logging.info("Starting consolidated batch: %s", batch_dir)

    pdfs = sorted(batch_dir.glob("*.pdf"))
    if not pdfs:
        raise RuntimeError("No PDF files found in batch folder.")

    classified = []
    for pdf in pdfs:
        kind = classify_pdf(pdf)
        classified.append((pdf, kind))
        logging.info("Classified %s as %s", pdf.name, kind)

    boes = [p for p, k in classified if k == "BOE"]
    invoices = [p for p, k in classified if k == "INVOICE"]
    unknown = [p for p, k in classified if k == "UNKNOWN"]

    if len(boes) != 1:
        raise RuntimeError(
            f"Expected exactly 1 BOE PDF; found {len(boes)}. "
            f"Unknown files: {[p.name for p in unknown]}"
        )
    if not invoices:
        raise RuntimeError("No Invoice PDF was identified in the batch.")
    if unknown:
        raise RuntimeError(f"Unclassified PDF(s): {[p.name for p in unknown]}")

    boe_path = boes[0]

    # -------------------- Phase 1: BOE extraction --------------------
    part_ii = extract_part_ii_data(str(boe_path))
    part_iii = extract_part_iii_data(str(boe_path))
    boe_number, boe_rows = merge_part_ii_and_part_iii(part_ii, part_iii)

    if not boe_number:
        raise RuntimeError(f"BOE number could not be extracted from {boe_path.name}")
    if not boe_rows:
        raise RuntimeError(f"No BOE duty rows extracted from {boe_path.name}")

    # -------------------- Phase 1: Invoice extraction --------------------
    invoice_rows = []
    invoice_numbers = []
    invoice_status = []

    for invoice_path in invoices:
        data = extract_invoice_data(str(invoice_path))
        inv_no = clean(data.get("invoice_number", ""))
        if not inv_no:
            raise RuntimeError(f"Invoice number could not be extracted from {invoice_path.name}")
        if not data.get("items"):
            raise RuntimeError(f"No invoice item rows extracted from {invoice_path.name}")

        invoice_numbers.append(inv_no)
        invoice_rows.extend(data["items"])
        invoice_status.append({
            "file": invoice_path.name,
            "type": "INVOICE",
            "status": f"OK - {inv_no} / {len(data['items'])} item(s)",
        })

    # -------------------- Phase 2: Consolidation --------------------
    consolidated_rows, unmatched = consolidate_data(
        boe_number,
        boe_rows,
        invoice_rows,
    )

    # -------------------- Phase 3: SQL PO enrichment --------------------
    # Existing BOE + Invoice consolidation remains unchanged. We now use the
    # latest daily SQL PO database and enrich the consolidated rows using:
    # Customer Order Reference (PO) + Customer Part No.
    po_db = load_sql_po_database()
    consolidated_rows, po_audit_rows = enrich_with_sql_po(
        consolidated_rows,
        po_db,
    )

    # Invoice coverage validation.
    boe_invoice_numbers = sorted({
        clean(r.get("Invoice Number", ""))
        for r in boe_rows
        if clean(r.get("Invoice Number", ""))
    })
    invoice_numbers_unique = sorted(set(invoice_numbers))
    missing = sorted(set(boe_invoice_numbers) - set(invoice_numbers_unique))
    extra = sorted(set(invoice_numbers_unique) - set(boe_invoice_numbers))

    if missing or extra:
        coverage_status = f"WARNING - Missing: {missing}; Not in BOE: {extra}"
    elif unmatched:
        coverage_status = f"WARNING - {len(unmatched)} BOE row(s) could not be matched to invoice item data"
    else:
        coverage_status = "OK - BOE and Invoice data consolidated"

    pdf_status = [
        {"file": boe_path.name, "type": "BOE", "status": f"OK - {boe_number}"},
        *invoice_status,
    ]

    output_path = OUTPUT_ROOT / f"{batch_dir.name}_Final_Consolidated.xlsx"
    create_final_workbook(
        batch_name=batch_dir.name,
        boe_number=boe_number,
        consolidated_rows=consolidated_rows,
        boe_rows=boe_rows,
        invoice_rows=invoice_rows,
        pdf_status=pdf_status,
        unmatched=unmatched,
        po_db=po_db,
        po_audit_rows=po_audit_rows,
        output_path=output_path,
    )

    # Add coverage status to summary.
    from openpyxl import load_workbook
    wb = load_workbook(output_path)
    ws = wb["Run Summary"]
    row = ws.max_row + 2
    ws.cell(row, 1, "Invoice Coverage / Consolidation").font = Font(bold=True)
    ws.cell(row, 2, coverage_status)
    if missing:
        ws.cell(row + 1, 1, "Missing Invoice Numbers").font = Font(bold=True)
        ws.cell(row + 1, 2, ", ".join(missing))
    if extra:
        ws.cell(row + 2, 1, "Invoice Numbers Not In BOE").font = Font(bold=True)
        ws.cell(row + 2, 2, ", ".join(extra))
    wb.save(output_path)

    logging.info("Completed consolidated batch: %s -> %s", batch_dir.name, output_path)
    return output_path, coverage_status


def discover_batch_folders():
    """
    Find actual invoice batch folders inside Invoice & BOE.

    A valid batch folder is a directory containing at least one PDF.
    This is safer than treating every directory inside Invoice & BOE as
    a batch, and it also handles a one-level nested drop structure.
    """
    if not INPUT_ROOT.exists():
        return []

    found = []
    seen = set()

    # Normal structure: Invoice & BOE/<Batch Folder>/*.pdf
    for child in INPUT_ROOT.iterdir():
        if not child.is_dir():
            continue

        try:
            if any(f.is_file() and f.suffix.lower() == ".pdf"
                   for f in child.iterdir()):
                resolved = child.resolve()
                if resolved not in seen:
                    found.append(child)
                    seen.add(resolved)
                continue

            # Compatibility: allow one additional folder level.
            for nested in child.iterdir():
                if not nested.is_dir():
                    continue
                if any(f.is_file() and f.suffix.lower() == ".pdf"
                       for f in nested.iterdir()):
                    resolved = nested.resolve()
                    if resolved not in seen:
                        found.append(nested)
                        seen.add(resolved)
        except (OSError, PermissionError):
            continue

    return sorted(found, key=lambda p: p.name.lower())


def process_all_batches(on_event=None, stop_event=None):
    """Process every pending invoice batch, optionally reporting progress."""
    batches = discover_batch_folders()
    if not batches:
        message = (
            f"No invoice batch folders found.\n\n"
            f"Checked:\n{INPUT_ROOT}\n\n"
            f"A batch folder must contain one or more PDF files."
        )
        print(message)
        if on_event:
            on_event("info", message)
        return []

    results = []
    total = len(batches)

    for index, batch_dir in enumerate(sorted(batches), 1):
        if stop_event is not None and stop_event.is_set():
            message = "Stop requested. Remaining batches were not processed."
            print(message)
            if on_event:
                on_event("stopped", message)
            break

        if on_event:
            on_event("batch_start", {"index": index, "total": total, "batch": batch_dir.name})

        try:
            output_path, coverage = process_batch(batch_dir)
            target = safe_move_batch(batch_dir, PROCESSED_ROOT)
            message = f"SUCCESS: {batch_dir.name} -> {output_path.name}"
            print(message)
            print(f"         {coverage}")
            print(f"         Batch moved to: {target}")
            result = {
                "batch": batch_dir.name,
                "status": "SUCCESS",
                "output": output_path.name,
                "coverage": coverage,
            }
            results.append(result)
            if on_event:
                on_event("batch_success", result)
        except Exception as exc:
            logging.exception("Batch failed: %s", batch_dir)
            try:
                target = safe_move_batch(batch_dir, FAILED_ROOT)
                (target / "ERROR.txt").write_text(
                    f"Consolidated processing failed.\n\n{type(exc).__name__}: {exc}\n",
                    encoding="utf-8",
                )
            except Exception:
                target = None
            message = f"FAILED: {batch_dir.name} -> {exc}"
            print(message)
            if target:
                print(f"        Batch moved to: {target}")
            result = {
                "batch": batch_dir.name,
                "status": "FAILED",
                "output": "",
                "coverage": str(exc),
            }
            results.append(result)
            if on_event:
                on_event("batch_failed", result)

    if on_event:
        on_event("complete", results)
    return results






# ============================================================
# GUI PERFORMANCE CACHE
# ============================================================
# The UI must never re-read the full PO Excel file just because the
# dashboard refresh timer fires.  Reading a large XLSX from the GUI thread
# is the main source of the "button feels laggy" sensation on touch/click.
_GUI_PO_CACHE = {"path": None, "mtime": None, "summary": None}


def get_gui_po_summary():
    """Return lightweight PO database metadata without repeatedly reading XLSX."""
    latest_file = find_latest_po_database()
    if latest_file is None:
        raise RuntimeError("No PO database Excel file was found.")

    mtime = latest_file.stat().st_mtime
    cached = _GUI_PO_CACHE
    if cached["path"] == latest_file and cached["mtime"] == mtime and cached["summary"]:
        return cached["summary"]

    # This is only executed when the newest file changes.  Normal dashboard
    # refreshes use the cached result and therefore return immediately.
    db = load_sql_po_database()
    summary = {
        "file": db["file"],
        "mtime": mtime,
        "original_rows": db["original_rows"],
        "duplicate_rows_removed": db["duplicate_rows_removed"],
        "unique_key_count": db["unique_key_count"],
        "usable_key_count": db["usable_key_count"],
        "ambiguous_key_count": db["ambiguous_key_count"],
    }
    cached.update({"path": latest_file, "mtime": mtime, "summary": summary})
    return summary


# ============================================================
# AXALTA V3.3 - PREMIUM / FRIENDLY PYSIDE6 FRONT END
# ============================================================

def launch_gui():
    from PySide6.QtCore import Qt, QThread, Signal, QTimer, QEasingCurve, QPropertyAnimation
    from PySide6.QtGui import QFont, QColor, QPainter, QPen
    from PySide6.QtWidgets import (
        QApplication, QWidget, QMainWindow, QLabel, QPushButton, QStyleFactory,
        QVBoxLayout, QHBoxLayout, QFrame, QProgressBar, QStackedWidget,
        QPlainTextEdit, QMessageBox, QSizePolicy, QDialog, QGraphicsDropShadowEffect
    )

    class Worker(QThread):
        event_signal = Signal(str, object)
        finished_signal = Signal(object)
        error_signal = Signal(str)

        def __init__(self):
            super().__init__()
            self.stop_requested = False

        def request_stop(self):
            self.stop_requested = True

        def is_set(self):
            return self.stop_requested

        def run(self):
            try:
                result = process_all_batches(
                    on_event=lambda kind, payload: self.event_signal.emit(kind, payload),
                    stop_event=self
                )
                self.finished_signal.emit(result)
            except Exception as exc:
                self.error_signal.emit(str(exc))

    class SoftCard(QFrame):
        def __init__(self, object_name="card"):
            super().__init__()
            self.setObjectName(object_name)

    class StatusDot(QFrame):
        def __init__(self):
            super().__init__()
            self.setFixedSize(9, 9)
            self.setObjectName("statusDot")
            self.setStyleSheet(
                "QFrame#statusDot { background:#22C55E; border-radius:4px; }"
            )

    class ModernProgress(QProgressBar):
        def __init__(self):
            super().__init__()
            self.setRange(0, 100)
            self.setValue(0)
            self.setTextVisible(False)
            self.setFixedHeight(7)
            self.setObjectName("modernProgress")

    class MainWindow(QMainWindow):
        def __init__(self):
            super().__init__()
            self.worker = None
            self.running = False
            self.stage = 0
            self.spin = 0
            self.setWindowTitle("Axalta Custom Duty Invoice Processing Automation")
            self.setMinimumSize(1080, 700)
            self.resize(1180, 760)
            self._build()
            self._style()
            # Let the window paint first.  The initial filesystem refresh then
            # runs without delaying the first visible frame.
            QTimer.singleShot(80, self._refresh)

            # Keep animation deliberately light; it should never compete with
            # touch/click interaction.
            self.animation_timer = QTimer(self)
            self.animation_timer.setTimerType(Qt.CoarseTimer)
            self.animation_timer.timeout.connect(self._animate)
            self.animation_timer.start(220)

            # Dashboard refresh is intentionally infrequent.  PO XLSX metadata
            # is cached, so this timer never reloads the workbook unnecessarily.
            self.refresh_timer = QTimer(self)
            self.refresh_timer.setTimerType(Qt.CoarseTimer)
            self.refresh_timer.timeout.connect(self._refresh_silent)
            self.refresh_timer.start(12000)

        # ----------------------------------------------------
        # UI
        # ----------------------------------------------------

        def _build(self):
            root = QWidget()
            root.setObjectName("root")
            self.setCentralWidget(root)

            outer = QHBoxLayout(root)
            outer.setContentsMargins(16, 16, 16, 16)
            outer.setSpacing(14)

            # Sidebar
            sidebar = QFrame()
            sidebar.setObjectName("sidebar")
            sidebar.setFixedWidth(196)
            side = QVBoxLayout(sidebar)
            side.setContentsMargins(12, 14, 12, 12)
            side.setSpacing(5)

            brand = QFrame()
            brand.setObjectName("brand")
            bl = QVBoxLayout(brand)
            bl.setContentsMargins(12, 12, 12, 12)
            bl.setSpacing(2)

            brand_row = QHBoxLayout()
            brand_row.setSpacing(8)
            logo = QLabel("AX")
            logo.setObjectName("logo")
            logo.setAlignment(Qt.AlignCenter)
            brand_row.addWidget(logo)

            brand_name = QLabel("Axalta")
            brand_name.setObjectName("brandName")
            brand_row.addWidget(brand_name)
            brand_row.addStretch()
            bl.addLayout(brand_row)

            brand_sub = QLabel("Invoice Automation")
            brand_sub.setObjectName("brandSub")
            bl.addWidget(brand_sub)
            side.addWidget(brand)

            side.addSpacing(18)
            section = QLabel("WORKSPACE")
            section.setObjectName("navCaption")
            side.addWidget(section)
            side.addSpacing(3)

            self.overview_btn = QPushButton("⌂   Overview")
            self.activity_btn = QPushButton("◷   Activity")
            for button in (self.overview_btn, self.activity_btn):
                button.setCheckable(True)
                button.setCursor(Qt.PointingHandCursor)
                button.setObjectName("navButton")
                button.setMinimumHeight(42)
                button.setAttribute(Qt.WA_Hover, True)
                button.setFocusPolicy(Qt.NoFocus)
                button.setAutoDefault(False)
                side.addWidget(button)

            self.overview_btn.clicked.connect(lambda: self._switch(0))
            self.activity_btn.clicked.connect(lambda: self._switch(1))

            side.addStretch()

            self.side_status = QFrame()
            self.side_status.setObjectName("sideStatus")
            ss = QVBoxLayout(self.side_status)
            ss.setContentsMargins(11, 10, 11, 10)
            ss.setSpacing(4)
            sr = QHBoxLayout()
            self.side_dot = StatusDot()
            sr.addWidget(self.side_dot)
            self.side_status_text = QLabel("Ready")
            self.side_status_text.setObjectName("sideStatusText")
            sr.addWidget(self.side_status_text)
            sr.addStretch()
            ss.addLayout(sr)
            self.side_hint = QLabel("Latest PO database is selected automatically.")
            self.side_hint.setObjectName("sideHint")
            self.side_hint.setWordWrap(True)
            ss.addWidget(self.side_hint)
            side.addWidget(self.side_status)

            version = QLabel("V3.3  •  Internal")
            version.setObjectName("version")
            side.addWidget(version)

            outer.addWidget(sidebar)

            # Main area
            main = QWidget()
            main.setObjectName("main")
            ml = QVBoxLayout(main)
            ml.setContentsMargins(2, 2, 2, 2)
            ml.setSpacing(13)

            header = QHBoxLayout()
            header.setSpacing(10)

            title_col = QVBoxLayout()
            title_col.setSpacing(1)
            self.app_title = QLabel("Axalta Custom Duty Invoice Processing Automation")
            self.app_title.setObjectName("appTitle")
            title_col.addWidget(self.app_title)
            self.page_subtitle = QLabel("A simple way to process invoice batches and build the final workbook.")
            self.page_subtitle.setObjectName("appSubtitle")
            title_col.addWidget(self.page_subtitle)
            header.addLayout(title_col)
            header.addStretch()

            self.db_pill = QLabel("●  PO database ready")
            self.db_pill.setObjectName("dbPill")
            header.addWidget(self.db_pill)

            self.refresh_btn = QPushButton("↻")
            self.refresh_btn.setObjectName("iconButton")
            self.refresh_btn.setFixedSize(42, 42)
            self.refresh_btn.setAttribute(Qt.WA_Hover, True)
            self.refresh_btn.setFocusPolicy(Qt.NoFocus)
            self.refresh_btn.setAutoDefault(False)
            self.refresh_btn.setCursor(Qt.PointingHandCursor)
            self.refresh_btn.setToolTip("Refresh")
            self.refresh_btn.clicked.connect(self._refresh)
            header.addWidget(self.refresh_btn)
            ml.addLayout(header)

            self.pages = QStackedWidget()
            self.pages.setObjectName("pages")
            ml.addWidget(self.pages, 1)
            outer.addWidget(main, 1)

            self._build_overview()
            self._build_activity()
            self._switch(0)

        def _build_overview(self):
            page = QWidget()
            lay = QVBoxLayout(page)
            lay.setContentsMargins(0, 0, 0, 0)
            lay.setSpacing(12)

            # Main action card
            self.action_card = SoftCard("actionCard")
            ac = QVBoxLayout(self.action_card)
            ac.setContentsMargins(24, 22, 24, 22)
            ac.setSpacing(9)

            top = QHBoxLayout()
            top.setSpacing(8)

            text_col = QVBoxLayout()
            text_col.setSpacing(4)

            self.kicker = QLabel("READY")
            self.kicker.setObjectName("kicker")
            text_col.addWidget(self.kicker)

            self.hero_title = QLabel("Ready when you are.")
            self.hero_title.setObjectName("heroTitle")
            text_col.addWidget(self.hero_title)

            self.hero_text = QLabel(
                "Place a batch in Invoice & BOE and let the automation handle the rest."
            )
            self.hero_text.setObjectName("heroText")
            self.hero_text.setWordWrap(True)
            text_col.addWidget(self.hero_text)

            self.running_detail = QLabel("")
            self.running_detail.setObjectName("runningDetail")
            self.running_detail.hide()
            text_col.addWidget(self.running_detail)

            top.addLayout(text_col, 1)

            self.run_button = QPushButton("▶  Run automation")
            self.run_button.setObjectName("runButton")
            self.run_button.setCursor(Qt.PointingHandCursor)
            self.run_button.setMinimumSize(190, 50)
            self.run_button.setAttribute(Qt.WA_Hover, True)
            self.run_button.setFocusPolicy(Qt.NoFocus)
            self.run_button.setAutoDefault(False)
            self.run_button.clicked.connect(self._start)
            top.addWidget(self.run_button, 0, Qt.AlignVCenter)
            ac.addLayout(top)

            self.progress = ModernProgress()
            self.progress.hide()
            ac.addWidget(self.progress)

            self.processing_row = QHBoxLayout()
            self.processing_row.setSpacing(12)
            self.processing_row.setContentsMargins(0, 2, 0, 0)
            self.stage_labels = []
            for txt in ("Read", "Match", "Build", "Finish"):
                label = QLabel("○  " + txt)
                label.setObjectName("stageLabel")
                self.stage_labels.append(label)
                self.processing_row.addWidget(label)
            self.processing_row.addStretch()
            self.stop_button = QPushButton("Stop after current batch")
            self.stop_button.setObjectName("stopButton")
            self.stop_button.setCursor(Qt.PointingHandCursor)
            self.stop_button.setMinimumHeight(34)
            self.stop_button.setAttribute(Qt.WA_Hover, True)
            self.stop_button.setFocusPolicy(Qt.NoFocus)
            self.stop_button.setAutoDefault(False)
            self.stop_button.clicked.connect(self._stop)
            self.stop_button.hide()
            self.processing_row.addWidget(self.stop_button)
            self.processing_row.setEnabled(True)
            ac.addLayout(self.processing_row)
            lay.addWidget(self.action_card)

            # Three compact facts
            facts = QHBoxLayout()
            facts.setSpacing(10)

            self.waiting_value, self.waiting_card = self._fact("Batches waiting", "0", "blue")
            self.done_value, self.done_card = self._fact("Completed", "0", "green")
            self.db_value, self.db_card = self._fact("PO database", "Ready", "teal")

            facts.addWidget(self.waiting_card)
            facts.addWidget(self.done_card)
            facts.addWidget(self.db_card)
            lay.addLayout(facts)

            # Latest database + helpful information
            row = QHBoxLayout()
            row.setSpacing(12)

            db_card = SoftCard("contentCard")
            dl = QVBoxLayout(db_card)
            dl.setContentsMargins(18, 16, 18, 16)
            dl.setSpacing(6)

            dh = QHBoxLayout()
            dtitle = QLabel("Latest PO database")
            dtitle.setObjectName("cardTitle")
            dh.addWidget(dtitle)
            dh.addStretch()
            self.details_btn = QPushButton("View details  →")
            self.details_btn.setObjectName("linkButton")
            self.details_btn.clicked.connect(self._db_details)
            dh.addWidget(self.details_btn)
            dl.addLayout(dh)

            self.db_filename = QLabel("Checking…")
            self.db_filename.setObjectName("dbFilename")
            self.db_filename.setWordWrap(True)
            dl.addWidget(self.db_filename)

            self.db_updated = QLabel("Automatic selection is on.")
            self.db_updated.setObjectName("muted")
            dl.addWidget(self.db_updated)
            row.addWidget(db_card, 1)

            help_card = SoftCard("contentCard")
            hl = QVBoxLayout(help_card)
            hl.setContentsMargins(18, 16, 18, 16)
            hl.setSpacing(6)
            htitle = QLabel("How it works")
            htitle.setObjectName("cardTitle")
            hl.addWidget(htitle)
            self.help_text = QLabel(
                "Read documents  →  Match PO + customer part  →  Build Excel  →  Done"
            )
            self.help_text.setObjectName("flowText")
            self.help_text.setWordWrap(True)
            hl.addWidget(self.help_text)
            small = QLabel("No manual matching is required.")
            small.setObjectName("muted")
            hl.addWidget(small)
            row.addWidget(help_card, 1)

            lay.addLayout(row)

            # Last run, intentionally quiet
            self.last_run_card = SoftCard("lastRunCard")
            lr = QHBoxLayout(self.last_run_card)
            lr.setContentsMargins(18, 12, 18, 12)
            lr.setSpacing(12)

            check = QLabel("✓")
            check.setObjectName("lastRunIcon")
            check.setAlignment(Qt.AlignCenter)
            lr.addWidget(check)

            last_col = QVBoxLayout()
            last_col.setSpacing(1)
            lt = QLabel("Last run")
            lt.setObjectName("smallTitle")
            last_col.addWidget(lt)
            self.last_run = QLabel("No run yet.")
            self.last_run.setObjectName("lastRunText")
            last_col.addWidget(self.last_run)
            lr.addLayout(last_col)
            lr.addStretch()

            self.open_output = QPushButton("Open output")
            self.open_output.setObjectName("outlineButton")
            self.open_output.clicked.connect(lambda: self._open_folder(OUTPUT_ROOT))
            lr.addWidget(self.open_output)

            lay.addWidget(self.last_run_card)
            lay.addStretch()

            self.pages.addWidget(page)

        def _fact(self, title, value, kind):
            card = SoftCard("factCard")
            card.setProperty("kind", kind)
            fl = QVBoxLayout(card)
            fl.setContentsMargins(16, 12, 16, 12)
            fl.setSpacing(2)
            label = QLabel(title)
            label.setObjectName("factLabel")
            fl.addWidget(label)
            value_label = QLabel(value)
            value_label.setObjectName("factValue")
            fl.addWidget(value_label)
            return value_label, card

        def _build_activity(self):
            page = QWidget()
            lay = QVBoxLayout(page)
            lay.setContentsMargins(0, 0, 0, 0)
            lay.setSpacing(10)

            header = QHBoxLayout()
            title_col = QVBoxLayout()
            title_col.setSpacing(2)
            title = QLabel("Activity")
            title.setObjectName("activityTitle")
            title_col.addWidget(title)
            subtitle = QLabel("Live progress from the automation engine.")
            subtitle.setObjectName("muted")
            title_col.addWidget(subtitle)
            header.addLayout(title_col)
            header.addStretch()

            self.activity_status = QLabel("●  Waiting")
            self.activity_status.setObjectName("activityStatus")
            header.addWidget(self.activity_status)
            lay.addLayout(header)

            log_card = SoftCard("logCard")
            ll = QVBoxLayout(log_card)
            ll.setContentsMargins(14, 14, 14, 14)

            self.activity = QPlainTextEdit()
            self.activity.setReadOnly(True)
            self.activity.setObjectName("activityLog")
            ll.addWidget(self.activity)

            lay.addWidget(log_card, 1)
            self.pages.addWidget(page)

        # ----------------------------------------------------
        # Styling
        # ----------------------------------------------------

        def _style(self):
            self.setStyleSheet("""
            * {
                font-family: "Aptos", "Segoe UI", sans-serif;
            }

            QMainWindow, QWidget#root {
                background: #F6F7F9;
                color: #172033;
            }

            QFrame#sidebar {
                background: #FFFFFF;
                border: 1px solid #E7E9EE;
                border-radius: 18px;
            }

            QFrame#brand {
                background: #F8F8FF;
                border: 1px solid #E3E5F8;
                border-radius: 13px;
            }

            QLabel#logo {
                background: #202A44;
                color: #FFFFFF;
                border-radius: 9px;
                min-width: 34px;
                max-width: 34px;
                min-height: 34px;
                max-height: 34px;
                font-size: 11px;
                font-weight: 900;
            }

            QLabel#brandName {
                color: #1E293B;
                font-size: 17px;
                font-weight: 800;
            }

            QLabel#brandSub {
                color: #7B8494;
                font-size: 10px;
            }

            QLabel#navCaption {
                color: #A0A7B3;
                font-size: 9px;
                font-weight: 800;
                letter-spacing: 1px;
                padding-left: 9px;
            }

            QPushButton#navButton {
                background: transparent;
                border: 0;
                border-radius: 9px;
                color: #687385;
                text-align: left;
                padding: 9px 11px;
                font-size: 11px;
                font-weight: 650;
            }

            QPushButton#navButton:hover {
                background: #F7F8FA;
                color: #27344B;
            }

            QPushButton#navButton:checked {
                background: #F0F2F8;
                color: #263653;
                font-weight: 800;
            }

            QFrame#sideStatus {
                background: #F5FBF7;
                border: 1px solid #D7F0DF;
                border-radius: 11px;
            }

            QLabel#sideStatusText {
                color: #15803D;
                font-size: 10px;
                font-weight: 800;
            }

            QLabel#sideHint {
                color: #7D8A80;
                font-size: 9px;
                line-height: 1.35;
            }

            QLabel#version {
                color: #A0A7B3;
                font-size: 9px;
                padding-left: 2px;
            }

            QLabel#appTitle {
                color: #111827;
                font-size: 21px;
                font-weight: 800;
            }

            QLabel#appSubtitle {
                color: #7B8494;
                font-size: 11px;
            }

            QLabel#dbPill {
                background: #F0FDF4;
                border: 1px solid #CDEFD7;
                border-radius: 15px;
                padding: 8px 12px;
                color: #15803D;
                font-size: 10px;
                font-weight: 750;
            }

            QPushButton#iconButton {
                background: #FFFFFF;
                border: 1px solid #E0E4EA;
                border-radius: 10px;
                color: #596579;
                font-size: 16px;
                font-weight: 700;
            }

            QPushButton#iconButton:hover {
                background: #F9FAFB;
                border-color: #CBD2DD;
            }

            QFrame#actionCard {
                background: #FFFFFF;
                border: 1px solid #E4E7EC;
                border-radius: 18px;
            }

            QLabel#kicker {
                color: #8A94A6;
                font-size: 9px;
                font-weight: 900;
                letter-spacing: 1.2px;
            }

            QLabel#heroTitle {
                color: #111827;
                font-size: 27px;
                font-weight: 800;
            }

            QLabel#heroText {
                color: #667085;
                font-size: 11px;
            }

            QLabel#runningDetail {
                color: #475467;
                font-size: 10px;
                font-weight: 700;
                background: #F8FAFC;
                border: 1px solid #E8ECF2;
                border-radius: 8px;
                padding: 7px 9px;
            }

            QPushButton#runButton {
                background: #273B73;
                color: #FFFFFF;
                border: 0;
                border-radius: 11px;
                padding: 12px 18px;
                font-size: 11px;
                font-weight: 800;
            }

            QPushButton#runButton:hover {
                background: #314A8D;
            }

            QPushButton#runButton:pressed {
                background: #20325F;
            }

            QPushButton#runButton:disabled {
                background: #AAB3C3;
                color: #FFFFFF;
            }

            QPushButton#stopButton {
                background: #FFF8F5;
                color: #B45309;
                border: 1px solid #F6D7C5;
                border-radius: 9px;
                padding: 7px 10px;
                font-size: 9px;
                font-weight: 750;
            }

            QPushButton#stopButton:hover {
                background: #FFF1EA;
            }

            QProgressBar#modernProgress {
                background: #EDEFF3;
                border: 0;
                border-radius: 4px;
            }

            QProgressBar#modernProgress::chunk {
                background: #6677B5;
                border-radius: 4px;
            }

            QLabel#stageLabel {
                color: #A1A8B4;
                font-size: 9px;
                font-weight: 700;
            }

            QFrame#factCard {
                background: #FFFFFF;
                border: 1px solid #E5E8ED;
                border-radius: 13px;
            }

            QFrame#factCard[kind="blue"] {
                border-left: 3px solid #6578B8;
            }

            QFrame#factCard[kind="green"] {
                border-left: 3px solid #4CAF7A;
            }

            QFrame#factCard[kind="teal"] {
                border-left: 3px solid #42A5A0;
            }

            QLabel#factLabel {
                color: #929AAA;
                font-size: 9px;
                font-weight: 700;
            }

            QLabel#factValue {
                color: #27344B;
                font-size: 17px;
                font-weight: 800;
            }

            QFrame#contentCard {
                background: #FFFFFF;
                border: 1px solid #E5E8ED;
                border-radius: 14px;
            }

            QLabel#cardTitle {
                color: #25324A;
                font-size: 12px;
                font-weight: 800;
            }

            QLabel#dbFilename {
                color: #334155;
                font-size: 11px;
                font-weight: 700;
            }

            QLabel#muted {
                color: #98A0AE;
                font-size: 9px;
            }

            QLabel#flowText {
                color: #536174;
                font-size: 11px;
                font-weight: 650;
            }

            QPushButton#linkButton {
                background: transparent;
                border: 0;
                color: #596BA7;
                min-height: 30px;
                padding: 5px 7px;
                font-size: 9px;
                font-weight: 800;
            }

            QPushButton#linkButton:hover {
                color: #273B73;
            }

            QFrame#lastRunCard {
                background: #FAFBFC;
                border: 1px solid #E8EBEF;
                border-radius: 12px;
            }

            QLabel#lastRunIcon {
                background: #EAF8EF;
                color: #198754;
                border-radius: 16px;
                min-width: 30px;
                max-width: 30px;
                min-height: 30px;
                max-height: 30px;
                font-size: 13px;
                font-weight: 900;
            }

            QLabel#smallTitle {
                color: #8A94A6;
                font-size: 9px;
                font-weight: 800;
            }

            QLabel#lastRunText {
                color: #536174;
                font-size: 10px;
            }

            QPushButton#outlineButton {
                background: #FFFFFF;
                color: #536174;
                border: 1px solid #DDE2E8;
                border-radius: 8px;
                min-height: 34px;
                padding: 7px 12px;
                font-size: 9px;
                font-weight: 700;
            }

            QPushButton#outlineButton:hover {
                background: #F7F8FA;
                border-color: #C9D0DA;
            }

            QLabel#activityTitle {
                color: #111827;
                font-size: 20px;
                font-weight: 800;
            }

            QLabel#activityStatus {
                background: #F8FAFC;
                border: 1px solid #E2E8F0;
                color: #64748B;
                border-radius: 14px;
                padding: 7px 11px;
                font-size: 9px;
                font-weight: 750;
            }

            QFrame#logCard {
                background: #171C27;
                border: 1px solid #252C39;
                border-radius: 14px;
            }

            QPlainTextEdit#activityLog {
                background: transparent;
                border: 0;
                color: #D5DBE5;
                font-family: "Cascadia Mono", "Consolas", monospace;
                font-size: 10px;
                selection-background-color: #34415D;
            }
            """)

        # ----------------------------------------------------
        # Navigation / refresh
        # ----------------------------------------------------

        def _switch(self, index):
            self.pages.setCurrentIndex(index)
            self.overview_btn.setChecked(index == 0)
            self.activity_btn.setChecked(index == 1)

            if index == 0:
                self.page_subtitle.setText(
                    "A simple way to process invoice batches and build the final workbook."
                )
            else:
                self.page_subtitle.setText(
                    "Watch the automation as it works — no need to keep checking folders."
                )

        def _refresh_silent(self):
            if not self.running:
                self._refresh()

        def _refresh(self):
            """Refresh only lightweight filesystem state on the UI thread.

            Never parse the PO Excel workbook here.  Excel parsing is reserved
            for the background processing worker or the explicit Details action.
            """
            try:
                pending = len(discover_batch_folders())
                completed = len([p for p in PROCESSED_ROOT.iterdir() if p.is_dir()]) if PROCESSED_ROOT.exists() else 0

                self.waiting_value.setText(str(pending))
                self.done_value.setText(str(completed))

                latest_file = find_latest_po_database()
                modified = datetime.fromtimestamp(latest_file.stat().st_mtime)
                self.db_filename.setText(latest_file.name)
                self.db_updated.setText(
                    f"Updated {modified.strftime('%d %b %Y · %I:%M %p')}  ·  "
                    "Automatically selected"
                )
                self.db_value.setText("Ready")
                self.db_pill.setText("●  PO database ready")
                self.side_status_text.setText("Ready")
                self.side_dot.setStyleSheet(
                    "QFrame#statusDot { background:#22C55E; border-radius:4px; }"
                )
            except Exception:
                self.db_filename.setText("No valid PO database found")
                self.db_updated.setText("Add the daily SQL extract to the SQL PO Database folder.")
                self.db_value.setText("Missing")
                self.db_pill.setText("●  PO database needed")
                self.side_status_text.setText("Needs attention")
                self.side_dot.setStyleSheet(
                    "QFrame#statusDot { background:#F59E0B; border-radius:4px; }"
                )

        # ----------------------------------------------------
        # Processing
        # ----------------------------------------------------

        def _start(self):
            pending = discover_batch_folders()
            if not pending:
                QMessageBox.information(
                    self,
                    "Nothing to process",
                    "There are no invoice batches waiting in the Invoice & BOE folder."
                )
                return

            try:
                # Do not read Excel on the GUI thread.  This check is only a
                # filesystem lookup, so the Run button responds immediately.
                find_latest_po_database()
            except Exception as exc:
                QMessageBox.warning(
                    self,
                    "PO database needed",
                    f"The daily PO database could not be found.\n\n{exc}"
                )
                return

            self.running = True
            self.stage = 0
            self.spin = 0
            self.activity.clear()
            self._set_running(True)
            self._switch(0)

            self.hero_title.setText("Working on it…")
            self.hero_text.setText("You can leave this window open — the automation is running in the background.")
            self.running_detail.setText(f"Starting {len(pending)} batch{'es' if len(pending) != 1 else ''}…")
            self.running_detail.show()

            self.kicker.setText("●  PROCESSING")
            self.kicker.setStyleSheet("color:#6578B8; font-size:9px; font-weight:900; letter-spacing:1.2px;")
            self.run_button.setText("Processing…")
            self.progress.setRange(0, 0)
            self.progress.show()
            self.stop_button.show()

            self.side_status_text.setText("Processing")
            self.side_dot.setStyleSheet(
                "QFrame#statusDot { background:#6578B8; border-radius:4px; }"
            )
            self.activity_status.setText("●  Processing")
            self.activity_status.setStyleSheet(
                "background:#F3F5FF; border:1px solid #DCE2F6; color:#5367A3; "
                "border-radius:14px; padding:7px 11px; font-size:9px; font-weight:750;"
            )

            self.worker = Worker()
            self.worker.event_signal.connect(self._event)
            self.worker.finished_signal.connect(self._finished)
            self.worker.error_signal.connect(self._failed)
            self.worker.start()

        def _stop(self):
            if self.worker and self.worker.isRunning():
                self.worker.request_stop()
                self.stop_button.setEnabled(False)
                self.running_detail.setText("Stop requested — finishing the current batch…")
                self._log("Stop requested. The current batch will finish before stopping.")

        def _set_running(self, running):
            self.run_button.setEnabled(not running)
            self.refresh_btn.setEnabled(not running)
            if not running:
                self.stop_button.hide()
                self.stop_button.setEnabled(True)

        def _event(self, kind, payload):
            if kind == "batch_start":
                self.stage = 0
                self.running_detail.setText(
                    f"Batch {payload['index']} of {payload['total']}  ·  {payload['batch']}"
                )
                self._log(f"▶  {payload['batch']}   ({payload['index']}/{payload['total']})")
                self._set_stage(0)
            elif kind == "batch_success":
                self._set_stage(3)
                self._log(f"✓  {payload['batch']} completed")
                self.running_detail.setText(f"Finished  ·  {payload['batch']}")
            elif kind == "batch_failed":
                self._log(f"✕  {payload['batch']} needs attention")
                self.running_detail.setText(f"Attention needed  ·  {payload['batch']}")
            elif kind == "stopped":
                self._log(str(payload))
            elif kind == "info":
                self._log(str(payload))

        def _set_stage(self, active):
            names = ("Read", "Match", "Build", "Finish")
            for i, label in enumerate(self.stage_labels):
                if i < active:
                    label.setText("✓  " + names[i])
                    label.setStyleSheet("color:#4CAF7A; font-size:9px; font-weight:800;")
                elif i == active:
                    label.setText("●  " + names[i])
                    label.setStyleSheet("color:#6578B8; font-size:9px; font-weight:800;")
                else:
                    label.setText("○  " + names[i])
                    label.setStyleSheet("color:#A1A8B4; font-size:9px; font-weight:700;")

        def _animate(self):
            if not self.running:
                return

            self.spin += 1
            # Gentle stage motion, not a distracting spinner.
            if self.spin % 12 == 0:
                self.stage = min(3, self.stage + 1)
                self._set_stage(self.stage)

            dots = [".  ", ".. ", "..."]
            self.kicker.setText("●  PROCESSING" + dots[(self.spin // 4) % 3])

        def _finished(self, results):
            self.running = False
            self._set_running(False)
            self.progress.hide()
            self.running_detail.hide()

            success = sum(1 for r in results if r.get("status") == "SUCCESS")
            failed = sum(1 for r in results if r.get("status") == "FAILED")

            self.kicker.setText("COMPLETE")
            self.kicker.setStyleSheet("color:#4CAF7A; font-size:9px; font-weight:900; letter-spacing:1.2px;")
            self.hero_title.setText("All done.")
            if failed:
                self.hero_text.setText(
                    f"{success} batch{'es' if success != 1 else ''} completed. "
                    f"{failed} batch{'es' if failed != 1 else ''} need attention."
                )
            else:
                self.hero_text.setText(
                    f"{success} batch{'es' if success != 1 else ''} completed successfully."
                )

            self.run_button.setText("▶  Run again")
            self.side_status_text.setText("Ready")
            self.side_dot.setStyleSheet(
                "QFrame#statusDot { background:#22C55E; border-radius:4px; }"
            )
            self.activity_status.setText("✓  Complete")
            self.activity_status.setStyleSheet(
                "background:#F0FDF4; border:1px solid #CDEFD7; color:#15803D; "
                "border-radius:14px; padding:7px 11px; font-size:9px; font-weight:750;"
            )

            self.last_run.setText(
                f"{success} completed"
                + (f"  ·  {failed} need attention" if failed else "")
                + "  ·  Output is ready."
            )
            self._log(f"✓  Run complete  ·  {success} successful  ·  {failed} failed")
            self._refresh()
            self.worker = None

        def _failed(self, message):
            self.running = False
            self._set_running(False)
            self.progress.hide()
            self.running_detail.hide()
            self.kicker.setText("ATTENTION")
            self.kicker.setStyleSheet("color:#C2410C; font-size:9px; font-weight:900; letter-spacing:1.2px;")
            self.hero_title.setText("Something needs attention.")
            self.hero_text.setText("The automation stopped before completing the run.")
            self.side_status_text.setText("Needs attention")
            self.side_dot.setStyleSheet(
                "QFrame#statusDot { background:#F59E0B; border-radius:4px; }"
            )
            self._log(f"✕  Automation error: {message}")
            QMessageBox.critical(self, "Automation error", message)
            self.worker = None

        # ----------------------------------------------------
        # Database details / activity / folders
        # ----------------------------------------------------

        def _db_details(self):
            try:
                db = load_sql_po_database()
                modified = datetime.fromtimestamp(db["file"].stat().st_mtime)
                text = (
                    f"<div style='font-family:Segoe UI; font-size:10pt;'>"
                    f"<b style='font-size:14pt;'>{db['file'].name}</b><br><br>"
                    f"<b>{db['original_rows']:,}</b> records in the latest extract<br>"
                    f"<b>{db['duplicate_rows_removed']:,}</b> duplicate business rows ignored<br>"
                    f"<b>{db['unique_key_count']:,}</b> unique PO + Customer Part keys<br>"
                    f"<b>{db['usable_key_count']:,}</b> safely usable keys<br>"
                    f"<b>{db['ambiguous_key_count']:,}</b> PO + Customer Part keys flagged for review<br><br>"
                    f"Updated {modified.strftime('%d %b %Y at %I:%M %p')}<br><br>"
                    f"<span style='color:#667085;'>Older daily files can remain in the folder. "
                    f"The newest modified Excel file is selected automatically.</span>"
                    f"</div>"
                )
                QMessageBox.information(self, "PO database details", text)
            except Exception as exc:
                QMessageBox.warning(self, "PO database", str(exc))

        def _log(self, message):
            self.activity.appendPlainText(
                f"[{datetime.now().strftime('%H:%M:%S')}]  {message}"
            )

        def _open_folder(self, folder):
            try:
                folder.mkdir(parents=True, exist_ok=True)
                os.startfile(str(folder))
            except Exception as exc:
                QMessageBox.warning(self, "Open folder", str(exc))

        def closeEvent(self, event):
            if self.worker and self.worker.isRunning():
                answer = QMessageBox.question(
                    self,
                    "Automation is running",
                    "The automation is still working.\n\nStop after the current batch and close?",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No
                )
                if answer == QMessageBox.Yes:
                    self.worker.request_stop()
                    self.worker.wait(3500)
                    event.accept()
                else:
                    event.ignore()
            else:
                event.accept()

    app = QApplication.instance() or QApplication(sys.argv)
    app.setApplicationName("Axalta Custom Invoice Automation")
    app.setStyle(QStyleFactory.create("Fusion"))
    app.setQuitOnLastWindowClosed(True)

    # Softer application font rendering / hierarchy.
    app.setFont(QFont("Aptos", 10))

    window = MainWindow()
    window.show()
    return app.exec()


def main():
    if "--cli" in sys.argv:
        process_all_batches()
        return
    launch_gui()


if __name__ == "__main__":
    main()
