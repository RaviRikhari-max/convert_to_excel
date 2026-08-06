from __future__ import annotations

import re
from io import BytesIO
from typing import Iterable

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

DEFAULT_HEADERS = [
    "RawCompanyName",
    "Company",
    "Address",
    "City",
    "State",
    "Zip",
    "Country",
    "PhoneResearch",
    "Website",
    "SIC",
    "NAICS",
    "NoOfEmployees(This site only)",
    "LineOfBusiness",
    "ParentName",
    "Match Confidence",
    "Notes",
]

SAMPLE_INPUT = """RawCompanyName = Lotus Connect Llc
Company = Lotus Connect LLC
Address =
City = Kearny
State = NJ
Zip = 07032
Country = USA
PhoneResearch =
Website =
SIC = 5065
NAICS = 423690
NoOfEmployees(This site only) =
LineOfBusiness = Electronic parts wholesaler
ParentName =
Match Confidence = MEDIUM
Notes = Company identity requires verification.

RawCompanyName = Mathews Plbg & Htg Inc
Company = Mathews Plumbing & Heating, Inc.
Address = 190 Stanley Street
City = Idaho Falls
State = ID
Zip = 83401
Country = USA
PhoneResearch =
Website =
SIC = 1711
NAICS = 238220
NoOfEmployees(This site only) =
LineOfBusiness = Plumbing and HVAC contractor
ParentName =
Match Confidence = HIGH
Notes ="""


def normalize_key(value: str) -> str:
    """Return a comparison-friendly form of a header name."""
    return re.sub(r"[^a-z0-9]", "", value.lower())


HEADER_ALIASES = {
    "rawcompanyname": "RawCompanyName",
    "rawcompany": "RawCompanyName",
    "company": "Company",
    "companyname": "Company",
    "address": "Address",
    "streetaddress": "Address",
    "city": "City",
    "state": "State",
    "province": "State",
    "stateprovince": "State",
    "zip": "Zip",
    "zipcode": "Zip",
    "postal": "Zip",
    "postalcode": "Zip",
    "country": "Country",
    "phone": "PhoneResearch",
    "phonenumber": "PhoneResearch",
    "phoneresearch": "PhoneResearch",
    "website": "Website",
    "webaddress": "Website",
    "sic": "SIC",
    "naics": "NAICS",
    "employees": "NoOfEmployees(This site only)",
    "noofemployees": "NoOfEmployees(This site only)",
    "noofemployeesthissiteonly": "NoOfEmployees(This site only)",
    "lineofbusiness": "LineOfBusiness",
    "lob": "LineOfBusiness",
    "parent": "ParentName",
    "parentname": "ParentName",
    "matchconfidence": "Match Confidence",
    "confidence": "Match Confidence",
    "notes": "Notes",
}


def clean_headers(raw_headers: Iterable[str]) -> list[str]:
    """Remove blank and duplicate headers while preserving order."""
    cleaned: list[str] = []
    seen: set[str] = set()
    for header in raw_headers:
        header = header.strip()
        if not header:
            continue
        marker = normalize_key(header)
        if marker not in seen:
            cleaned.append(header)
            seen.add(marker)
    return cleaned


def canonicalize_header(header: str, preferred_headers: list[str]) -> str:
    """Map common header variations to the configured header spelling."""
    normalized = normalize_key(header)

    preferred_lookup = {normalize_key(item): item for item in preferred_headers}
    if normalized in preferred_lookup:
        return preferred_lookup[normalized]

    alias = HEADER_ALIASES.get(normalized)
    if alias:
        alias_normalized = normalize_key(alias)
        return preferred_lookup.get(alias_normalized, alias)

    return header.strip()


def parse_company_records(
    raw_text: str, preferred_headers: list[str]
) -> tuple[list[dict[str, str]], list[str], list[str]]:
    """
    Parse records written as `Header = value`.

    Records may be separated by blank lines. A repeated Company or
    RawCompanyName header also starts a new record, which helps when users paste
    records without blank lines.
    """
    records: list[dict[str, str]] = []
    current: dict[str, str] = {}
    discovered_headers: list[str] = []
    warnings: list[str] = []

    def commit_current() -> None:
        nonlocal current
        if current and any(value.strip() for value in current.values()):
            records.append(current)
        current = {}

    for line_number, original_line in enumerate(raw_text.splitlines(), start=1):
        line = original_line.strip()

        if not line:
            commit_current()
            continue

        if "=" not in line:
            warnings.append(
                f"Line {line_number} was ignored because it does not contain '=': "
                f"{original_line[:100]}"
            )
            continue

        raw_key, raw_value = line.split("=", 1)
        key = canonicalize_header(raw_key, preferred_headers)
        value = raw_value.strip()

        if not key:
            warnings.append(f"Line {line_number} was ignored because its header is blank.")
            continue

        # This allows multiple records even when no blank line was pasted.
        if key in {"RawCompanyName", "Company"} and key in current:
            commit_current()
        elif key in current:
            warnings.append(
                f"Line {line_number} repeats '{key}' in the same record; "
                "the later value was used."
            )

        current[key] = value
        if key not in preferred_headers and key not in discovered_headers:
            discovered_headers.append(key)

    commit_current()
    return records, discovered_headers, warnings


def records_to_dataframe(
    records: list[dict[str, str]], headers: list[str]
) -> pd.DataFrame:
    """Create a text-only DataFrame in the requested column order."""
    rows = [[record.get(header, "") for header in headers] for record in records]
    return pd.DataFrame(rows, columns=headers, dtype=str).fillna("")


def safe_sheet_name(value: str) -> str:
    """Make a valid Excel worksheet name."""
    value = re.sub(r"[\\/*?:\[\]]", "_", value.strip())
    return (value or "Company Data")[:31]


def safe_filename(value: str) -> str:
    """Make a safe Windows filename ending in .xlsx."""
    value = re.sub(r"[<>:\"/\\|?*]", "_", value.strip())
    value = value.rstrip(". ") or "company_data"
    if not value.lower().endswith(".xlsx"):
        value += ".xlsx"
    return value


def dataframe_to_excel_bytes(df: pd.DataFrame, sheet_name: str) -> bytes:
    """Create a formatted Excel workbook while preserving every value as text."""
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = safe_sheet_name(sheet_name)
    worksheet.freeze_panes = "A2"
    worksheet.sheet_view.showGridLines = False

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_gray = Side(style="thin", color="D9E1F2")
    cell_border = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    data_alignment = Alignment(vertical="top", wrap_text=True)

    # Header row
    for column_index, header in enumerate(df.columns, start=1):
        cell = worksheet.cell(row=1, column=column_index, value=str(header))
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = cell_border

    # Data rows. Setting data_type to "s" prevents values beginning with '='
    # from becoming Excel formulas and preserves leading zeroes.
    for row_index, row in enumerate(df.itertuples(index=False, name=None), start=2):
        for column_index, value in enumerate(row, start=1):
            text_value = "" if pd.isna(value) else str(value)
            cell = worksheet.cell(row=row_index, column=column_index, value=text_value)
            cell.data_type = "s"
            cell.number_format = "@"
            cell.alignment = data_alignment
            cell.border = cell_border

    worksheet.row_dimensions[1].height = 34

    # Sensible widths with upper limits so long notes do not create huge columns.
    text_heavy_headers = {"Address", "LineOfBusiness", "Notes"}
    for column_index, header in enumerate(df.columns, start=1):
        values = [str(header)] + [str(value) for value in df.iloc[:, column_index - 1].tolist()]
        calculated_width = max((len(value) for value in values), default=10) + 2
        maximum_width = 45 if header in text_heavy_headers else 28
        minimum_width = 12
        worksheet.column_dimensions[get_column_letter(column_index)].width = min(
            max(calculated_width, minimum_width), maximum_width
        )

    # Add an Excel table when at least one data row exists.
    if len(df) > 0 and len(df.columns) > 0:
        last_column = get_column_letter(len(df.columns))
        table_reference = f"A1:{last_column}{len(df) + 1}"
        table = Table(displayName="CompanyDataTable", ref=table_reference)
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        worksheet.add_table(table)

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return output.getvalue()


