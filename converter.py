from __future__ import annotations

from copy import copy
from dataclasses import dataclass
import io
from pathlib import Path
from typing import BinaryIO

import openpyxl
from openpyxl.utils import get_column_letter
import pandas as pd

REQUIRED_COLUMNS: tuple[str, ...] = (
    "Timestamp",
    "Member 1 Name",
    "Member 1 Sap",
    "Member 2 Name",
    "Member 2 Sap",
    "Project Title",
    "Project Description",
)

HEADER_ROW = 2
DATA_START_ROW = 3
DEFAULT_TEMPLATE_PATH = Path(__file__).resolve().parent / "template.xlsx"


class MissingColumnsError(ValueError):
    """Raised when the uploaded form file is missing one or more required columns."""

    def __init__(self, missing_columns: list[str]) -> None:
        self.missing_columns = missing_columns
        cols_str = ", ".join(missing_columns)
        super().__init__(f"Missing required column(s): {cols_str}")


@dataclass(frozen=True)
class StudentRow:
    student_id: str
    student_name: str
    program: str
    project_id: str
    project_title: str


@dataclass(frozen=True)
class ConversionResult:
    excel_bytes: bytes
    warnings: list[str]
    group_count: int
    student_count: int


def _clean_str(value: object) -> str:
    """Convert cell value to a trimmed string, treating NaN/None as empty."""
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    if text.lower() == "nan":
        return ""
    return text


def _clean_sap(value: object) -> str:
    """Normalize a SAP ID value without leaving trailing '.0' from float parsing."""
    text = _clean_str(value)
    if text.endswith(".0") and text[:-2].isdigit():
        return text[:-2]
    return text


def read_form_dataframe(file_obj: BinaryIO, filename: str) -> pd.DataFrame:
    """Read an uploaded CSV or XLSX file from memory into a DataFrame."""
    suffix = Path(filename).suffix.lower()
    if hasattr(file_obj, "seek"):
        file_obj.seek(0)

    if suffix == ".csv":
        df = pd.read_csv(file_obj, dtype=str, keep_default_na=True)
    elif suffix == ".xlsx":
        df = pd.read_excel(file_obj, dtype=str, engine="openpyxl")
    else:
        raise ValueError("Unsupported file format. Please upload a .csv or .xlsx file.")

    df.columns = [str(col).strip() for col in df.columns]
    return df


def validate_columns(df: pd.DataFrame) -> None:
    """Ensure all required Google Form columns exist."""
    missing = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing:
        raise MissingColumnsError(missing)


def _resolve_program_columns(columns: pd.Index) -> tuple[str | None, str | None]:
    """Resolve Member 1 and Member 2 program column names from the DataFrame columns."""
    program_cols = [col for col in columns if "program" in col.lower()]
    if not program_cols:
        return None, None

    m1_col = next((c for c in program_cols if "member 1" in c.lower()), None)
    m2_col = next((c for c in program_cols if "member 2" in c.lower()), None)
    shared_col = next(
        (c for c in program_cols if "member 1" not in c.lower() and "member 2" not in c.lower()),
        None,
    )
    return m1_col or shared_col, m2_col or shared_col


def _extract_groups(
    df: pd.DataFrame,
) -> tuple[list[tuple[str, list[tuple[str, str, str]]]], list[str]]:
    """
    Parse form responses, resolve duplicate SAP IDs by keeping the latest submission,
    and return (groups, warnings) where each group is (project_title, [(sap, name, program), ...]).
    """
    validate_columns(df)

    working = df.dropna(how="all").copy()
    if working.empty:
        return [], []

    m1_prog_col, m2_prog_col = _resolve_program_columns(working.columns)

    working["_orig_order"] = range(len(working))
    working["_parsed_ts"] = pd.to_datetime(working["Timestamp"], errors="coerce")

    # Sort ascending so later submissions come after earlier ones;
    # rows with identical or unparseable timestamps preserve original order.
    working = working.sort_values(
        by=["_parsed_ts", "_orig_order"],
        ascending=[True, True],
        na_position="first",
        kind="mergesort",
    )

    submissions: list[dict] = []
    for _, row in working.iterrows():
        m1_name = _clean_str(row["Member 1 Name"])
        m1_sap = _clean_sap(row["Member 1 Sap"])
        m1_prog = _clean_str(row[m1_prog_col]) if m1_prog_col else ""
        m2_name = _clean_str(row["Member 2 Name"])
        m2_sap = _clean_sap(row["Member 2 Sap"])
        m2_prog = _clean_str(row[m2_prog_col]) if m2_prog_col else ""
        title = _clean_str(row["Project Title"])

        members: list[tuple[str, str, str]] = []
        if m1_sap or m1_name:
            members.append((m1_sap, m1_name, m1_prog))
        if m2_sap or m2_name:
            if m2_sap and m2_sap == m1_sap:
                # Same SAP listed twice in one submission; keep Member 1.
                pass
            else:
                members.append((m2_sap, m2_name, m2_prog))

        if not members:
            continue

        submissions.append({"title": title, "members": members})

    # Walk from latest to earliest so each SAP ID is kept only in its latest submission.
    seen_saps: set[str] = set()
    duplicate_saps: list[str] = []
    deduped_reversed: list[tuple[str, list[tuple[str, str, str]]]] = []

    for sub in reversed(submissions):
        kept_members: list[tuple[str, str, str]] = []
        for sap, name, prog in sub["members"]:
            if sap:
                if sap in seen_saps:
                    if sap not in duplicate_saps:
                        duplicate_saps.append(sap)
                    continue
                seen_saps.add(sap)
            kept_members.append((sap, name, prog))

        if kept_members:
            deduped_reversed.append((sub["title"], kept_members))

    groups = list(reversed(deduped_reversed))
    warnings = [
        f"Duplicate SAP ID '{sap}' found; kept the latest submission."
        for sap in reversed(duplicate_saps)
    ]
    return groups, warnings


def _copy_row_style(ws: openpyxl.worksheet.worksheet.Worksheet, src_row: int, dst_row: int) -> None:
    """Copy cell styles and row height from src_row to dst_row for columns A-F."""
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for col_idx in range(1, 7):
        src_cell = ws.cell(src_row, col_idx)
        dst_cell = ws.cell(dst_row, col_idx)
        if src_cell.has_style:
            dst_cell.font = copy(src_cell.font)
            dst_cell.border = copy(src_cell.border)
            dst_cell.fill = copy(src_cell.fill)
            dst_cell.number_format = src_cell.number_format
            dst_cell.protection = copy(src_cell.protection)
            dst_cell.alignment = copy(src_cell.alignment)


def build_workbook_from_dataframe(
    df: pd.DataFrame,
    template_path: Path = DEFAULT_TEMPLATE_PATH,
) -> ConversionResult:
    """Convert a Google Form DataFrame into a filled Excel workbook in memory."""
    groups, warnings = _extract_groups(df)

    wb = openpyxl.load_workbook(template_path)
    ws = wb.active

    # Determine how many pre-numbered template rows exist (e.g., Sr. # 1..69 in rows 3..71).
    last_template_sr_row = DATA_START_ROW - 1
    for r in range(DATA_START_ROW, ws.max_row + 1):
        if ws.cell(r, 1).value is not None:
            last_template_sr_row = r

    current_row = DATA_START_ROW
    sr_no = 1

    for group_idx, (project_title, members) in enumerate(groups, start=1):
        project_id = f"P{group_idx:02d}"
        group_start_row = current_row

        for sap, name, program in members:
            if current_row > last_template_sr_row and current_row > DATA_START_ROW:
                _copy_row_style(ws, DATA_START_ROW, current_row)

            ws.cell(current_row, 1, value=sr_no)
            ws.cell(current_row, 2, value=sap)
            ws.cell(current_row, 3, value=name)
            ws.cell(current_row, 4, value=program or None)
            ws.cell(current_row, 5, value=project_id)
            ws.cell(current_row, 6, value=project_title)

            sr_no += 1
            current_row += 1

        group_end_row = current_row - 1
        if group_end_row > group_start_row:
            for col_idx in (5, 6):
                col_letter = get_column_letter(col_idx)
                ws.merge_cells(f"{col_letter}{group_start_row}:{col_letter}{group_end_row}")

    # Clear any remaining pre-filled Sr. # values below the last student row.
    for r in range(current_row, last_template_sr_row + 1):
        ws.cell(r, 1).value = None

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return ConversionResult(
        excel_bytes=output.getvalue(),
        warnings=warnings,
        group_count=len(groups),
        student_count=sr_no - 1,
    )


def convert_uploaded_file(
    file_obj: BinaryIO,
    filename: str,
    template_path: Path = DEFAULT_TEMPLATE_PATH,
) -> ConversionResult:
    """Read an uploaded CSV/XLSX file in memory and return the filled template bytes."""
    df = read_form_dataframe(file_obj, filename)
    return build_workbook_from_dataframe(df, template_path=template_path)
