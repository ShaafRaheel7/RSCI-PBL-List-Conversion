from __future__ import annotations

import io
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from converter import (
    DEFAULT_TEMPLATE_PATH,
    MissingColumnsError,
    REQUIRED_COLUMNS,
    convert_uploaded_file,
)


def _make_csv_bytes(rows: list[dict[str, str]], columns: list[str] | None = None) -> io.BytesIO:
    df = pd.DataFrame(rows, columns=columns or list(REQUIRED_COLUMNS))
    buf = io.BytesIO()
    df.to_csv(buf, index=False)
    buf.seek(0)
    return buf


def _make_xlsx_bytes(rows: list[dict[str, str]], columns: list[str] | None = None) -> io.BytesIO:
    df = pd.DataFrame(rows, columns=columns or list(REQUIRED_COLUMNS))
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)
    buf.seek(0)
    return buf


def _load_output_ws(excel_bytes: bytes):
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes))
    return wb, wb.active


def test_csv_conversion_single_and_two_member_groups() -> None:
    rows = [
        {
            "Timestamp": "2026-10-01 09:00:00",
            "Member 1 Name": "Ali Khan",
            "Member 1 Sap": "701001",
            "Member 2 Name": "Sara Ahmed",
            "Member 2 Sap": "701002",
            "Project Title": "Smart Attendance",
            "Project Description": "Face recognition system",
        },
        {
            "Timestamp": "2026-10-01 09:05:00",
            "Member 1 Name": "Bilal Raza",
            "Member 1 Sap": "701003",
            "Member 2 Name": "",
            "Member 2 Sap": "",
            "Project Title": "Budget Tracker",
            "Project Description": "Personal finance app",
        },
    ]

    result = convert_uploaded_file(_make_csv_bytes(rows), "responses.csv")
    assert result.warnings == []
    assert result.group_count == 2
    assert result.student_count == 3

    template_wb = openpyxl.load_workbook(DEFAULT_TEMPLATE_PATH)
    expected_title = template_wb.active.title
    template_wb.close()

    wb, ws = _load_output_ws(result.excel_bytes)
    assert ws.title == expected_title

    # Row 2 headers intact
    headers = [ws.cell(2, c).value for c in range(1, 7)]
    assert headers == ["Sr. #", "Student ID", "Student Name", "Program", "Project ID", "Project Title"]

    # Group 1 (2 members -> rows 3 and 4; no Program column so Program is blank)
    assert [ws.cell(3, c).value for c in range(1, 7)] == [
        1, "701001", "Ali Khan", None, "P01", "Smart Attendance"
    ]
    assert [ws.cell(4, c).value for c in range(1, 5)] == [
        2, "701002", "Sara Ahmed", None
    ]

    # Group 2 (1 member -> row 5)
    assert [ws.cell(5, c).value for c in range(1, 7)] == [
        3, "701003", "Bilal Raza", None, "P02", "Budget Tracker"
    ]

    # Merged cells for Group 1 Project ID (E3:E4) and Project Title (F3:F4), none for Group 2
    merged = {str(r) for r in ws.merged_cells.ranges}
    assert merged == {"E3:E4", "F3:F4"}

    # Unused pre-numbered Sr. # rows cleared
    assert ws.cell(6, 1).value is None
    assert ws.cell(71, 1).value is None

    # Template formatting preserved (header fill + data cell borders)
    assert ws.cell(2, 1).fill.fill_type == "solid"
    assert ws.cell(3, 2).border.top.style is not None
    wb.close()


def test_xlsx_conversion_preserves_sap_without_decimal() -> None:
    rows = [
        {
            "Timestamp": "2026-10-01 10:00:00",
            "Member 1 Name": "Hina Tariq",
            "Member 1 Sap": "701010",
            "Member 2 Name": "",
            "Member 2 Sap": "",
            "Project Title": "Library Bot",
            "Project Description": "Chatbot for library",
        },
        {
            "Timestamp": "2026-10-01 10:05:00",
            "Member 1 Name": "Usman Ali",
            "Member 1 Sap": "701011",
            "Member 2 Name": "Zainab Noor",
            "Member 2 Sap": "701012",
            "Project Title": "Campus Map",
            "Project Description": "Interactive map",
        },
    ]

    result = convert_uploaded_file(_make_xlsx_bytes(rows), "responses.xlsx")
    assert result.group_count == 2
    assert result.student_count == 3

    _, ws = _load_output_ws(result.excel_bytes)
    assert ws.cell(3, 2).value == "701010"
    assert ws.cell(4, 2).value == "701011"
    assert ws.cell(5, 2).value == "701012"
    assert {str(r) for r in ws.merged_cells.ranges} == {"E4:E5", "F4:F5"}


def test_duplicate_sap_keeps_latest_submission_and_warns() -> None:
    rows = [
        {
            "Timestamp": "2026-10-01 08:00:00",
            "Member 1 Name": "Ali Khan",
            "Member 1 Sap": "701001",
            "Member 2 Name": "Old Partner",
            "Member 2 Sap": "701099",
            "Project Title": "Old Title",
            "Project Description": "First attempt",
        },
        {
            "Timestamp": "2026-10-01 09:00:00",
            "Member 1 Name": "Other Student",
            "Member 1 Sap": "701050",
            "Member 2 Name": "",
            "Member 2 Sap": "",
            "Project Title": "Solo Project",
            "Project Description": "Solo",
        },
        {
            "Timestamp": "2026-10-01 10:00:00",
            "Member 1 Name": "Ali Khan",
            "Member 1 Sap": "701001",
            "Member 2 Name": "New Partner",
            "Member 2 Sap": "701002",
            "Project Title": "Updated Title",
            "Project Description": "Latest attempt",
        },
    ]

    result = convert_uploaded_file(_make_csv_bytes(rows), "dups.csv")
    assert len(result.warnings) == 1
    assert "701001" in result.warnings[0]

    _, ws = _load_output_ws(result.excel_bytes)
    # 701001 should only appear in the latest group with "Updated Title"
    saps = [ws.cell(r, 2).value for r in range(3, 3 + result.student_count)]
    assert saps.count("701001") == 1
    assert "701099" in saps
    assert "701050" in saps
    assert "701002" in saps

    # Verify latest group has Ali Khan + New Partner under Updated Title
    last_group_start = 3 + result.student_count - 2
    assert ws.cell(last_group_start, 2).value == "701001"
    assert ws.cell(last_group_start + 1, 2).value == "701002"
    assert ws.cell(last_group_start, 6).value == "Updated Title"


def test_missing_required_column_raises_with_column_name() -> None:
    cols_without_title = [c for c in REQUIRED_COLUMNS if c != "Project Title"]
    rows = [
        {
            "Timestamp": "2026-10-01 09:00:00",
            "Member 1 Name": "Ali Khan",
            "Member 1 Sap": "701001",
            "Member 2 Name": "",
            "Member 2 Sap": "",
            "Project Description": "Desc",
        }
    ]

    with pytest.raises(MissingColumnsError) as exc_info:
        convert_uploaded_file(_make_csv_bytes(rows, columns=cols_without_title), "bad.csv")

    assert "Project Title" in str(exc_info.value)
    assert exc_info.value.missing_columns == ["Project Title"]


def test_more_than_69_students_copies_template_styles() -> None:
    # 40 two-member groups = 80 students (> 69 pre-numbered template rows)
    rows = [
        {
            "Timestamp": f"2026-10-01 09:{i:02d}:00",
            "Member 1 Name": f"Student {i}A",
            "Member 1 Sap": f"702{i:03d}1",
            "Member 2 Name": f"Student {i}B",
            "Member 2 Sap": f"702{i:03d}2",
            "Project Title": f"Project {i}",
            "Project Description": "Desc",
        }
        for i in range(1, 41)
    ]

    result = convert_uploaded_file(_make_csv_bytes(rows), "many.csv")
    assert result.group_count == 40
    assert result.student_count == 80

    _, ws = _load_output_ws(result.excel_bytes)
    # Row 82 is the 80th student (row 3 + 79)
    assert ws.cell(82, 1).value == 80
    assert ws.cell(82, 4).value is None
    assert ws.cell(81, 5).value == "P40"
    assert ws.cell(82, 2).border.top.style is not None
    assert "E81:E82" in {str(r) for r in ws.merged_cells.ranges}
    assert "F81:F82" in {str(r) for r in ws.merged_cells.ranges}


def test_template_file_not_modified_on_disk() -> None:
    before = Path(DEFAULT_TEMPLATE_PATH).read_bytes()
    rows = [
        {
            "Timestamp": "2026-10-01 09:00:00",
            "Member 1 Name": "Test User",
            "Member 1 Sap": "709999",
            "Member 2 Name": "",
            "Member 2 Sap": "",
            "Project Title": "Test Project",
            "Project Description": "Desc",
        }
    ]
    convert_uploaded_file(_make_csv_bytes(rows), "test.csv")
    after = Path(DEFAULT_TEMPLATE_PATH).read_bytes()
    assert before == after


def test_shared_program_column_case_insensitive_and_blank_cells() -> None:
    cols = [*REQUIRED_COLUMNS, "degree program"]
    rows = [
        {
            "Timestamp": "2026-10-01 09:00:00",
            "Member 1 Name": "Ali Khan",
            "Member 1 Sap": "701001",
            "Member 2 Name": "Sara Ahmed",
            "Member 2 Sap": "701002",
            "Project Title": "Smart Attendance",
            "Project Description": "Desc",
            "degree program": "BSAI",
        },
        {
            "Timestamp": "2026-10-01 09:05:00",
            "Member 1 Name": "Bilal Raza",
            "Member 1 Sap": "701003",
            "Member 2 Name": "",
            "Member 2 Sap": "",
            "Project Title": "Budget Tracker",
            "Project Description": "Desc",
            "degree program": "",
        },
    ]

    result = convert_uploaded_file(_make_csv_bytes(rows, columns=cols), "shared_prog.csv")
    _, ws = _load_output_ws(result.excel_bytes)

    assert ws.cell(3, 4).value == "BSAI"
    assert ws.cell(4, 4).value == "BSAI"
    assert ws.cell(5, 4).value is None


def test_separate_member_program_columns_and_empty_cell() -> None:
    cols = [*REQUIRED_COLUMNS, "member 1 program", "Member 2 Program"]
    rows = [
        {
            "Timestamp": "2026-10-01 09:00:00",
            "Member 1 Name": "Ali Khan",
            "Member 1 Sap": "701001",
            "Member 2 Name": "Sara Ahmed",
            "Member 2 Sap": "701002",
            "Project Title": "Cross-Disciplinary App",
            "Project Description": "Desc",
            "member 1 program": "BSCS",
            "Member 2 Program": "BSSE",
        },
        {
            "Timestamp": "2026-10-01 09:05:00",
            "Member 1 Name": "Hina Tariq",
            "Member 1 Sap": "701003",
            "Member 2 Name": "Usman Ali",
            "Member 2 Sap": "701004",
            "Project Title": "Data Tool",
            "Project Description": "Desc",
            "member 1 program": "BSDS",
            "Member 2 Program": "",
        },
    ]

    result = convert_uploaded_file(_make_xlsx_bytes(rows, columns=cols), "per_member_prog.xlsx")
    _, ws = _load_output_ws(result.excel_bytes)

    assert ws.cell(3, 4).value == "BSCS"
    assert ws.cell(4, 4).value == "BSSE"
    assert ws.cell(5, 4).value == "BSDS"
    assert ws.cell(6, 4).value is None


def test_duplicate_sap_takes_program_from_latest_submission() -> None:
    cols = [*REQUIRED_COLUMNS, "Member 1 Program", "Member 2 Program"]
    rows = [
        {
            "Timestamp": "2026-10-01 08:00:00",
            "Member 1 Name": "Ali Khan",
            "Member 1 Sap": "701001",
            "Member 2 Name": "",
            "Member 2 Sap": "",
            "Project Title": "Old Project",
            "Project Description": "Old",
            "Member 1 Program": "BSIT",
            "Member 2 Program": "",
        },
        {
            "Timestamp": "2026-10-01 10:00:00",
            "Member 1 Name": "Ali Khan",
            "Member 1 Sap": "701001",
            "Member 2 Name": "Sara Ahmed",
            "Member 2 Sap": "701002",
            "Project Title": "New Project",
            "Project Description": "New",
            "Member 1 Program": "BSCS",
            "Member 2 Program": "BSAI",
        },
    ]

    result = convert_uploaded_file(_make_csv_bytes(rows, columns=cols), "dup_prog.csv")
    assert len(result.warnings) == 1
    assert "701001" in result.warnings[0]
    assert result.student_count == 2

    _, ws = _load_output_ws(result.excel_bytes)
    assert ws.cell(3, 2).value == "701001"
    assert ws.cell(3, 4).value == "BSCS"
    assert ws.cell(4, 2).value == "701002"
    assert ws.cell(4, 4).value == "BSAI"

