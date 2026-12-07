from fastmcp import FastMCP

mcp = FastMCP()

import openpyxl
import pandas as pd

from pathlib import Path
import os
import re


# Assumed to be imported by you: os, re, pandas as pd, openpyxl, pathlib.Path
# Storage root: env var EXCEL_MCP_STORAGE_DIR (default: ./excel_files, created if missing).




@mcp.tool()
def create_excel_file(file_name: str) -> dict:
    """
    Create a new, empty .xlsx workbook inside the configured storage directory.

    The storage directory is read from the EXCEL_MCP_STORAGE_DIR environment variable
    (default: "./excel_files"). Existing files are never overwritten.

    Args:
        file_name: Plain file name such as "sales.xlsx" or "sales". The ".xlsx" extension is
            added automatically if no extension is given. Directory separators, "..",
            hidden names (leading ".") and extensions other than .xlsx are rejected.

    Returns:
        dict with keys:
            success (bool), file_name (str), absolute_path (str), message (str)
        On failure: success=False and error (str).
    """
    try:
        base = Path(os.environ.get("EXCEL_MCP_STORAGE_DIR") or (Path.cwd() / "excel_files")).resolve()
        base.mkdir(parents=True, exist_ok=True)

        if not isinstance(file_name, str) or not file_name.strip():
            return {"success": False, "error": "file_name must be a non-empty string."}
        name = file_name.strip()
        if "/" in name or "\\" in name or ".." in name or name.startswith("."):
            return {"success": False, "error": "file_name must be a plain file name without directories, '..' or a leading '.'."}
        if not re.fullmatch(r"[\w .()\-]+", name):
            return {"success": False, "error": "file_name contains invalid characters. Use letters, digits, spaces, '_', '-', '.', '(' and ')'."}
        if name.lower().endswith(".xlsx"):
            pass
        elif Path(name).suffix == "":
            name = name + ".xlsx"
        else:
            return {"success": False, "error": "Only the .xlsx extension is supported."}
        if len(name) > 200 or name.lower() == ".xlsx" or len(Path(name).stem.strip()) == 0:
            return {"success": False, "error": "file_name is empty or too long (max 200 characters)."}

        target = (base / name).resolve()
        if target.parent != base:
            return {"success": False, "error": "Access denied: path is outside the allowed storage directory."}
        if target.exists():
            return {"success": False, "error": f"File '{name}' already exists. Refusing to overwrite."}

        wb = openpyxl.Workbook()
        try:
            with open(target, "xb") as fh:  # exclusive creation: never overwrites
                wb.save(fh)
        except FileExistsError:
            return {"success": False, "error": f"File '{name}' already exists. Refusing to overwrite."}
        except Exception:
            if target.exists():
                target.unlink()
            raise
        finally:
            wb.close()

        return {
            "success": True,
            "file_name": target.name,
            "absolute_path": str(target),
            "message": f"Workbook '{target.name}' created successfully.",
        }
    except PermissionError as exc:
        return {"success": False, "error": f"Permission denied: {exc}"}
    except Exception as exc:
        return {"success": False, "error": f"Failed to create workbook: {type(exc).__name__}: {exc}"}


@mcp.tool()
def list_excel_files(directory: str | None = None) -> dict:
    """
    List the .xlsx files available in the allowed storage directory (non-recursive).

    Args:
        directory: Optional sub-directory (relative to the storage directory, or an absolute
            path that lies inside it). If None or empty, the storage root is listed.
            Paths outside the storage directory are rejected.

    Returns:
        dict with keys:
            success (bool), directory (str), total_files (int),
            files (list of {file_name, absolute_path, size_bytes}).
        On failure: success=False and error (str).
    """
    try:
        base = Path(os.environ.get("EXCEL_MCP_STORAGE_DIR") or (Path.cwd() / "excel_files")).resolve()
        base.mkdir(parents=True, exist_ok=True)

        if directory is None or (isinstance(directory, str) and not directory.strip()):
            folder = base
        elif isinstance(directory, str):
            cand = Path(directory.strip())
            folder = (cand if cand.is_absolute() else base / cand).resolve()
        else:
            return {"success": False, "error": "directory must be a string or None."}

        if not folder.is_relative_to(base):
            return {"success": False, "error": "Access denied: directory is outside the allowed storage directory."}
        if not folder.is_dir():
            return {"success": False, "error": "Directory does not exist."}

        files = []
        for entry in sorted(folder.iterdir(), key=lambda p: p.name.lower()):
            if not entry.is_file() or entry.suffix.lower() != ".xlsx":
                continue
            if entry.name.startswith(("~$", ".")):
                continue  # Excel lock files and internal temp files
            real = entry.resolve()
            if not real.is_relative_to(base):
                continue  # symlink pointing outside storage
            files.append({
                "file_name": entry.name,
                "absolute_path": str(real),
                "size_bytes": real.stat().st_size,
            })

        return {
            "success": True,
            "directory": str(folder),
            "total_files": len(files),
            "files": files,
        }
    except PermissionError as exc:
        return {"success": False, "error": f"Permission denied: {exc}"}
    except Exception as exc:
        return {"success": False, "error": f"Failed to list files: {type(exc).__name__}: {exc}"}


@mcp.tool()
def list_sheets(file_path: str) -> dict:
    """
    List all worksheet names in an existing workbook.

    Args:
        file_path: Path to an .xlsx file, relative to the storage directory or an absolute
            path inside it. Paths outside the storage directory are rejected.

    Returns:
        dict with keys:
            success (bool), file_path (str), sheet_names (list[str]), total_sheets (int).
        On failure: success=False and error (str).
    """
    try:
        base = Path(os.environ.get("EXCEL_MCP_STORAGE_DIR") or (Path.cwd() / "excel_files")).resolve()
        base.mkdir(parents=True, exist_ok=True)

        if not isinstance(file_path, str) or not file_path.strip():
            return {"success": False, "error": "file_path must be a non-empty string."}
        candidate = Path(file_path.strip())
        resolved = (candidate if candidate.is_absolute() else base / candidate).resolve()
        if not resolved.is_relative_to(base):
            return {"success": False, "error": "Access denied: path is outside the allowed storage directory."}
        if resolved.suffix.lower() != ".xlsx":
            return {"success": False, "error": "Only .xlsx files are supported."}
        if not resolved.is_file():
            return {"success": False, "error": "File not found."}

        wb = openpyxl.load_workbook(resolved, read_only=True)
        try:
            names = list(wb.sheetnames)
        finally:
            wb.close()

        return {
            "success": True,
            "file_path": str(resolved),
            "sheet_names": names,
            "total_sheets": len(names),
        }
    except PermissionError as exc:
        return {"success": False, "error": f"Permission denied: {exc}"}
    except Exception as exc:
        return {"success": False, "error": f"Failed to list sheets: {type(exc).__name__}: {exc}"}


@mcp.tool()
def create_sheet(file_path: str, sheet_name: str) -> dict:
    """
    Add a new, empty worksheet to an existing workbook and save it.

    Validation: name must be 1-31 characters, must not contain any of [ ] : * ? / \\ ,
    must not start or end with an apostrophe, must not be the reserved name "History",
    and must be unique (case-insensitive) within the workbook. Leading/trailing whitespace
    is stripped. Existing sheets and cell content are preserved (note: openpyxl does not
    retain every advanced Excel feature, such as some charts/images, when re-saving).

    Args:
        file_path: Path to an existing .xlsx file (relative to the storage directory or an
            absolute path inside it).
        sheet_name: Name of the worksheet to create.

    Returns:
        dict with keys:
            success (bool), file_path (str), sheet_name (str),
            sheet_names (list[str]), total_sheets (int), message (str).
        On failure: success=False and error (str).
    """
    try:
        base = Path(os.environ.get("EXCEL_MCP_STORAGE_DIR") or (Path.cwd() / "excel_files")).resolve()
        base.mkdir(parents=True, exist_ok=True)

        if not isinstance(file_path, str) or not file_path.strip():
            return {"success": False, "error": "file_path must be a non-empty string."}
        candidate = Path(file_path.strip())
        resolved = (candidate if candidate.is_absolute() else base / candidate).resolve()
        if not resolved.is_relative_to(base):
            return {"success": False, "error": "Access denied: path is outside the allowed storage directory."}
        if resolved.suffix.lower() != ".xlsx":
            return {"success": False, "error": "Only .xlsx files are supported."}
        if not resolved.is_file():
            return {"success": False, "error": "File not found."}

        if not isinstance(sheet_name, str) or not sheet_name.strip():
            return {"success": False, "error": "sheet_name must be a non-empty string."}
        name = sheet_name.strip()
        if len(name) > 31:
            return {"success": False, "error": "Sheet name must be at most 31 characters."}
        if re.search(r"[\[\]:*?/\\]", name):
            return {"success": False, "error": "Sheet name must not contain any of: [ ] : * ? / \\"}
        if name.startswith("'") or name.endswith("'"):
            return {"success": False, "error": "Sheet name must not start or end with an apostrophe."}
        if name.lower() == "history":
            return {"success": False, "error": "'History' is a reserved sheet name in Excel."}

        wb = openpyxl.load_workbook(resolved)
        try:
            if name.lower() in [s.lower() for s in wb.sheetnames]:
                return {"success": False, "error": f"A sheet named '{name}' already exists (sheet names are case-insensitive).",
                        "sheet_names": list(wb.sheetnames)}
            wb.create_sheet(title=name)

            tmp_path = resolved.with_name(f".tmp_{os.getpid()}_{resolved.name}")
            try:
                wb.save(tmp_path)
                os.replace(tmp_path, resolved)
            finally:
                if tmp_path.exists():
                    tmp_path.unlink()
            names = list(wb.sheetnames)
        finally:
            wb.close()

        return {
            "success": True,
            "file_path": str(resolved),
            "sheet_name": name,
            "sheet_names": names,
            "total_sheets": len(names),
            "message": f"Sheet '{name}' created successfully.",
        }
    except ValueError as exc:
        return {"success": False, "error": str(exc)}
    except PermissionError as exc:
        return {"success": False, "error": f"Permission denied (is the file open in Excel?): {exc}"}
    except Exception as exc:
        return {"success": False, "error": f"Failed to create sheet: {type(exc).__name__}: {exc}"}


@mcp.tool()
def read_sheet(
    file_path: str,
    sheet_name: str,
    start_cell: str = "A1",
    end_cell: str | None = None,
    max_rows: int = 100,
    formulas: bool = False,
) -> dict:
    """
    Read data from a worksheet range. The first row of the range is treated as the header
    (column names); the following rows are data records.

    Args:
        file_path: Path to an existing .xlsx file (relative to the storage directory or an
            absolute path inside it).
        sheet_name: Exact name of the worksheet to read.
        start_cell: Top-left cell of the range (default "A1").
        end_cell: Bottom-right cell of the range. If None, the range extends to the last
            used row/column of the sheet. Ranges are clamped to the used area of the sheet.
        max_rows: Maximum number of DATA rows returned (excluding the header row);
            1 to 10000, default 100.
        formulas: Formula behaviour. False (default) returns the cached/stored VALUES of
            formula cells (cells never calculated by Excel, e.g. files written by openpyxl,
            return null). True returns the formula text (e.g. "=SUM(A1:A3)") instead.

    Returns:
        dict with keys:
            success (bool), sheet_name (str), requested_range (str), effective_range (str),
            columns (list[str]), rows (list[list]), total_records (int: data rows in range),
            returned_records (int), truncated (bool), formulas_returned (bool).
        Dates/times are returned as ISO-8601 strings. On failure: success=False and error (str).
    """
    try:
        base = Path(os.environ.get("EXCEL_MCP_STORAGE_DIR") or (Path.cwd() / "excel_files")).resolve()
        base.mkdir(parents=True, exist_ok=True)

        def _parse(ref, label):
            m = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([0-9]{1,7})", ref.strip()) if isinstance(ref, str) else None
            if not m:
                raise ValueError(f"{label} '{ref}' is not a valid cell reference (e.g. 'A1').")
            col = openpyxl.utils.column_index_from_string(m.group(1).upper())
            row = int(m.group(2))
            if not 1 <= row <= 1048576:
                raise ValueError(f"{label} '{ref}' has a row number outside Excel limits.")
            return row, col

        def _ser(v):
            if v is None:
                return None
            if hasattr(v, "item") and not isinstance(v, (str, bytes)):
                try:
                    v = v.item()
                except Exception:
                    pass
            if isinstance(v, (bool, int, str)):
                return v
            if isinstance(v, float):
                return None if (v != v or v in (float("inf"), float("-inf"))) else v
            if hasattr(v, "isoformat"):
                return v.isoformat()
            return str(v)

        if not isinstance(file_path, str) or not file_path.strip():
            return {"success": False, "error": "file_path must be a non-empty string."}
        candidate = Path(file_path.strip())
        resolved = (candidate if candidate.is_absolute() else base / candidate).resolve()
        if not resolved.is_relative_to(base):
            return {"success": False, "error": "Access denied: path is outside the allowed storage directory."}
        if resolved.suffix.lower() != ".xlsx":
            return {"success": False, "error": "Only .xlsx files are supported."}
        if not resolved.is_file():
            return {"success": False, "error": "File not found."}
        if not isinstance(sheet_name, str) or not sheet_name.strip():
            return {"success": False, "error": "sheet_name must be a non-empty string."}
        if isinstance(max_rows, bool) or not isinstance(max_rows, int) or not 1 <= max_rows <= 10000:
            return {"success": False, "error": "max_rows must be an integer between 1 and 10000."}
        if not isinstance(formulas, bool):
            return {"success": False, "error": "formulas must be a boolean."}

        r1, c1 = _parse(start_cell, "start_cell")
        has_end = isinstance(end_cell, str) and end_cell.strip() != ""
        if end_cell is not None and not isinstance(end_cell, str):
            return {"success": False, "error": "end_cell must be a string or None."}
        if has_end:
            r2, c2 = _parse(end_cell, "end_cell")
            if r2 < r1 or c2 < c1:
                return {"success": False, "error": "end_cell must be at or below and to the right of start_cell."}

        wb = openpyxl.load_workbook(resolved, data_only=not formulas)
        try:
            sheets = [w.title for w in wb.worksheets]
            if sheet_name not in sheets:
                return {"success": False, "error": f"Sheet '{sheet_name}' not found.", "available_sheets": sheets}
            ws = wb[sheet_name]

            requested = f"{start_cell.strip().upper()}:{end_cell.strip().upper()}" if has_end else f"{start_cell.strip().upper()}:<end of data>"
            is_empty = ws.max_row == 1 and ws.max_column == 1 and ws.cell(1, 1).value is None
            used_rows, used_cols = ws.max_row, ws.max_column

            if is_empty or r1 > used_rows or c1 > used_cols:
                return {
                    "success": True, "sheet_name": sheet_name, "requested_range": requested,
                    "effective_range": None, "columns": [], "rows": [], "total_records": 0,
                    "returned_records": 0, "truncated": False, "formulas_returned": formulas,
                    "message": "No data found in the requested range.",
                }

            if has_end:
                r2 = min(r2, used_rows)
                c2 = min(c2, used_cols)
            else:
                r2, c2 = used_rows, used_cols

            last_row = min(r2, r1 + max_rows)
            raw = list(ws.iter_rows(min_row=r1, max_row=last_row, min_col=c1, max_col=c2, values_only=True))

            header = raw[0]
            columns = [str(_ser(v)) if v is not None else f"Column_{i + 1}" for i, v in enumerate(header)]
            rows = [[_ser(v) for v in row] for row in raw[1:]]
            total_records = r2 - r1

            return {
                "success": True,
                "sheet_name": sheet_name,
                "requested_range": requested,
                "effective_range": f"{openpyxl.utils.get_column_letter(c1)}{r1}:{openpyxl.utils.get_column_letter(c2)}{r2}",
                "columns": columns,
                "rows": rows,
                "total_records": total_records,
                "returned_records": len(rows),
                "truncated": total_records > len(rows),
                "formulas_returned": formulas,
            }
        finally:
            wb.close()
    except ValueError as exc:
        return {"success": False, "error": str(exc)}
    except PermissionError as exc:
        return {"success": False, "error": f"Permission denied: {exc}"}
    except Exception as exc:
        return {"success": False, "error": f"Failed to read sheet: {type(exc).__name__}: {exc}"}


@mcp.tool()
def write_data(
    file_path: str,
    sheet_name: str,
    data: list[list],
    start_cell: str = "A1",
    overwrite: bool = False,
) -> dict:
    """
    Write a two-dimensional block of data into an existing worksheet of an existing workbook.

    Supported cell values: str, int, float (finite), bool, and formulas (strings starting
    with "=", stored as Excel formulas). A value of None leaves the target cell unchanged.
    Rows may have different lengths. The workbook is loaded (never replaced with a blank one)
    and saved atomically. The target sheet must already exist (see create_sheet).

    Args:
        file_path: Path to an existing .xlsx file (relative to the storage directory or an
            absolute path inside it).
        sheet_name: Exact name of an existing worksheet.
        data: Non-empty list of rows, each row a list of cell values.
        start_cell: Top-left cell where writing begins (default "A1").
        overwrite: Safety switch. If False (default) and any target cell already contains
            data, NOTHING is written and the conflicting cells are reported. Set True to
            explicitly allow replacing existing cell values.

    Returns:
        dict with keys:
            success (bool), file_path (str), sheet_name (str), written_range (str),
            cells_updated (int), formulas_written (int), cells_overwritten (int), message (str).
        On conflict/failure: success=False, error (str) and, for conflicts,
        conflict_count and conflicting_cells (first 20).
    """
    try:
        base = Path(os.environ.get("EXCEL_MCP_STORAGE_DIR") or (Path.cwd() / "excel_files")).resolve()
        base.mkdir(parents=True, exist_ok=True)

        def _parse(ref, label):
            m = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([0-9]{1,7})", ref.strip()) if isinstance(ref, str) else None
            if not m:
                raise ValueError(f"{label} '{ref}' is not a valid cell reference (e.g. 'A1').")
            col = openpyxl.utils.column_index_from_string(m.group(1).upper())
            row = int(m.group(2))
            if not 1 <= row <= 1048576:
                raise ValueError(f"{label} '{ref}' has a row number outside Excel limits.")
            return row, col

        if not isinstance(file_path, str) or not file_path.strip():
            return {"success": False, "error": "file_path must be a non-empty string."}
        candidate = Path(file_path.strip())
        resolved = (candidate if candidate.is_absolute() else base / candidate).resolve()
        if not resolved.is_relative_to(base):
            return {"success": False, "error": "Access denied: path is outside the allowed storage directory."}
        if resolved.suffix.lower() != ".xlsx":
            return {"success": False, "error": "Only .xlsx files are supported."}
        if not resolved.is_file():
            return {"success": False, "error": "File not found."}
        if not isinstance(sheet_name, str) or not sheet_name.strip():
            return {"success": False, "error": "sheet_name must be a non-empty string."}
        if not isinstance(overwrite, bool):
            return {"success": False, "error": "overwrite must be a boolean."}

        # ---- validate data ----
        if not isinstance(data, list) or len(data) == 0:
            return {"success": False, "error": "data must be a non-empty list of rows (list of lists)."}
        max_cols = 0
        total_cells = 0
        for i, row in enumerate(data):
            if not isinstance(row, (list, tuple)):
                return {"success": False, "error": f"data[{i}] must be a list of cell values."}
            max_cols = max(max_cols, len(row))
            total_cells += len(row)
            for j, v in enumerate(row):
                if v is None or isinstance(v, bool):
                    continue
                if isinstance(v, int):
                    continue
                if isinstance(v, float):
                    if v != v or v in (float("inf"), float("-inf")):
                        return {"success": False, "error": f"data[{i}][{j}] is NaN/Infinity, which Excel cannot store."}
                    continue
                if isinstance(v, str):
                    if len(v) > 32767:
                        return {"success": False, "error": f"data[{i}][{j}] exceeds Excel's 32767 character cell limit."}
                    if v.startswith("=") and len(v.strip()) < 2:
                        return {"success": False, "error": f"data[{i}][{j}] is an empty formula."}
                    continue
                return {"success": False, "error": f"data[{i}][{j}] has unsupported type '{type(v).__name__}'. "
                                                   "Use str, int, float, bool, formula strings or None."}
        if max_cols == 0:
            return {"success": False, "error": "data contains no columns."}
        if total_cells > 1_000_000:
            return {"success": False, "error": "data is too large (max 1,000,000 cells per call)."}

        r1, c1 = _parse(start_cell, "start_cell")
        r2 = r1 + len(data) - 1
        c2 = c1 + max_cols - 1
        if r2 > 1048576 or c2 > 16384:
            return {"success": False, "error": "Data does not fit within Excel's worksheet limits from the given start_cell."}

        wb = openpyxl.load_workbook(resolved)
        try:
            sheets = [w.title for w in wb.worksheets]
            if sheet_name not in sheets:
                return {"success": False, "error": f"Sheet '{sheet_name}' not found.", "available_sheets": sheets}
            ws = wb[sheet_name]

            # ---- pre-check merged cells and conflicts (nothing is written yet) ----
            conflicts = []
            for i, row in enumerate(data):
                for j, v in enumerate(row):
                    if v is None:
                        continue
                    cell = ws.cell(row=r1 + i, column=c1 + j)
                    if isinstance(cell, openpyxl.cell.cell.MergedCell):
                        return {"success": False, "error": f"Cell {cell.coordinate} is part of a merged range and cannot be written."}
                    if cell.value is not None:
                        conflicts.append(cell.coordinate)
            if conflicts and not overwrite:
                return {
                    "success": False,
                    "error": "Target range contains existing data. Nothing was written. Pass overwrite=True to replace it.",
                    "conflict_count": len(conflicts),
                    "conflicting_cells": conflicts[:20],
                }

            # ---- write ----
            updated = 0
            formulas_written = 0
            for i, row in enumerate(data):
                for j, v in enumerate(row):
                    if v is None:
                        continue
                    ws.cell(row=r1 + i, column=c1 + j).value = v
                    updated += 1
                    if isinstance(v, str) and v.startswith("="):
                        formulas_written += 1

            tmp_path = resolved.with_name(f".tmp_{os.getpid()}_{resolved.name}")
            try:
                wb.save(tmp_path)
                os.replace(tmp_path, resolved)
            finally:
                if tmp_path.exists():
                    tmp_path.unlink()
        finally:
            wb.close()

        written_range = f"{openpyxl.utils.get_column_letter(c1)}{r1}:{openpyxl.utils.get_column_letter(c2)}{r2}"
        return {
            "success": True,
            "file_path": str(resolved),
            "sheet_name": sheet_name,
            "written_range": written_range,
            "cells_updated": updated,
            "formulas_written": formulas_written,
            "cells_overwritten": len(conflicts),
            "message": f"Wrote {updated} cell(s) to {sheet_name}!{written_range}.",
        }
    except ValueError as exc:
        return {"success": False, "error": str(exc)}
    except PermissionError as exc:
        return {"success": False, "error": f"Permission denied (is the file open in Excel?): {exc}"}
    except Exception as exc:
        return {"success": False, "error": f"Failed to write data: {type(exc).__name__}: {exc}"}


@mcp.tool()
def create_table(
    file_path: str,
    sheet_name: str,
    table_name: str,
    start_cell: str,
    end_cell: str,
) -> dict:
    """
    Create a structured Excel table (ListObject) over a cell range and save the workbook.

    Validation performed:
      * table_name: starts with a letter or underscore; contains only letters, digits,
        underscores and periods; max 255 characters; not a cell reference (e.g. "A1") or
        "R"/"C"/R1C1 style; unique (case-insensitive) across all tables and defined names
        in the workbook.
      * range: valid cells, end at/after start, at least a header row plus one data row,
        no overlap with existing tables, merged cells or the sheet auto-filter.
      * header row (first row of the range): every header must be a non-empty text value
        and headers must be unique (case-insensitive).
    The table is styled with the professional built-in style "TableStyleMedium9"
    (banded rows, filter buttons).

    Args:
        file_path: Path to an existing .xlsx file (relative to the storage directory or an
            absolute path inside it).
        sheet_name: Exact name of an existing worksheet.
        table_name: Name of the new table.
        start_cell: Top-left cell of the table range (header row), e.g. "A1".
        end_cell: Bottom-right cell of the table range, e.g. "D20".

    Returns:
        dict with keys:
            success (bool), file_path (str), sheet_name (str), table_name (str),
            range (str), columns (list[str]), total_columns (int), data_rows (int),
            style (str), message (str).
        On failure: success=False and error (str).
    """
    try:
        base = Path(os.environ.get("EXCEL_MCP_STORAGE_DIR") or (Path.cwd() / "excel_files")).resolve()
        base.mkdir(parents=True, exist_ok=True)

        def _parse(ref, label):
            m = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([0-9]{1,7})", ref.strip()) if isinstance(ref, str) else None
            if not m:
                raise ValueError(f"{label} '{ref}' is not a valid cell reference (e.g. 'A1').")
            col = openpyxl.utils.column_index_from_string(m.group(1).upper())
            row = int(m.group(2))
            if not 1 <= row <= 1048576:
                raise ValueError(f"{label} '{ref}' has a row number outside Excel limits.")
            return row, col

        if not isinstance(file_path, str) or not file_path.strip():
            return {"success": False, "error": "file_path must be a non-empty string."}
        candidate = Path(file_path.strip())
        resolved = (candidate if candidate.is_absolute() else base / candidate).resolve()
        if not resolved.is_relative_to(base):
            return {"success": False, "error": "Access denied: path is outside the allowed storage directory."}
        if resolved.suffix.lower() != ".xlsx":
            return {"success": False, "error": "Only .xlsx files are supported."}
        if not resolved.is_file():
            return {"success": False, "error": "File not found."}
        if not isinstance(sheet_name, str) or not sheet_name.strip():
            return {"success": False, "error": "sheet_name must be a non-empty string."}

        # ---- table name validation ----
        if not isinstance(table_name, str) or not table_name:
            return {"success": False, "error": "table_name must be a non-empty string."}
        tname = table_name
        if len(tname) > 255:
            return {"success": False, "error": "table_name must be at most 255 characters."}
        if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", tname):
            return {"success": False, "error": "table_name must start with a letter or underscore and contain only "
                                               "letters, digits, underscores and periods (no spaces)."}
        if re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", tname) or re.fullmatch(r"[Rr][0-9]*[Cc][0-9]*", tname):
            return {"success": False, "error": "table_name must not look like a cell reference (e.g. 'A1', 'R1C1')."}

        # ---- range validation ----
        r1, c1 = _parse(start_cell, "start_cell")
        r2, c2 = _parse(end_cell, "end_cell")
        if r2 < r1 or c2 < c1:
            return {"success": False, "error": "end_cell must be at or below and to the right of start_cell."}
        if r2 - r1 < 1:
            return {"success": False, "error": "A table needs a header row plus at least one data row."}
        ref = f"{openpyxl.utils.get_column_letter(c1)}{r1}:{openpyxl.utils.get_column_letter(c2)}{r2}"

        wb = openpyxl.load_workbook(resolved)
        try:
            sheets = [w.title for w in wb.worksheets]
            if sheet_name not in sheets:
                return {"success": False, "error": f"Sheet '{sheet_name}' not found.", "available_sheets": sheets}
            ws = wb[sheet_name]

            # unique table name across workbook
            for other in wb.worksheets:
                for tbl in other.tables.values():
                    if tbl.name.lower() == tname.lower() or (tbl.displayName or "").lower() == tname.lower():
                        return {"success": False, "error": f"A table named '{tbl.name}' already exists in sheet '{other.title}'."}
            try:
                defined = [str(k).lower() for k in wb.defined_names.keys()]
            except Exception:
                defined = []
            if tname.lower() in defined:
                return {"success": False, "error": f"'{tname}' conflicts with an existing defined name in the workbook."}

            # overlap checks
            def _overlaps(a_c1, a_r1, a_c2, a_r2):
                return not (c2 < a_c1 or c1 > a_c2 or r2 < a_r1 or r1 > a_r2)

            for tbl in ws.tables.values():
                tc1, tr1, tc2, tr2 = openpyxl.utils.cell.range_boundaries(tbl.ref)
                if _overlaps(tc1, tr1, tc2, tr2):
                    return {"success": False, "error": f"Range overlaps existing table '{tbl.name}' ({tbl.ref})."}
            for mr in ws.merged_cells.ranges:
                if _overlaps(mr.min_col, mr.min_row, mr.max_col, mr.max_row):
                    return {"success": False, "error": f"Range overlaps merged cells {mr.coord}. Unmerge them first."}
            if ws.auto_filter is not None and ws.auto_filter.ref:
                fc1, fr1, fc2, fr2 = openpyxl.utils.cell.range_boundaries(ws.auto_filter.ref)
                if _overlaps(fc1, fr1, fc2, fr2):
                    return {"success": False, "error": f"Range overlaps the sheet auto-filter ({ws.auto_filter.ref})."}

            # header validation
            headers = []
            for col in range(c1, c2 + 1):
                val = ws.cell(row=r1, column=col).value
                coord = f"{openpyxl.utils.get_column_letter(col)}{r1}"
                if val is None or (isinstance(val, str) and not val.strip()):
                    return {"success": False, "error": f"Header cell {coord} is empty. All table headers must be non-empty."}
                if not isinstance(val, str):
                    return {"success": False, "error": f"Header cell {coord} must contain text, found {type(val).__name__}."}
                if val.startswith("="):
                    return {"success": False, "error": f"Header cell {coord} contains a formula; headers must be plain text."}
                if len(val) > 255:
                    return {"success": False, "error": f"Header cell {coord} exceeds 255 characters."}
                headers.append(val)
            seen = {}
            for idx, h in enumerate(headers):
                key = h.strip().lower()
                if key in seen:
                    return {"success": False, "error": f"Duplicate header '{h}' in columns "
                                                       f"{openpyxl.utils.get_column_letter(c1 + seen[key])} and "
                                                       f"{openpyxl.utils.get_column_letter(c1 + idx)}. Headers must be unique."}
                seen[key] = idx

            style_name = "TableStyleMedium9"
            tbl = openpyxl.worksheet.table.Table(displayName=tname, name=tname, ref=ref)
            tbl.tableStyleInfo = openpyxl.worksheet.table.TableStyleInfo(
                name=style_name,
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False,
            )
            ws.add_table(tbl)

            tmp_path = resolved.with_name(f".tmp_{os.getpid()}_{resolved.name}")
            try:
                wb.save(tmp_path)
                os.replace(tmp_path, resolved)
            finally:
                if tmp_path.exists():
                    tmp_path.unlink()
        finally:
            wb.close()

        return {
            "success": True,
            "file_path": str(resolved),
            "sheet_name": sheet_name,
            "table_name": tname,
            "range": ref,
            "columns": headers,
            "total_columns": len(headers),
            "data_rows": r2 - r1,
            "style": style_name,
            "message": f"Table '{tname}' created on {sheet_name}!{ref}.",
        }
    except ValueError as exc:
        return {"success": False, "error": str(exc)}
    except PermissionError as exc:
        return {"success": False, "error": f"Permission denied (is the file open in Excel?): {exc}"}
    except Exception as exc:
        return {"success": False, "error": f"Failed to create table: {type(exc).__name__}: {exc}"}


@mcp.tool()
def summarize_sheet(file_path: str, sheet_name: str) -> dict:
    """
    Analyze a worksheet with pandas and return a statistical summary. The workbook is only
    read and is never modified. The first row of the sheet is used as the header row.

    Notes: formula cells without cached values (files never opened/calculated in Excel) are
    counted as missing. Standard deviation is the sample standard deviation (ddof=1).
    Columns containing mixed Python types are flagged under categorical_summary.mixed_types.

    Args:
        file_path: Path to an existing .xlsx file (relative to the storage directory or an
            absolute path inside it).
        sheet_name: Exact name of the worksheet to analyze.

    Returns:
        dict with keys:
            success (bool), file_path (str), sheet_name (str), empty (bool),
            total_rows (int), total_columns (int), column_names (list[str]),
            data_types (dict col -> dtype), missing_values (dict col -> {count, percent}),
            total_missing_values (int), duplicate_rows (int),
            numeric_summary (dict col -> {count, mean, median, min, max, std}),
            categorical_summary (dict col -> {unique_count, mixed_types, value_counts:
                top 10 [{value, count}]}),
            datetime_summary (dict col -> {count, min, max}), notes (list[str]).
        On failure: success=False and error (str).
    """
    try:
        base = Path(os.environ.get("EXCEL_MCP_STORAGE_DIR") or (Path.cwd() / "excel_files")).resolve()
        base.mkdir(parents=True, exist_ok=True)

        def _ser(v):
            if v is None:
                return None
            if hasattr(v, "item") and not isinstance(v, (str, bytes)):
                try:
                    v = v.item()
                except Exception:
                    pass
            if isinstance(v, (bool, int, str)):
                return v
            if isinstance(v, float):
                return None if (v != v or v in (float("inf"), float("-inf"))) else v
            if hasattr(v, "isoformat"):
                return v.isoformat()
            return str(v)

        def _num(x):
            if x is None or pd.isna(x):
                return None
            return _ser(x)

        if not isinstance(file_path, str) or not file_path.strip():
            return {"success": False, "error": "file_path must be a non-empty string."}
        candidate = Path(file_path.strip())
        resolved = (candidate if candidate.is_absolute() else base / candidate).resolve()
        if not resolved.is_relative_to(base):
            return {"success": False, "error": "Access denied: path is outside the allowed storage directory."}
        if resolved.suffix.lower() != ".xlsx":
            return {"success": False, "error": "Only .xlsx files are supported."}
        if not resolved.is_file():
            return {"success": False, "error": "File not found."}
        if not isinstance(sheet_name, str) or not sheet_name.strip():
            return {"success": False, "error": "sheet_name must be a non-empty string."}

        wb = openpyxl.load_workbook(resolved, read_only=True)
        try:
            sheets = [w.title for w in wb.worksheets]
        finally:
            wb.close()
        if sheet_name not in sheets:
            return {"success": False, "error": f"Sheet '{sheet_name}' not found.", "available_sheets": sheets}

        df = pd.read_excel(resolved, sheet_name=sheet_name, engine="openpyxl")

        if df.shape[1] == 0:
            return {
                "success": True, "file_path": str(resolved), "sheet_name": sheet_name, "empty": True,
                "total_rows": 0, "total_columns": 0, "column_names": [], "data_types": {},
                "missing_values": {}, "total_missing_values": 0, "duplicate_rows": 0,
                "numeric_summary": {}, "categorical_summary": {}, "datetime_summary": {},
                "notes": ["The worksheet is empty."],
            }

        # unique string labels for columns
        labels = []
        for idx, col in enumerate(df.columns):
            key = str(col)
            if key in labels:
                key = f"{key}_{idx}"
            labels.append(key)

        total_rows = int(len(df))
        notes = []
        if total_rows == 0:
            notes.append("The worksheet has a header row but no data rows.")

        data_types, missing, numeric_summary, categorical_summary, datetime_summary = {}, {}, {}, {}, {}
        for idx, label in enumerate(labels):
            s = df.iloc[:, idx]
            data_types[label] = str(s.dtype)
            miss = int(s.isna().sum())
            missing[label] = {
                "count": miss,
                "percent": round(miss / total_rows * 100, 2) if total_rows else 0.0,
            }

            if pd.api.types.is_bool_dtype(s):
                kind = "categorical"
            elif pd.api.types.is_numeric_dtype(s):
                kind = "numeric"
            elif pd.api.types.is_datetime64_any_dtype(s):
                kind = "datetime"
            else:
                kind = "categorical"

            if kind == "numeric":
                numeric_summary[label] = {
                    "count": int(s.count()),
                    "mean": _num(s.mean()),
                    "median": _num(s.median()),
                    "min": _num(s.min()),
                    "max": _num(s.max()),
                    "std": _num(s.std()),
                }
            elif kind == "datetime":
                datetime_summary[label] = {
                    "count": int(s.count()),
                    "min": _ser(s.min()) if s.count() else None,
                    "max": _ser(s.max()) if s.count() else None,
                }
            else:
                non_null = s.dropna()
                type_names = sorted({type(v).__name__ for v in non_null.tolist()})
                vc = non_null.value_counts().head(10)
                categorical_summary[label] = {
                    "unique_count": int(non_null.nunique()),
                    "mixed_types": type_names if len(type_names) > 1 else None,
                    "value_counts": [{"value": _ser(v), "count": int(c)} for v, c in vc.items()],
                }

        try:
            duplicate_rows = int(df.duplicated().sum())
        except Exception:
            duplicate_rows = 0
            notes.append("Duplicate rows could not be computed for this data.")

        mixed = [k for k, v in categorical_summary.items() if v["mixed_types"]]
        if mixed:
            notes.append(f"Columns with mixed data types: {', '.join(mixed)}.")

        return {
            "success": True,
            "file_path": str(resolved),
            "sheet_name": sheet_name,
            "empty": False,
            "total_rows": total_rows,
            "total_columns": int(df.shape[1]),
            "column_names": labels,
            "data_types": data_types,
            "missing_values": missing,
            "total_missing_values": int(sum(v["count"] for v in missing.values())),
            "duplicate_rows": duplicate_rows,
            "numeric_summary": numeric_summary,
            "categorical_summary": categorical_summary,
            "datetime_summary": datetime_summary,
            "notes": notes,
        }
    except ValueError as exc:
        return {"success": False, "error": str(exc)}
    except PermissionError as exc:
        return {"success": False, "error": f"Permission denied: {exc}"}
    except Exception as exc:
        return {"success": False, "error": f"Failed to summarize sheet: {type(exc).__name__}: {exc}"}