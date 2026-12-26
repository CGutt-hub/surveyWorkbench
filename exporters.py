"""Masterfile exporters: Excel (.xlsx via openpyxl), Parquet, CSV/TSV, JSON.

Design rules (audit fixes, v2.1.0):
- A corrupt/unreadable existing masterfile aborts the export with a clear
  MasterfileReadError. Existing data is never silently treated as empty and
  never overwritten on a read failure.
- Excel export works without an installed Excel via openpyxl. xlwings is an
  optional extra, only used for legacy .xls files (which openpyxl cannot
  write) when it is installed and Excel is available.
- Free text written to CSV/TSV/Excel is sanitized against spreadsheet
  formula injection; numeric values are left untouched.
- Every successful export appends a provenance line (timestamp, tool
  version, participants, sheets, files) to ``<masterfile>_export.log``.
"""

import os
import re
import csv
import json
import importlib
import logging
import tempfile
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Set, Tuple

from config_utils import VERSION, natural_sort_key
from data_extraction import build_export_row

logger = logging.getLogger(__name__)

# --- Optional dependencies (never hard imports) -----------------------------
xlw: Any = None
HAS_XLWINGS: bool = False
try:
    xlw = importlib.import_module("xlwings")
    HAS_XLWINGS = True
except Exception:
    logger.warning("Optional xlwings unavailable; .xlsx export uses openpyxl.", exc_info=True)

openpyxl: Any = None
HAS_OPENPYXL: bool = False
try:
    openpyxl = importlib.import_module("openpyxl")
    HAS_OPENPYXL = True
except Exception:
    logger.warning("openpyxl unavailable; Excel export needs it (or xlwings).", exc_info=True)

pa: Any = None
pq: Any = None
HAS_PYARROW: bool = False
try:
    import pyarrow as _pa
    import pyarrow.parquet as _pq
    pa = _pa
    pq = _pq
    HAS_PYARROW = True
except Exception:
    logger.warning("pyarrow unavailable; Parquet export disabled.", exc_info=True)

pd: Any = None
HAS_PANDAS: bool = False
try:
    pd = importlib.import_module("pandas")
    HAS_PANDAS = True
except Exception:
    logger.warning("Optional pandas unavailable.", exc_info=True)


class MasterfileReadError(RuntimeError):
    """Existing masterfile could not be read; export must abort, not overwrite."""


_NUMERIC_RE = re.compile(r'^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$')
_CHECK_COL_RE = re.compile(r'(?:^|_)Check\d+$', re.IGNORECASE)


def sanitize_formula_value(value: Any) -> Any:
    """Neutralize spreadsheet formula injection in free-text cells.

    Strings whose first meaningful character is one of ``= + - @`` (or that
    start with tab/CR, which some spreadsheet apps strip before evaluating)
    are prefixed with a single quote so they are stored as text. Genuinely
    numeric strings (``-3``, ``+2.5``) and non-string values pass through
    unchanged.
    """
    if not isinstance(value, str) or value == '':
        return value
    if value[0] in ('\t', '\r'):
        return "'" + value
    stripped = value.lstrip(' \t\r')
    if stripped and stripped[0] in ('=', '+', '-', '@'):
        if _NUMERIC_RE.match(stripped):
            return value
        return "'" + value
    return value


def _unsanitize_formula_value(value: str) -> str:
    """Inverse of sanitize_formula_value for reading participant IDs back."""
    if len(value) >= 2 and value[0] == "'" and (
        value[1] in ('=', '+', '-', '@', '\t', '\r')
        or value[1:].lstrip(' \t\r')[:1] in ('=', '+', '-', '@')
    ):
        return value[1:]
    return value


def _sanitize_row(row: Dict[str, Any]) -> Dict[str, Any]:
    return {str(sanitize_formula_value(k)): sanitize_formula_value(v) for k, v in row.items()}


def normalize_excel_pid(cell_val: Any) -> str:
    if cell_val is None:
        return ''
    if isinstance(cell_val, float) and cell_val.is_integer():
        return str(int(cell_val))
    return _unsanitize_formula_value(str(cell_val).strip())


def sanitize_excel_sheet_name(name: str) -> str:
    cleaned = re.sub(r'[\\/?*\[\]:]', '_', name).strip()
    return (cleaned or "Sheet")[:31]


def unique_excel_sheet_name(name: str, existing_names: Any) -> str:
    """Deterministic sheet name: sanitize/truncate, suffix ``_2``, ``_3``...
    on (case-insensitive) collision, keeping the 31-character limit."""
    taken = {str(n).strip().lower() for n in existing_names}
    base = sanitize_excel_sheet_name(name)
    if base.lower() not in taken:
        return base
    counter = 2
    while True:
        suffix = f"_{counter}"
        candidate = base[:31 - len(suffix)] + suffix
        if candidate.lower() not in taken:
            return candidate
        counter += 1


def get_masterfile_siblings(base_dir: str, base_name: str, valid_exts: Tuple[str, ...]) -> List[str]:
    if not os.path.isdir(base_dir):
        return []
    return sorted(
        os.path.join(base_dir, f)
        for f in os.listdir(base_dir)
        for stem, ext in [os.path.splitext(f)]
        if ext.lower() in valid_exts and (stem == base_name or stem.startswith(f"{base_name}_"))
    )


def get_preassigned_excel_row(pid: str) -> Optional[int]:
    """Return preassigned Excel row (x + 1) using trailing/single participant index x, or None."""
    s = str(pid).strip()
    if not s:
        return None
    m_trailing = re.search(r'(\d+)$', s)
    if m_trailing:
        x = int(m_trailing.group(1))
        return x + 1 if 1 <= x <= 100000 else None
    nums = re.findall(r'\d+', s)
    if len(nums) == 1:
        x = int(nums[0])
        return x + 1 if 1 <= x <= 100000 else None
    return None


def _upsert_row(existing_rows: List[Dict[str, Any]], pid: str, export_data: Dict[str, Any]) -> None:
    for row in existing_rows:
        if _unsanitize_formula_value(str(row.get('participant_id', '')).strip()) == str(pid):
            row.update(export_data)
            return
    existing_rows.append(export_data)


def _read_error(path: str, exc: BaseException) -> MasterfileReadError:
    return MasterfileReadError(
        f"Existing masterfile could not be read and will NOT be overwritten:\n"
        f"{path}\nReason: {type(exc).__name__}: {exc}\n"
        f"Fix or move the file, then export again."
    )


def _load_json_rows(path: str) -> List[Dict[str, Any]]:
    try:
        with open(path, 'r', encoding='utf-8') as f:
            loaded = json.load(f)
    except Exception as exc:
        raise _read_error(path, exc) from exc
    if not isinstance(loaded, list) or not all(isinstance(r, dict) for r in loaded):
        raise MasterfileReadError(
            f"Existing masterfile is not a JSON array of objects and will NOT be overwritten:\n{path}"
        )
    return loaded


def _load_delimited_rows(path: str, delim: str) -> Tuple[List[str], List[Dict[str, Any]]]:
    try:
        with open(path, 'r', newline='', encoding='utf-8') as f:
            reader = csv.DictReader(f, delimiter=delim)
            headers = list(reader.fieldnames) if reader.fieldnames else []
            rows = list(reader)
    except Exception as exc:
        raise _read_error(path, exc) from exc
    if not headers:
        raise MasterfileReadError(
            f"Existing masterfile has no header row and will NOT be overwritten:\n{path}"
        )
    for i, row in enumerate(rows, start=2):
        if None in row or any(v is None for v in row.values()):
            raise MasterfileReadError(
                f"Existing masterfile row {i} does not match its header "
                f"(corrupt CSV/TSV) and will NOT be overwritten:\n{path}"
            )
    return headers, rows


def _load_parquet_rows(path: str) -> List[Dict[str, Any]]:
    try:
        if HAS_PYARROW and pq is not None:
            return pq.read_table(path).to_pylist()
        if HAS_PANDAS and pd is not None:
            return pd.read_parquet(path).to_dict(orient='records')
    except Exception as exc:
        raise _read_error(path, exc) from exc
    raise MasterfileReadError(
        "Reading the existing Parquet masterfile requires 'pyarrow' (or 'pandas'); "
        f"refusing to overwrite it unread:\n{path}"
    )


def _excel_pids_openpyxl(path: str) -> Set[str]:
    pids: Set[str] = set()
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            for sheet in wb.worksheets:
                for (cell_val,) in sheet.iter_rows(min_row=2, max_col=1, values_only=True):
                    cell_str = normalize_excel_pid(cell_val)
                    if cell_str:
                        pids.add(cell_str)
        finally:
            wb.close()
    except Exception as exc:
        raise _read_error(path, exc) from exc
    return pids


def _excel_pids_xlwings(path: str) -> Set[str]:
    pids: Set[str] = set()
    wb: Any = None
    try:
        wb = xlw.Book(path)
        for sheet in wb.sheets:
            last_used_row = sheet.used_range.last_cell.row
            if last_used_row >= 2:
                col_a_vals = sheet.range((2, 1), (last_used_row, 1)).value
                if not isinstance(col_a_vals, list):
                    col_a_vals = [col_a_vals]
                for cell_val in col_a_vals:
                    cell_str = normalize_excel_pid(cell_val)
                    if cell_str:
                        pids.add(cell_str)
    except Exception as exc:
        raise _read_error(path, exc) from exc
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                logger.warning("Could not close xlwings workbook for %s", path)
    return pids


def get_existing_masterfile_pids(excel_path: str) -> Set[str]:
    """Detect existing participant IDs across all supported masterfile formats.

    Raises MasterfileReadError if an existing masterfile cannot be read, so
    the UI reports the problem instead of labelling everyone 'New' and
    overwriting data. A genuinely absent masterfile returns an empty set;
    partitioned siblings (``<base>_<survey>.<ext>``) are checked even when
    the base file itself does not exist.
    """
    if not excel_path:
        return set()

    file_ext = excel_path.lower().rsplit('.', 1)[-1] if '.' in os.path.basename(excel_path) else ''
    existing_pids: Set[str] = set()
    base_dir = os.path.dirname(os.path.abspath(excel_path))
    base_name = os.path.splitext(os.path.basename(excel_path))[0]

    if file_ext in ('xls', 'xlsx'):
        if not os.path.exists(excel_path):
            return set()
        if file_ext == 'xlsx' and HAS_OPENPYXL:
            return _excel_pids_openpyxl(excel_path)
        if HAS_XLWINGS:
            return _excel_pids_xlwings(excel_path)
        raise MasterfileReadError(
            f"Reading the existing Excel masterfile requires 'openpyxl' "
            f"(for .xlsx) or xlwings + installed Excel (for .xls); "
            f"refusing to treat it as empty:\n{excel_path}"
        )

    if file_ext == 'parquet':
        for c_path in get_masterfile_siblings(base_dir, base_name, ('.parquet',)):
            for row in _load_parquet_rows(c_path):
                val = row.get('participant_id')
                if val is not None and str(val).strip():
                    existing_pids.add(str(val).strip())
    elif file_ext in ('csv', 'tsv', 'tab'):
        delim = '\t' if file_ext in ('tsv', 'tab') else ','
        for c_path in get_masterfile_siblings(base_dir, base_name, (f'.{file_ext}',)):
            if os.path.getsize(c_path) == 0:
                continue
            headers, rows = _load_delimited_rows(c_path, delim)
            if 'participant_id' not in headers:
                raise MasterfileReadError(
                    f"Existing masterfile has no 'participant_id' column and "
                    f"will NOT be overwritten:\n{c_path}"
                )
            for row in rows:
                pid = _unsanitize_formula_value(str(row.get('participant_id', '')).strip())
                if pid:
                    existing_pids.add(pid)
    elif file_ext == 'json':
        for c_path in get_masterfile_siblings(base_dir, base_name, ('.json',)):
            for item in _load_json_rows(c_path):
                if 'participant_id' in item and str(item['participant_id']).strip():
                    existing_pids.add(str(item['participant_id']).strip())
    return existing_pids


def _write_export_log(masterfile_path: str, file_ext: str,
                      participant_ids: List[str], sheet_names: List[str]) -> Optional[str]:
    """Append one provenance JSON line next to the masterfile. Best-effort:
    the export itself already succeeded, so a log failure is logged, not fatal."""
    base_dir = os.path.dirname(os.path.abspath(masterfile_path)) or "."
    base_name = os.path.splitext(os.path.basename(masterfile_path))[0]
    log_path = os.path.join(base_dir, f"{base_name}_export.log")
    entry = {
        "timestamp_utc": datetime.now(timezone.utc).isoformat(timespec='seconds'),
        "tool": "Survey Workbench",
        "tool_version": VERSION,
        "masterfile": os.path.basename(masterfile_path),
        "format": file_ext,
        "participant_ids": list(participant_ids),
        "sheets": list(sheet_names),
    }
    try:
        with open(log_path, 'a', encoding='utf-8') as f:
            f.write(json.dumps(entry, ensure_ascii=False) + "\n")
        return log_path
    except Exception:
        logger.exception("Export succeeded but provenance log could not be written: %s", log_path)
        return None


# --- Excel -------------------------------------------------------------------

def _export_excel_openpyxl(
    excel_path: str,
    participant_ids: List[str],
    all_participants_sheet_data: Dict[str, Dict[str, Dict[str, Any]]],
    root_order: List[str],
    field_mapping: Dict[str, str]
) -> None:
    if os.path.exists(excel_path):
        try:
            wb = openpyxl.load_workbook(excel_path)
        except Exception as exc:
            raise _read_error(excel_path, exc) from exc
    else:
        wb = openpyxl.Workbook()
        if wb.active is not None:
            wb.remove(wb.active)

    # Resolve every questionnaire to a worksheet first. Two different survey
    # names that truncate/sanitize to the same 31-char sheet name get a
    # deterministic suffix instead of silently merging into one sheet.
    sheet_for_survey: Dict[str, Any] = {}
    claimed: Dict[str, str] = {}  # lower sheet name -> survey name
    for ws in wb.worksheets:
        claimed.setdefault(str(ws.title).strip().lower(), "")
    all_surveys = sorted(
        {s for pid in participant_ids for s in all_participants_sheet_data.get(pid, {})},
        key=lambda s: (root_order.index(s) if s in root_order else 9999, natural_sort_key(s)),
    )
    for survey in all_surveys:
        wanted = sanitize_excel_sheet_name(survey)
        owner = claimed.get(wanted.lower())
        if owner is None or owner in ("", survey):
            title = wanted
        else:
            title = unique_excel_sheet_name(survey, claimed.keys())
        existing = next((ws for ws in wb.worksheets if str(ws.title).strip().lower() == title.lower()), None)
        sheet_for_survey[survey] = existing if existing is not None else wb.create_sheet(title=title)
        claimed[title.lower()] = survey

    for pid in participant_ids:
        sheet_data = all_participants_sheet_data.get(pid, {})
        pid_sheet_names = sorted(
            sheet_data.keys(),
            key=lambda s: (root_order.index(s) if s in root_order else 9999, natural_sort_key(s))
        )
        for sheet_name in pid_sheet_names:
            raw_data = sheet_data[sheet_name]
            export_data, system_to_target_header = build_export_row(pid, sheet_name, raw_data, field_mapping)
            export_data = _sanitize_row(export_data)
            system_to_target_header = {
                k: str(sanitize_formula_value(v)) for k, v in system_to_target_header.items()
            }
            sheet = sheet_for_survey[sheet_name]

            header_to_col: Dict[str, int] = {}
            for idx, cell in enumerate(sheet[1], start=1):
                if cell.value is not None and str(cell.value).strip():
                    header_to_col[str(cell.value).strip()] = idx
            if 'participant_id' not in header_to_col:
                col1_hdr = next((h for h, c in header_to_col.items() if c == 1), None)
                if col1_hdr and col1_hdr.lower().replace(' ', '').replace('_', '').replace('-', '') == 'participantid':
                    header_to_col['participant_id'] = 1
            for sys_k, target_h in system_to_target_header.items():
                if target_h not in header_to_col:
                    if sys_k in header_to_col:
                        col_idx = header_to_col.pop(sys_k)
                        sheet.cell(row=1, column=col_idx).value = target_h
                        header_to_col[target_h] = col_idx
                    else:
                        next_col = max(header_to_col.values(), default=0) + 1
                        sheet.cell(row=1, column=next_col).value = target_h
                        header_to_col[target_h] = next_col

            row_pid_map: Dict[int, str] = {}
            pid_to_row: Dict[str, int] = {}
            last_non_empty_row = 1
            for r_idx in range(2, sheet.max_row + 1):
                norm_val = normalize_excel_pid(sheet.cell(row=r_idx, column=1).value)
                if norm_val:
                    row_pid_map[r_idx] = norm_val
                    pid_to_row.setdefault(norm_val, r_idx)
                    last_non_empty_row = r_idx

            norm_pid = normalize_excel_pid(pid)
            target_row = pid_to_row.get(norm_pid)
            if target_row is None and norm_pid.isdigit():
                target_row = pid_to_row.get(str(int(norm_pid)))
            if target_row is not None:
                write_row = target_row
            else:
                preassigned = get_preassigned_excel_row(norm_pid)
                write_row = preassigned if (preassigned is not None and preassigned not in row_pid_map) else (last_non_empty_row + 1)

            for col_header, val in export_data.items():
                c_idx = header_to_col.get(col_header)
                if c_idx is not None:
                    sheet.cell(row=write_row, column=c_idx).value = val

    if not wb.worksheets:
        wb.create_sheet(title="Sheet")
    base_dir = os.path.dirname(os.path.abspath(excel_path)) or "."
    fd, tmp_path = tempfile.mkstemp(prefix=".xlsx_", suffix=".tmp", dir=base_dir)
    os.close(fd)
    try:
        wb.save(tmp_path)
        os.replace(tmp_path, excel_path)
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                logger.warning("Could not remove temp file %s", tmp_path)
        raise
    finally:
        wb.close()


def _export_excel_xlwings(
    excel_path: str,
    participant_ids: List[str],
    all_participants_sheet_data: Dict[str, Dict[str, Dict[str, Any]]],
    root_order: List[str],
    field_mapping: Dict[str, str]
) -> None:
    """Legacy path for .xls (openpyxl cannot write it). Requires xlwings and
    an installed Excel; only reached when both are the user's reality."""
    wb: Any = None
    try:
        wb = xlw.Book(excel_path) if os.path.exists(excel_path) else xlw.Book()
        if not os.path.exists(excel_path):
            wb.save(excel_path)

        claimed: Dict[str, str] = {str(s.name).strip().lower(): "" for s in wb.sheets}
        for pid in participant_ids:
            sheet_data = all_participants_sheet_data.get(pid, {})
            pid_sheet_names = sorted(
                sheet_data.keys(),
                key=lambda s: (root_order.index(s) if s in root_order else 9999, natural_sort_key(s))
            )
            for sheet_name in pid_sheet_names:
                raw_data = sheet_data[sheet_name]
                export_data, system_to_target_header = build_export_row(pid, sheet_name, raw_data, field_mapping)
                export_data = _sanitize_row(export_data)
                system_to_target_header = {
                    k: str(sanitize_formula_value(v)) for k, v in system_to_target_header.items()
                }

                wanted = sanitize_excel_sheet_name(sheet_name)
                owner = claimed.get(wanted.lower())
                if owner is None or owner in ("", sheet_name):
                    excel_sheet_name = wanted
                else:
                    excel_sheet_name = unique_excel_sheet_name(sheet_name, claimed.keys())
                claimed[excel_sheet_name.lower()] = sheet_name

                existing_sheet_map = {str(s.name).strip().lower(): s for s in wb.sheets}
                matched_sheet = existing_sheet_map.get(excel_sheet_name.lower())
                header_to_col: Dict[str, int] = {}
                sheet: Any

                if matched_sheet is not None:
                    sheet = matched_sheet
                    first_row = sheet.range('1:1').value
                    if first_row:
                        row_vals = first_row if isinstance(first_row, list) else [first_row]
                        last_non_empty = max(
                            (idx for idx, v in enumerate(row_vals) if v is not None and str(v).strip()),
                            default=-1
                        )
                        for idx in range(last_non_empty + 1):
                            v = row_vals[idx]
                            if v is not None and str(v).strip():
                                header_to_col[str(v).strip()] = idx + 1
                    if 'participant_id' not in header_to_col:
                        col1_hdr = next((h for h, c in header_to_col.items() if c == 1), None)
                        if col1_hdr and col1_hdr.lower().replace(' ', '').replace('_', '').replace('-', '') == 'participantid':
                            header_to_col['participant_id'] = 1
                    for sys_k, target_h in system_to_target_header.items():
                        if target_h not in header_to_col:
                            if sys_k in header_to_col:
                                col_idx = header_to_col.pop(sys_k)
                                sheet.range((1, col_idx)).value = target_h
                                header_to_col[target_h] = col_idx
                            else:
                                next_col = max(header_to_col.values(), default=0) + 1
                                sheet.range((1, next_col)).value = target_h
                                header_to_col[target_h] = next_col

                    row_pid_map: Dict[int, str] = {}
                    pid_to_row: Dict[str, int] = {}
                    last_non_empty_row = 1
                    last_used_row = sheet.used_range.last_cell.row
                    if last_used_row >= 2:
                        col_a_vals = sheet.range((2, 1), (last_used_row, 1)).value
                        if not isinstance(col_a_vals, list):
                            col_a_vals = [col_a_vals]
                        for offset, cell_val in enumerate(col_a_vals):
                            r_idx = 2 + offset
                            norm_val = normalize_excel_pid(cell_val)
                            if norm_val:
                                row_pid_map[r_idx] = norm_val
                                pid_to_row.setdefault(norm_val, r_idx)
                                last_non_empty_row = r_idx

                    norm_pid = normalize_excel_pid(pid)
                    target_row = pid_to_row.get(norm_pid)
                    if target_row is None and norm_pid.isdigit():
                        target_row = pid_to_row.get(str(int(norm_pid)))
                    if target_row is not None:
                        write_row = target_row
                    else:
                        preassigned = get_preassigned_excel_row(norm_pid)
                        write_row = preassigned if (preassigned is not None and preassigned not in row_pid_map) else (last_non_empty_row + 1)
                else:
                    if len(wb.sheets) == 1 and wb.sheets[0].range('A1').value is None and wb.sheets[0].used_range.value is None:
                        sheet = wb.sheets[0]
                        sheet.name = excel_sheet_name
                    else:
                        sheet = wb.sheets.add(name=excel_sheet_name, after=wb.sheets[-1])
                    for idx, header_name in enumerate(export_data.keys(), start=1):
                        sheet.range((1, idx)).value = header_name
                        header_to_col[header_name] = idx
                    preassigned = get_preassigned_excel_row(normalize_excel_pid(pid))
                    write_row = preassigned if preassigned is not None else 2

                for col_header, val in export_data.items():
                    c_idx = header_to_col.get(col_header)
                    if c_idx is not None:
                        sheet.range((write_row, c_idx)).value = val
        wb.save()
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                logger.warning("Could not close xlwings workbook for %s", excel_path)


def export_excel_batch(
    excel_path: str,
    participant_ids: List[str],
    all_participants_sheet_data: Dict[str, Dict[str, Dict[str, Any]]],
    root_order: List[str],
    field_mapping: Dict[str, str]
) -> None:
    """Excel export: openpyxl first (no installed Excel needed) for .xlsx;
    xlwings only as the optional legacy path for .xls."""
    file_ext = excel_path.lower().rsplit('.', 1)[-1]
    if file_ext == 'xls':
        if HAS_XLWINGS:
            _export_excel_xlwings(excel_path, participant_ids, all_participants_sheet_data, root_order, field_mapping)
            return
        raise ValueError(
            "Legacy .xls masterfiles can only be written via xlwings with an "
            "installed Excel. Install xlwings (optional extra) or save the "
            "masterfile as .xlsx, which works without installed Excel via openpyxl."
        )
    if HAS_OPENPYXL:
        _export_excel_openpyxl(excel_path, participant_ids, all_participants_sheet_data, root_order, field_mapping)
    elif HAS_XLWINGS:
        _export_excel_xlwings(excel_path, participant_ids, all_participants_sheet_data, root_order, field_mapping)
    else:
        raise ValueError("Exporting to Excel (.xlsx) requires 'openpyxl'.")


# --- Parquet / delimited / JSON ----------------------------------------------

def _parquet_typed_rows(rows: List[Dict[str, Any]], all_cols: List[str]) -> List[Dict[str, Any]]:
    """Numeric Check columns become int64 with null for missing; other empty
    cells become null instead of ''. Mixed/non-numeric Check columns (e.g.
    multi-select '1, 3') stay strings so no value is destroyed."""
    int_cols: Set[str] = set()
    for col in all_cols:
        if not _CHECK_COL_RE.search(col):
            continue
        values = [r.get(col) for r in rows if r.get(col) not in (None, '')]
        if values and all(
            isinstance(v, int) and not isinstance(v, bool)
            or (isinstance(v, str) and re.fullmatch(r'-?\d+', v.strip()))
            for v in values
        ):
            int_cols.add(col)
    normalized: List[Dict[str, Any]] = []
    for r in rows:
        out: Dict[str, Any] = {}
        for c in all_cols:
            v = r.get(c)
            if v is None or v == '':
                out[c] = None
            elif c in int_cols:
                out[c] = int(v)
            else:
                out[c] = str(v)
        normalized.append(out)
    return normalized


def export_parquet_batch(
    excel_path: str,
    participant_ids: List[str],
    all_participants_sheet_data: Dict[str, Dict[str, Dict[str, Any]]],
    ordered_sheet_names: List[str],
    field_mapping: Dict[str, str]
) -> None:
    if not HAS_PYARROW and not HAS_PANDAS:
        raise ValueError("Exporting to Parquet format requires 'pyarrow' (or 'pandas').")

    base_dir = os.path.dirname(os.path.abspath(excel_path)) or "."
    base_name = os.path.splitext(os.path.basename(excel_path))[0]

    # Pre-load every existing target first: a corrupt file aborts the whole
    # batch before anything is written.
    targets: Dict[str, Tuple[str, List[Dict[str, Any]]]] = {}
    for sheet_name in ordered_sheet_names:
        target_parquet = os.path.join(base_dir, f"{base_name}_{sheet_name}.parquet")
        existing_rows = _load_parquet_rows(target_parquet) if os.path.exists(target_parquet) else []
        targets[sheet_name] = (target_parquet, existing_rows)

    for sheet_name in ordered_sheet_names:
        target_parquet, existing_rows = targets[sheet_name]
        for pid in participant_ids:
            raw_data = all_participants_sheet_data.get(pid, {}).get(sheet_name)
            if raw_data:
                export_data, _ = build_export_row(pid, sheet_name, raw_data, field_mapping)
                _upsert_row(existing_rows, pid, export_data)

        if existing_rows:
            all_cols = ['participant_id']
            for r in existing_rows:
                for c in r.keys():
                    if c not in all_cols:
                        all_cols.append(c)
            normalized_rows = _parquet_typed_rows(existing_rows, all_cols)

            fd, tmp_path = tempfile.mkstemp(prefix=".pq_", suffix=".tmp", dir=base_dir)
            os.close(fd)
            try:
                if HAS_PYARROW and pa is not None and pq is not None:
                    table = pa.Table.from_pylist(normalized_rows)
                    metadata = {
                        b"survey_workbench_version": VERSION.encode(),
                        b"exported_at_utc": datetime.now(timezone.utc).isoformat(timespec='seconds').encode(),
                    }
                    table = table.replace_schema_metadata(metadata)
                    pq.write_table(table, tmp_path)
                elif HAS_PANDAS and pd is not None:
                    pd.DataFrame(normalized_rows).to_parquet(tmp_path, index=False)
                os.replace(tmp_path, target_parquet)
            except Exception:
                if os.path.exists(tmp_path):
                    try:
                        os.remove(tmp_path)
                    except Exception:
                        logger.warning("Could not remove temp file %s", tmp_path)
                raise


def export_delimited_batch(
    excel_path: str,
    participant_ids: List[str],
    all_participants_sheet_data: Dict[str, Dict[str, Dict[str, Any]]],
    ordered_sheet_names: List[str],
    file_ext: str,
    field_mapping: Dict[str, str]
) -> None:
    delim = '\t' if file_ext in ['tsv', 'tab'] else ','
    base_dir = os.path.dirname(os.path.abspath(excel_path)) or "."
    base_name = os.path.splitext(os.path.basename(excel_path))[0]

    targets: Dict[str, Tuple[str, List[str], List[Dict[str, Any]]]] = {}
    for sheet_name in ordered_sheet_names:
        target_file = os.path.join(base_dir, f"{base_name}_{sheet_name}.{file_ext}")
        if os.path.exists(target_file) and os.path.getsize(target_file) > 0:
            headers, rows = _load_delimited_rows(target_file, delim)
        else:
            headers, rows = [], []
        targets[sheet_name] = (target_file, headers, rows)

    for sheet_name in ordered_sheet_names:
        target_file, existing_headers, existing_rows = targets[sheet_name]
        all_headers: List[str] = list(existing_headers)
        for pid in participant_ids:
            raw_data = all_participants_sheet_data.get(pid, {}).get(sheet_name)
            if not raw_data:
                continue
            export_data, _ = build_export_row(pid, sheet_name, raw_data, field_mapping)
            export_data = _sanitize_row(export_data)
            _upsert_row(existing_rows, _unsanitize_formula_value(
                str(export_data.get('participant_id', pid))), export_data)
            for k in export_data.keys():
                if k not in all_headers:
                    all_headers.append(k)

        if existing_rows:
            if 'participant_id' in all_headers:
                all_headers = ['participant_id'] + [h for h in all_headers if h != 'participant_id']
            fd, tmp_path = tempfile.mkstemp(prefix=".csv_", suffix=".tmp", dir=base_dir)
            try:
                with os.fdopen(fd, 'w', newline='', encoding='utf-8') as f:
                    writer = csv.DictWriter(f, fieldnames=all_headers, delimiter=delim, restval='')
                    writer.writeheader()
                    writer.writerows(existing_rows)
                os.replace(tmp_path, target_file)
            except Exception:
                if os.path.exists(tmp_path):
                    try:
                        os.remove(tmp_path)
                    except Exception:
                        logger.warning("Could not remove temp file %s", tmp_path)
                raise


def export_json_batch(
    excel_path: str,
    participant_ids: List[str],
    all_participants_sheet_data: Dict[str, Dict[str, Dict[str, Any]]],
    ordered_sheet_names: List[str],
    field_mapping: Dict[str, str]
) -> None:
    base_dir = os.path.dirname(os.path.abspath(excel_path)) or "."
    base_name = os.path.splitext(os.path.basename(excel_path))[0]

    targets: Dict[str, Tuple[str, List[Dict[str, Any]]]] = {}
    for sheet_name in ordered_sheet_names:
        target_json = os.path.join(base_dir, f"{base_name}_{sheet_name}.json")
        existing_rows = _load_json_rows(target_json) if os.path.exists(target_json) else []
        targets[sheet_name] = (target_json, existing_rows)

    for sheet_name in ordered_sheet_names:
        target_json, existing_rows = targets[sheet_name]
        for pid in participant_ids:
            raw_data = all_participants_sheet_data.get(pid, {}).get(sheet_name)
            if raw_data:
                export_data, _ = build_export_row(pid, sheet_name, raw_data, field_mapping)
                _upsert_row(existing_rows, pid, export_data)

        if existing_rows:
            fd, tmp_path = tempfile.mkstemp(prefix=".json_", suffix=".tmp", dir=base_dir)
            try:
                with os.fdopen(fd, 'w', encoding='utf-8') as f:
                    json.dump(existing_rows, f, indent=2, ensure_ascii=False)
                os.replace(tmp_path, target_json)
            except Exception:
                if os.path.exists(tmp_path):
                    try:
                        os.remove(tmp_path)
                    except Exception:
                        logger.warning("Could not remove temp file %s", tmp_path)
                raise


def readout_batch(
    excel_path: str,
    participant_ids: List[str],
    all_participants_sheet_data: Dict[str, Dict[str, Dict[str, Any]]],
    root_order: List[str],
    field_mapping: Dict[str, str]
) -> Optional[str]:
    """Write all processed participants in a single session across supported
    formats. Returns the provenance log path (or None if it could not be
    written). Raises MasterfileReadError without touching anything if an
    existing masterfile is unreadable."""
    if not excel_path:
        raise ValueError("Please select a masterfile! (Expand 'Configuration Settings' to select masterfile)")

    file_ext = excel_path.lower().rsplit('.', 1)[-1]
    all_sheet_names: Set[str] = set()
    for pid in participant_ids:
        all_sheet_names.update(all_participants_sheet_data.get(pid, {}).keys())

    ordered_sheet_names = sorted(
        all_sheet_names,
        key=lambda s: (root_order.index(s) if s in root_order else 9999, natural_sort_key(s))
    )

    if file_ext in ['xls', 'xlsx']:
        export_excel_batch(excel_path, participant_ids, all_participants_sheet_data, root_order, field_mapping)
    elif file_ext == 'parquet':
        export_parquet_batch(excel_path, participant_ids, all_participants_sheet_data, ordered_sheet_names, field_mapping)
    elif file_ext in ['csv', 'tsv', 'tab']:
        export_delimited_batch(excel_path, participant_ids, all_participants_sheet_data, ordered_sheet_names, file_ext, field_mapping)
    elif file_ext == 'json':
        export_json_batch(excel_path, participant_ids, all_participants_sheet_data, ordered_sheet_names, field_mapping)
    else:
        raise ValueError(f"Unsupported masterfile format: {file_ext}")

    return _write_export_log(excel_path, file_ext, participant_ids, ordered_sheet_names)
