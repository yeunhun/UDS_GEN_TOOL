# excel_writer.py
# Write internal models (models.py) back to UDS TC Excel (openpyxl)
#
# Supports:
# 1) Create new Excel from a template file and write all TCs
# 2) Append/Update TCs into an existing Excel (merge)
#
# Template expected sheets (UDS_TC_Template_v3.xlsx):
# - TC_List
# - TC_Request
# - TC_Expectation
#
# This writer is header-driven (robust to column order changes).

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, Optional, List, Tuple

from openpyxl import load_workbook

from models import TestCaseSet, TestCase, normalize_enum


def _sheet_header_map(ws) -> Dict[str, int]:
    """Return header name -> 1-based column index."""
    header_map: Dict[str, int] = {}
    for idx, cell in enumerate(ws[1], start=1):
        if cell.value is None:
            continue
        name = str(cell.value).strip()
        if name:
            header_map[name] = idx
    return header_map


def _find_row_by_tc_id(ws, header_map: Dict[str, int], tc_id: str) -> Optional[int]:
    """Find row index by TC_ID, return None if not found."""
    col = header_map.get("TC_ID")
    if not col:
        raise ValueError("Sheet missing TC_ID column")
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=col).value
        if v is None:
            continue
        if str(v).strip() == tc_id:
            return r
    return None


def _next_append_row(ws) -> int:
    """Return next empty row index for append."""
    return ws.max_row + 1


def _set_cell(ws, row: int, col: int, value: Any):
    ws.cell(row=row, column=col).value = value


def _write_tc_list_row(ws, header: Dict[str, int], tc: TestCase, row: int):
    _set_cell(ws, row, header["TC_ID"], tc.tc_id)
    if "TC_Type" in header: _set_cell(ws, row, header["TC_Type"], tc.tc_type)
    if "Enable" in header: _set_cell(ws, row, header["Enable"], bool(tc.enable))
    if "TC_Role" in header: _set_cell(ws, row, header["TC_Role"], tc.tc_role)

    # Optional meta fields
    if "Category" in header:
        _set_cell(ws, row, header["Category"], tc.meta.get("CATEGORY", ""))
    if "ECU" in header:
        _set_cell(ws, row, header["ECU"], tc.meta.get("ECU", ""))
    if "Description" in header:
        _set_cell(ws, row, header["Description"], tc.meta.get("DESCRIPTION", ""))


def _write_tc_request_row(ws, header: Dict[str, int], tc: TestCase, row: int):
    req = tc.request
    _set_cell(ws, row, header["TC_ID"], tc.tc_id)

    if "Service_ID" in header: _set_cell(ws, row, header["Service_ID"], req.service_id)
    if "DID" in header: _set_cell(ws, row, header["DID"], req.identifier)  # DID/RID/IOID shared
    if "Write_Data" in header: _set_cell(ws, row, header["Write_Data"], req.write_data)
    if "Addressing" in header: _set_cell(ws, row, header["Addressing"], req.addressing)
    if "Required_Session" in header: _set_cell(ws, row, header["Required_Session"], req.required_session)
    if "Required_Security" in header: _set_cell(ws, row, header["Required_Security"], req.required_security)
    if "Identifier_Type" in header: _set_cell(ws, row, header["Identifier_Type"], req.identifier_type)
    if "SubFunction" in header: _set_cell(ws, row, header["SubFunction"], req.subfunction)
    if "Control_Option" in header: _set_cell(ws, row, header["Control_Option"], req.control_option)

    # Timing
    if "Hold_Time_ms" in header: _set_cell(ws, row, header["Hold_Time_ms"], req.timing.hold_time_ms)
    if "Poll_Interval_ms" in header: _set_cell(ws, row, header["Poll_Interval_ms"], req.timing.poll_interval_ms)
    if "Max_Wait_ms" in header: _set_cell(ws, row, header["Max_Wait_ms"], req.timing.max_wait_ms)

    # Chain refs
    if "PreCondition_TC_ID" in header: _set_cell(ws, row, header["PreCondition_TC_ID"], tc.precondition_tc_id)
    if "Followup_TC_ID" in header: _set_cell(ws, row, header["Followup_TC_ID"], tc.followup_tc_id)
    if "Cleanup_TC_ID" in header: _set_cell(ws, row, header["Cleanup_TC_ID"], tc.cleanup_tc_id)

    # Notes
    if "Notes" in header:
        _set_cell(ws, row, header["Notes"], tc.meta.get("REQUEST_NOTES", ""))


def _write_tc_expectation_row(ws, header: Dict[str, int], tc: TestCase, row: int):
    exp = tc.expectation
    _set_cell(ws, row, header["TC_ID"], tc.tc_id)

    if "Expected_Response_Type" in header: _set_cell(ws, row, header["Expected_Response_Type"], exp.expected_response_type)
    if "Expected_NRC" in header: _set_cell(ws, row, header["Expected_NRC"], exp.expected_nrc)
    if "Expected_Data_Length" in header: _set_cell(ws, row, header["Expected_Data_Length"], exp.expected_data_length)
    if "Expected_Data_Pattern" in header: _set_cell(ws, row, header["Expected_Data_Pattern"], exp.expected_data_pattern)
    if "Expected_Value_Rule" in header: _set_cell(ws, row, header["Expected_Value_Rule"], exp.expected_value_rule)
    if "Allow_ResponsePending" in header: _set_cell(ws, row, header["Allow_ResponsePending"], exp.allow_response_pending)

    # Extended expectation/meta columns if present
    if "Expected_Routine_Result" in header:
        _set_cell(ws, row, header["Expected_Routine_Result"], tc.meta.get("EXPECTED_ROUTINE_RESULT", ""))
    if "Expected_Result_Code" in header:
        _set_cell(ws, row, header["Expected_Result_Code"], tc.meta.get("EXPECTED_RESULT_CODE", ""))
    if "Verify_TC_ID" in header:
        _set_cell(ws, row, header["Verify_TC_ID"], tc.meta.get("VERIFY_TC_ID", ""))
    if "Recover_TC_ID" in header:
        _set_cell(ws, row, header["Recover_TC_ID"], tc.meta.get("RECOVER_TC_ID", ""))
    if "Notes" in header:
        _set_cell(ws, row, header["Notes"], tc.meta.get("NOTES", ""))


def write_all_to_new_excel(tcs: TestCaseSet, template_xlsx: str | Path, out_xlsx: str | Path):
    """Create a new Excel from template and write all testcases (update/append)."""
    template_xlsx = Path(template_xlsx)
    out_xlsx = Path(out_xlsx)

    wb = load_workbook(template_xlsx)
    ws_list = wb["TC_List"]
    ws_req = wb["TC_Request"]
    ws_exp = wb["TC_Expectation"]

    h_list = _sheet_header_map(ws_list)
    h_req = _sheet_header_map(ws_req)
    h_exp = _sheet_header_map(ws_exp)

    # For a new file, we usually want to clear old rows (keep header only)
    def clear_rows(ws):
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)

    clear_rows(ws_list)
    clear_rows(ws_req)
    clear_rows(ws_exp)

    # Write sequentially
    row = 2
    for tc in tcs.testcases:
        _write_tc_list_row(ws_list, h_list, tc, row)
        _write_tc_request_row(ws_req, h_req, tc, row)
        _write_tc_expectation_row(ws_exp, h_exp, tc, row)
        row += 1

    wb.save(out_xlsx)


def append_or_update_excel(tcs: TestCaseSet, in_xlsx: str | Path, out_xlsx: str | Path,
                          on_duplicate: str = "skip"):
    """Append new TCs into an existing Excel, optionally update duplicates.

    on_duplicate:
      - 'skip'   : keep existing, ignore incoming tc_id
      - 'update' : overwrite existing rows for that tc_id
      - 'error'  : raise error on duplicate
    """
    in_xlsx = Path(in_xlsx)
    out_xlsx = Path(out_xlsx)

    wb = load_workbook(in_xlsx)
    ws_list = wb["TC_List"]
    ws_req = wb["TC_Request"]
    ws_exp = wb["TC_Expectation"]

    h_list = _sheet_header_map(ws_list)
    h_req = _sheet_header_map(ws_req)
    h_exp = _sheet_header_map(ws_exp)

    # Build existing index by tc_id (row numbers)
    existing: Dict[str, Dict[str, int]] = {}
    for tc_id_cell_row in range(2, ws_list.max_row + 1):
        v = ws_list.cell(row=tc_id_cell_row, column=h_list["TC_ID"]).value
        if v is None:
            continue
        tc_id = str(v).strip()
        if not tc_id:
            continue
        existing[tc_id] = {
            "TC_List": tc_id_cell_row,
            "TC_Request": _find_row_by_tc_id(ws_req, h_req, tc_id) or -1,
            "TC_Expectation": _find_row_by_tc_id(ws_exp, h_exp, tc_id) or -1,
        }

    for tc in tcs.testcases:
        tc_id = tc.tc_id
        if tc_id in existing:
            if on_duplicate == "skip":
                continue
            if on_duplicate == "error":
                raise ValueError(f"Duplicate TC_ID in existing Excel: {tc_id}")
            if on_duplicate == "update":
                r_list = existing[tc_id]["TC_List"]
                r_req = existing[tc_id]["TC_Request"]
                r_exp = existing[tc_id]["TC_Expectation"]

                _write_tc_list_row(ws_list, h_list, tc, r_list)

                # If request/expectation row didn't exist, append them
                if r_req == -1:
                    r_req = _next_append_row(ws_req)
                    existing[tc_id]["TC_Request"] = r_req
                if r_exp == -1:
                    r_exp = _next_append_row(ws_exp)
                    existing[tc_id]["TC_Expectation"] = r_exp

                _write_tc_request_row(ws_req, h_req, tc, r_req)
                _write_tc_expectation_row(ws_exp, h_exp, tc, r_exp)
            continue

        # Append new TC to the end of each sheet
        r_list = _next_append_row(ws_list)
        r_req = _next_append_row(ws_req)
        r_exp = _next_append_row(ws_exp)

        _write_tc_list_row(ws_list, h_list, tc, r_list)
        _write_tc_request_row(ws_req, h_req, tc, r_req)
        _write_tc_expectation_row(ws_exp, h_exp, tc, r_exp)

        existing[tc_id] = {"TC_List": r_list, "TC_Request": r_req, "TC_Expectation": r_exp}

    wb.save(out_xlsx)


if __name__ == "__main__":
    import argparse
    from excel_loader import load_testcases_from_excel

    ap = argparse.ArgumentParser(description="Write/append UDS TC Excel from internal models.")
    ap.add_argument("--template", default="UDS_TC_Template_v3.xlsx", help="Template Excel path for --new")
    ap.add_argument("--new", dest="new_out", help="Create new Excel file from template and write all TCs")
    ap.add_argument("--append", dest="append_in", help="Existing Excel to append/update")
    ap.add_argument("--out", dest="out", help="Output Excel path (required for --append)")
    ap.add_argument("--from", dest="from_xlsx", help="Load TCs from this Excel first (default: template)")
    ap.add_argument("--dup", choices=["skip", "update", "error"], default="skip", help="Duplicate handling" )
    args = ap.parse_args()

    src = args.from_xlsx or args.template
    tcs = load_testcases_from_excel(src)

    if args.new_out:
        write_all_to_new_excel(tcs, args.template, args.new_out)
        print(f"Wrote new Excel: {args.new_out}")
    elif args.append_in and args.out:
        append_or_update_excel(tcs, args.append_in, args.out, on_duplicate=args.dup)
        print(f"Wrote merged Excel: {args.out}")
    else:
        ap.error("Specify either --new <out.xlsx> OR --append <in.xlsx> --out <out.xlsx> (and optionally --from <src.xlsx>)")
