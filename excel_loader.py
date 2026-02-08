# excel_loader.py
# Load UDS TC Excel into internal models (models.py)
#
# Supports template sheets:
# - TC_List: base TC meta (TC_ID, TC_Type, Category, ECU, Enable, Description, TC_Role)
# - TC_Request: request fields + TC chaining (PreCondition/Followup/Cleanup)
# - TC_Expectation: expectation fields + optional verification/recovery hints
#
# NOTE:
# - This loader is designed to be robust against column order changes
# - It relies on HEADER NAMES, not column positions

from __future__ import annotations

from dataclasses import asdict
from pathlib import Path
from typing import Any, Dict, Optional, List, Tuple

from openpyxl import load_workbook

from models import (
    TestCase, TestCaseSet,
    RequestSpec, ExpectationSpec, TimingSpec,
    normalize_enum,
)


def _to_bool(v: Any, default: bool = True) -> bool:
    """Best-effort conversion of Excel cell values to bool."""
    if v is None:
        return default
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return bool(int(v))
    if isinstance(v, str):
        s = v.strip().lower()
        if s in ("true", "t", "yes", "y", "1", "o", "ok", "on"):
            return True
        if s in ("false", "f", "no", "n", "0", "x", "off"):
            return False
    return default


def _read_sheet_as_dicts(wb, sheet_name: str) -> Tuple[List[str], List[Dict[str, Any]]]:
    """Return (headers, rows_as_dict) for the given sheet."""
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Missing required sheet: {sheet_name}")

    ws = wb[sheet_name]
    headers = [c.value for c in ws[1]]
    if not headers or headers[0] is None:
        raise ValueError(f"Sheet {sheet_name} has no header row." )

    rows: List[Dict[str, Any]] = []
    for r in range(2, ws.max_row + 1):
        row_dict: Dict[str, Any] = {}
        empty = True
        for c, h in enumerate(headers, start=1):
            if h is None or str(h).strip() == "":
                continue
            val = ws.cell(row=r, column=c).value
            if val is not None and str(val).strip() != "":
                empty = False
            row_dict[str(h).strip()] = val
        if not empty:
            rows.append(row_dict)
    return [str(h).strip() for h in headers if h is not None and str(h).strip() != ""], rows


def _require(row: Dict[str, Any], key: str, ctx: str) -> Any:
    if key not in row:
        raise ValueError(f"Missing column '{key}' in {ctx}")
    return row.get(key)


def _detect_cycles(tc_map: Dict[str, TestCase]) -> List[List[str]]:
    """Detect cycles in PreCondition/Followup/Cleanup references."""
    edges: Dict[str, List[str]] = {}
    for tc_id, tc in tc_map.items():
        refs = []
        for ref in (tc.precondition_tc_id, tc.followup_tc_id, tc.cleanup_tc_id):
            if ref:
                refs.append(ref)
        edges[tc_id] = refs

    visiting = set()
    visited = set()
    stack: List[str] = []
    cycles: List[List[str]] = []

    def dfs(n: str):
        if n in visiting:
            # cycle found: slice stack
            if n in stack:
                i = stack.index(n)
                cycles.append(stack[i:] + [n])
            return
        if n in visited:
            return
        visiting.add(n)
        stack.append(n)
        for m in edges.get(n, []):
            if m in tc_map:  # ignore refs to unknown here; validator can handle separately
                dfs(m)
        stack.pop()
        visiting.remove(n)
        visited.add(n)

    for node in tc_map.keys():
        dfs(node)

    # Deduplicate cycles (basic)
    uniq = []
    seen = set()
    for cyc in cycles:
        key = "->".join(cyc)
        if key not in seen:
            seen.add(key)
            uniq.append(cyc)
    return uniq


def load_testcases_from_excel(xlsx_path: str | Path) -> TestCaseSet:
    """Load UDS TC Excel into TestCaseSet."""
    xlsx_path = Path(xlsx_path)
    wb = load_workbook(xlsx_path, data_only=True)

    # Read sheets
    _, tc_list_rows = _read_sheet_as_dicts(wb, "TC_List")
    _, req_rows = _read_sheet_as_dicts(wb, "TC_Request")
    _, exp_rows = _read_sheet_as_dicts(wb, "TC_Expectation")

    # Index by TC_ID
    tc_list_by_id: Dict[str, Dict[str, Any]] = {}
    for row in tc_list_rows:
        tc_id = str(_require(row, "TC_ID", "TC_List")).strip()
        tc_list_by_id[tc_id] = row

    req_by_id: Dict[str, Dict[str, Any]] = {}
    for row in req_rows:
        tc_id = str(_require(row, "TC_ID", "TC_Request")).strip()
        req_by_id[tc_id] = row

    exp_by_id: Dict[str, Dict[str, Any]] = {}
    for row in exp_rows:
        tc_id = str(_require(row, "TC_ID", "TC_Expectation")).strip()
        exp_by_id[tc_id] = row

    # Merge: TC_List is the authoritative index for what TCs exist.
    tcs = TestCaseSet()
    for tc_id, meta in tc_list_by_id.items():
        # Meta fields
        tc_type = normalize_enum(meta.get("TC_Type")) or "IMPLEMENTATION"
        tc_role = normalize_enum(meta.get("TC_Role")) or "TEST"
        enable = _to_bool(meta.get("Enable"), default=True)

        # Category/ECU/Description are stored in meta
        tc_meta: Dict[str, str] = {}
        for k in ("Category", "ECU", "Description"):
            v = meta.get(k)
            if v is not None and str(v).strip() != "":
                tc_meta[k.upper()] = str(v).strip()

        # Request (from TC_Request)
        req = req_by_id.get(tc_id, {})
        service_id = normalize_enum(str(req.get("Service_ID") or "").strip())
        addressing = normalize_enum(str(req.get("Addressing") or "").strip()) or "PHYSICAL"
        required_session = normalize_enum(str(req.get("Required_Session") or "").strip())
        required_security = normalize_enum(str(req.get("Required_Security") or "").strip())
        identifier_type = normalize_enum(str(req.get("Identifier_Type") or "").strip())
        identifier = str(req.get("DID") or "").strip()  # Column name is DID but represents DID/RID/IOID
        subfunction = normalize_enum(str(req.get("SubFunction") or "").strip())
        control_option = normalize_enum(str(req.get("Control_Option") or "").strip())
        write_data = str(req.get("Write_Data") or "").strip()

        timing = TimingSpec(
            hold_time_ms=str(req.get("Hold_Time_ms") or "").strip(),
            poll_interval_ms=str(req.get("Poll_Interval_ms") or "").strip(),
            max_wait_ms=str(req.get("Max_Wait_ms") or "").strip(),
        )

        request = RequestSpec(
            service_id=service_id,
            subfunction=subfunction,
            identifier_type=identifier_type,
            identifier=identifier,
            write_data=write_data,
            addressing=addressing,
            control_option=control_option,
            required_session=required_session,
            required_security=required_security,
            timing=timing,
        )

        # Chain references live in TC_Request in this template
        pre = str(req.get("PreCondition_TC_ID") or "").strip()
        fol = str(req.get("Followup_TC_ID") or "").strip()
        cle = str(req.get("Cleanup_TC_ID") or "").strip()

        # Expectation (from TC_Expectation)
        exp = exp_by_id.get(tc_id, {})
        expectation = ExpectationSpec(
            expected_response_type=str(exp.get("Expected_Response_Type") or "POSITIVE").strip(),
            expected_nrc=str(exp.get("Expected_NRC") or "").strip(),
            expected_data_length=str(exp.get("Expected_Data_Length") or "").strip(),
            expected_data_pattern=str(exp.get("Expected_Data_Pattern") or "").strip(),
            expected_value_rule=str(exp.get("Expected_Value_Rule") or "").strip(),
            allow_response_pending=str(exp.get("Allow_ResponsePending") or "").strip(),
        )

        # Store additional expectation columns into meta
        for k in ("Expected_Routine_Result", "Expected_Result_Code", "Verify_TC_ID", "Recover_TC_ID", "Notes"):
            v = exp.get(k)
            if v is not None and str(v).strip() != "":
                tc_meta[k.upper()] = str(v).strip()

        # Notes from request also stored
        if req.get("Notes") is not None and str(req.get("Notes")).strip() != "":
            tc_meta["REQUEST_NOTES"] = str(req.get("Notes")).strip()

        tc = TestCase(
            tc_id=tc_id,
            tc_type=tc_type,
            tc_role=tc_role,
            enable=enable,
            precondition_tc_id=pre,
            followup_tc_id=fol,
            cleanup_tc_id=cle,
            request=request,
            expectation=expectation,
            meta=tc_meta,
        )
        tc.normalize()
        tcs.add(tc)

    # Light sanity checks
    tc_map = {tc.tc_id: tc for tc in tcs.testcases}
    cycles = _detect_cycles(tc_map)
    if cycles:
        # Some templates may include illustrative placeholder references that form cycles.
        # Do not hard-fail by default; report as a warning so the UI/validator can handle it.
        cycle_str = "\n".join(["  - " + " -> ".join(c) for c in cycles])
        print(f"[WARN] Cycle detected in TC references:\n{cycle_str}")

    return tcs


if __name__ == "__main__":
    import argparse
    import json

    ap = argparse.ArgumentParser(description="Load UDS TC Excel into internal TestCaseSet.")
    ap.add_argument("xlsx", help="Path to UDS TC Excel file")
    ap.add_argument("--dump", action="store_true", help="Dump parsed TCs as JSON (summary)")
    args = ap.parse_args()

    tcs = load_testcases_from_excel(args.xlsx)
    print(f"Loaded {len(tcs.testcases)} testcases.")
    if args.dump:
        data = [{
            "tc_id": tc.tc_id,
            "tc_type": tc.tc_type,
            "tc_role": tc.tc_role,
            "enable": tc.enable,
            "pre": tc.precondition_tc_id,
            "follow": tc.followup_tc_id,
            "cleanup": tc.cleanup_tc_id,
            "service": tc.request.service_id,
            "subfunction": tc.request.subfunction,
            "identifier_type": tc.request.identifier_type,
            "identifier": tc.request.identifier,
            "control_option": tc.request.control_option,
            "expected": tc.expectation.expected_response_type,
        } for tc in tcs.testcases]
        print(json.dumps(data, indent=2, ensure_ascii=False))
