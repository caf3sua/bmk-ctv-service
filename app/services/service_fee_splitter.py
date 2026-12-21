from collections import defaultdict
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Tuple


SPLIT_TYPE_ORIGINAL = "ORIGINAL"
SPLIT_TYPE_NO_SPLIT_JAN = "NO_SPLIT_JAN"
SPLIT_TYPE_HOLD_RELEASE = "HOLD_RELEASE"
SPLIT_TYPE_HOLD_RELEASE_PRIOR_YEAR = "HOLD_RELEASE_PRIOR_YEAR"
SPLIT_TYPE_RESIGN_CURRENT = "RESIGN_CURRENT"
SPLIT_TYPE_RESIGN_NEXT = "RESIGN_NEXT"

SPLIT_LABELS = {
    SPLIT_TYPE_ORIGINAL: "Dòng gốc",
    SPLIT_TYPE_NO_SPLIT_JAN: "Tháng 1 (không tách HOLD)",
    SPLIT_TYPE_HOLD_RELEASE: "Tách Hoàn KPI",
    SPLIT_TYPE_HOLD_RELEASE_PRIOR_YEAR: "Tách Hoàn KPI (năm trước → T1)",
    SPLIT_TYPE_RESIGN_CURRENT: "Tách Nghỉ việc (kỳ hiện tại)",
    SPLIT_TYPE_RESIGN_NEXT: "Tách Nghỉ việc (kỳ sau)",
}


def parse_period_yyyy_mm(period_str: str) -> Tuple[int, int]:
    """Parse 'YYYYMM' -> (year, month). Returns (0, 0) if invalid."""
    s = str(period_str or "").strip()
    if len(s) == 6 and s.isdigit():
        y, m = int(s[:4]), int(s[4:])
        if 1 <= m <= 12:
            return y, m
    return 0, 0


def format_period_yyyy_mm(year: int, month: int) -> str:
    return f"{year:04d}{month:02d}"


def add_months(period_str: str, delta: int = 1) -> str:
    year, month = parse_period_yyyy_mm(period_str)
    if year == 0:
        return period_str
    total = (year * 12 + (month - 1)) + delta
    new_year = total // 12
    new_month = (total % 12) + 1
    return format_period_yyyy_mm(new_year, new_month)


def normalize_effective_period(raw_period: str, target_year: int) -> Tuple[str, int, int, bool, bool]:
    """
    Normalize a raw payrollPeriod cell from Excel against the target management year.

    Returns: (effective_period, eff_year, eff_month, is_prior_year_carryover, is_range_period)
    Rule confirmed by business:
      - Prior-year periods (e.g. 202506..202512) and range periods containing prior year
        (e.g. 202509-202510, 202512-202601) are treated as YYYY01 of target_year for HOLD/HOÀN calculation.
    """
    s = str(raw_period or "").strip()
    is_range = "-" in s
    start_part = s.split("-")[0].strip() if is_range else s
    y, m = parse_period_yyyy_mm(start_part)
    if y == 0:
        return format_period_yyyy_mm(target_year, 1), target_year, 1, True, is_range
    if y < target_year:
        return format_period_yyyy_mm(target_year, 1), target_year, 1, True, is_range
    return format_period_yyyy_mm(y, m), y, m, False, is_range


def _allocate_tax_and_net(
    rows: List[Dict[str, Any]],
    main_idx: int,
    orig_has_tax: bool,
    orig_taxable_income: float,
    orig_personal_insurance: float,
    orig_tax: float,
    orig_after_tax_adj: float,
    orig_net_income: float,
) -> None:
    """
    Distribute taxableIncome (Q), personalIncomeTax (R), netIncome (T) across split rows
    while preserving 100% exact totals matching the original row.

    Rules confirmed by business:
      - If original R == 0 (tax-exempt/commitment): every split row gets R = 0.
      - If original R > 0: every split row gets R = round(Q * 0.10).
      - Rounding remainder (if any) and personalInsurance (O) / afterTaxAdjustment (S)
        are placed on the main row (main_idx).
    """
    for i, r in enumerate(rows):
        n_val = round(float(r.get("totalIncome", 0.0)))
        r["totalIncome"] = n_val
        if i == main_idx:
            r["personalInsurance"] = round(orig_personal_insurance)
            r["afterTaxAdjustment"] = round(orig_after_tax_adj)
            r["taxableIncome"] = n_val - round(orig_personal_insurance)
        else:
            r["personalInsurance"] = 0.0
            r["afterTaxAdjustment"] = 0.0
            r["taxableIncome"] = n_val

    # Reconcile taxableIncome rounding difference onto main row
    sum_q = sum(r["taxableIncome"] for r in rows)
    q_diff = round(orig_taxable_income) - sum_q
    if abs(q_diff) > 0:
        rows[main_idx]["taxableIncome"] += q_diff

    if not orig_has_tax:
        for r in rows:
            r["personalIncomeTax"] = 0.0
            r["netIncome"] = r["taxableIncome"] + r["afterTaxAdjustment"]
    else:
        for i, r in enumerate(rows):
            if i != main_idx:
                r["personalIncomeTax"] = round(r["taxableIncome"] * 0.1)
                r["netIncome"] = r["taxableIncome"] - r["personalIncomeTax"]
        sum_other_tax = sum(r["personalIncomeTax"] for i, r in enumerate(rows) if i != main_idx)
        main_tax = round(orig_tax) - sum_other_tax
        rows[main_idx]["personalIncomeTax"] = max(0.0, main_tax) if orig_tax >= 0 else main_tax
        rows[main_idx]["netIncome"] = (
            rows[main_idx]["taxableIncome"]
            - rows[main_idx]["personalIncomeTax"]
            + rows[main_idx]["afterTaxAdjustment"]
        )

    # Final safety check for net income rounding
    sum_t = sum(r["netIncome"] for r in rows)
    t_diff = round(orig_net_income) - sum_t
    if abs(t_diff) > 0:
        rows[main_idx]["netIncome"] += t_diff

    # Update checkDiff = contractFee - totalIncome
    for r in rows:
        r["checkDiff"] = round(float(r.get("contractFee", 0.0)) - float(r.get("totalIncome", 0.0)))


def _base_split_row(src: Dict[str, Any], target_period: str, split_type: str, is_split: bool) -> Dict[str, Any]:
    ty, tm = parse_period_yyyy_mm(target_period)
    return {
        "year": src.get("year", ty),
        "sourceFeeId": str(src.get("_id") or src.get("id") or ""),
        "employeeCode": src.get("employeeCode", ""),
        "fullName": src.get("fullName", ""),
        "taxCode": src.get("taxCode", ""),
        "bankAccountName": src.get("bankAccountName", ""),
        "bankAccountNumber": src.get("bankAccountNumber", ""),
        "bankName": src.get("bankName", ""),
        "actualWorkdays": float(src.get("actualWorkdays", 0.0)),
        "contractFee": float(src.get("contractFee", 0.0)),
        "workdayFee": float(src.get("workdayFee", 0.0)),
        "holdKpi": float(src.get("holdKpi", 0.0)),
        "releaseKpi": float(src.get("releaseKpi", 0.0)),
        "taxableAdjustment": float(src.get("taxableAdjustment", 0.0)),
        "totalIncome": float(src.get("totalIncome", 0.0)),
        "personalInsurance": float(src.get("personalInsurance", 0.0)),
        "companyInsurance": float(src.get("companyInsurance", 0.0)),
        "taxableIncome": float(src.get("taxableIncome", 0.0)),
        "personalIncomeTax": float(src.get("personalIncomeTax", 0.0)),
        "afterTaxAdjustment": float(src.get("afterTaxAdjustment", 0.0)),
        "netIncome": float(src.get("netIncome", 0.0)),
        "workLocation": src.get("workLocation", ""),
        "note": src.get("note", ""),
        "coldHoldInfo": src.get("coldHoldInfo", ""),
        "onboardDate": src.get("onboardDate"),
        "offboardDate": src.get("offboardDate"),
        "email": src.get("email", ""),
        "paymentDate": src.get("paymentDate"),
        "paymentContent": src.get("paymentContent", ""),
        "checkDiff": float(src.get("checkDiff", 0.0)),
        "rawClassification": src.get("rawClassification", ""),
        "originalPeriod": src.get("rawPeriod") or src.get("payrollPeriod", ""),
        "targetPeriod": target_period,
        "targetYear": ty,
        "targetMonth": tm,
        "splitType": split_type,
        "splitLabel": SPLIT_LABELS.get(split_type, split_type),
        "splitIndex": 1,
        "isSplit": is_split,
        "allocatedFromHoldPeriod": None,
    }


def run_split_engine(
    source_rows: List[Dict[str, Any]],
    year: int,
    standard_workdays: Dict[str, Optional[float]],
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], Dict[str, int]]:
    """
    Execute the complete cost-splitting engine for one year.

    Returns:
        split_rows: List of resulting split documents (ready for bmk_ctv_service_fee_splits).
        hold_ledger: List of HOLD ledger documents (ready for bmk_ctv_service_fee_holds).
        stats: Summary counters.
    """
    jan_period = format_period_yyyy_mm(year, 1)
    now_iso = datetime.now(timezone.utc).isoformat()

    # Sort chronologically by effectivePeriod, then sourceRow, then employeeCode
    def sort_key(r: Dict[str, Any]):
        eff = r.get("effectivePeriod") or r.get("payrollPeriod") or ""
        return (eff, r.get("sourceRow") or 0, r.get("employeeCode") or "")

    sorted_rows = sorted(source_rows, key=sort_key)

    # Group open holds per employee (FIFO queue of dicts pointing into hold_ledger)
    open_holds_by_emp: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    hold_ledger: List[Dict[str, Any]] = []
    split_rows: List[Dict[str, Any]] = []

    stats = {
        "totalSourceRows": len(sorted_rows),
        "totalSplitRows": 0,
        "holdRecordsCount": 0,
        "releaseSplitRows": 0,
        "resignSplitRows": 0,
        "janSkippedHoldCount": 0,
        "priorYearReleasedToJanCount": 0,
    }

    for src in sorted_rows:
        emp = str(src.get("employeeCode") or "").strip()
        src_id = str(src.get("_id") or src.get("id") or "")
        eff_period = src.get("effectivePeriod") or ""
        if not eff_period:
            eff_period, _, _, _, _ = normalize_effective_period(
                src.get("rawPeriod") or src.get("payrollPeriod") or "", year
            )
        eff_year, eff_month = parse_period_yyyy_mm(eff_period)

        hold_kpi = float(src.get("holdKpi", 0.0) or 0.0)
        release_kpi = float(src.get("releaseKpi", 0.0) or 0.0)
        actual_days = float(src.get("actualWorkdays", 0.0) or 0.0)
        contract_fee = float(src.get("contractFee", 0.0) or 0.0)
        total_income = float(src.get("totalIncome", 0.0) or 0.0)
        orig_taxable = float(src.get("taxableIncome", 0.0) or 0.0)
        orig_personal_ins = float(src.get("personalInsurance", 0.0) or 0.0)
        orig_tax = float(src.get("personalIncomeTax", 0.0) or 0.0)
        orig_after_tax_adj = float(src.get("afterTaxAdjustment", 0.0) or 0.0)
        orig_net = float(src.get("netIncome", 0.0) or 0.0)
        orig_has_tax = abs(orig_tax) > 0

        # Step 1: Always record positive HOLD KPIs into the ledger (including January!)
        if hold_kpi > 0:
            ledger_doc = {
                "year": year,
                "employeeCode": emp,
                "fullName": src.get("fullName", ""),
                "taxCode": src.get("taxCode", ""),
                "contractFee": contract_fee,
                "holdPeriod": eff_period,
                "paymentDate": src.get("paymentDate"),
                "holdAmount": round(hold_kpi),
                "releasedAmount": 0.0,
                "remainingAmount": round(hold_kpi),
                "status": "OPEN",
                "allocations": [],
                "sourceFeeId": src_id,
                "updatedAt": now_iso,
            }
            hold_ledger.append(ledger_doc)
            open_holds_by_emp[emp].append(ledger_doc)
            stats["holdRecordsCount"] += 1

        release_children: List[Dict[str, Any]] = []
        remaining_income = total_income
        remaining_release_kpi = release_kpi
        is_jan = eff_month == 1

        # Step 2: Handle HOÀN KPIs (priority BEFORE resignation split)
        if is_jan:
            if release_kpi > 0:
                stats["janSkippedHoldCount"] += 1
        elif release_kpi > 0:
            to_allocate = round(release_kpi)
            emp_holds = open_holds_by_emp.get(emp, [])

            for hdoc in emp_holds:
                if to_allocate <= 0:
                    break
                # Only match holds from periods strictly <= current period
                if hdoc["remainingAmount"] <= 0 or hdoc["holdPeriod"] > eff_period:
                    continue
                matched = min(to_allocate, hdoc["remainingAmount"])
                # Create split row pointing to the holdPeriod
                child = _base_split_row(src, hdoc["holdPeriod"], SPLIT_TYPE_HOLD_RELEASE, True)
                child["holdKpi"] = 0.0
                child["releaseKpi"] = 0.0
                child["totalIncome"] = matched
                child["workdayFee"] = 0.0
                child["taxableAdjustment"] = 0.0
                child["companyInsurance"] = 0.0
                child["allocatedFromHoldPeriod"] = hdoc["holdPeriod"]
                release_children.append(child)

                # Update hold ledger
                hdoc["releasedAmount"] = round(hdoc["releasedAmount"] + matched)
                hdoc["remainingAmount"] = round(hdoc["holdAmount"] - hdoc["releasedAmount"])
                hdoc["status"] = "RELEASED" if hdoc["remainingAmount"] <= 0 else "PARTIAL"
                hdoc["allocations"].append({
                    "releasePeriod": eff_period,
                    "sourceFeeId": src_id,
                    "amount": matched,
                    "paymentDate": src.get("paymentDate"),
                })

                to_allocate = round(to_allocate - matched)
                remaining_income = round(remaining_income - matched)
                remaining_release_kpi = round(remaining_release_kpi - matched)
                stats["releaseSplitRows"] += 1

            # Any leftover HOÀN KPIs exceeding current-year HOLDs -> assign to January of current year
            if to_allocate > 0:
                child = _base_split_row(src, jan_period, SPLIT_TYPE_HOLD_RELEASE_PRIOR_YEAR, True)
                child["holdKpi"] = 0.0
                child["releaseKpi"] = 0.0
                child["totalIncome"] = to_allocate
                child["workdayFee"] = 0.0
                child["taxableAdjustment"] = 0.0
                child["companyInsurance"] = 0.0
                child["allocatedFromHoldPeriod"] = jan_period
                child["note"] = (
                    f"{child['note']} | Hoàn HOLD năm trước → T1/{year}".strip(" |")
                )
                release_children.append(child)

                remaining_income = round(remaining_income - to_allocate)
                remaining_release_kpi = round(remaining_release_kpi - to_allocate)
                stats["releaseSplitRows"] += 1
                stats["priorYearReleasedToJanCount"] += 1

        # Step 3: Check resignation split (actualWorkdays > standardWorkdays[month] AND remaining_income > (contractFee - holdKpi))
        std_days = standard_workdays.get(str(eff_month))
        cap_current = max(0.0, contract_fee - max(0.0, hold_kpi))
        is_resign_split = (
            std_days is not None
            and std_days > 0
            and actual_days > float(std_days)
            and remaining_income > cap_current
            and contract_fee > 0
        )

        # Build resulting rows for this source record
        result_for_src: List[Dict[str, Any]] = []
        if not release_children and not is_resign_split:
            stype = SPLIT_TYPE_NO_SPLIT_JAN if (is_jan and release_kpi > 0) else SPLIT_TYPE_ORIGINAL
            main_row = _base_split_row(src, eff_period, stype, False)
            result_for_src.append(main_row)
            main_idx = 0
        elif is_resign_split:
            # Main row stays in current period with (contractFee - holdKpi) so later HOLD release won't exceed contractFee
            curr_row = _base_split_row(src, eff_period, SPLIT_TYPE_RESIGN_CURRENT, True)
            curr_row["totalIncome"] = round(cap_current)
            if release_children:
                curr_row["releaseKpi"] = max(0.0, round(remaining_release_kpi))

            next_period = add_months(eff_period, 1)
            next_row = _base_split_row(src, next_period, SPLIT_TYPE_RESIGN_NEXT, True)
            next_row["holdKpi"] = 0.0
            next_row["releaseKpi"] = 0.0
            next_row["workdayFee"] = 0.0
            next_row["taxableAdjustment"] = 0.0
            next_row["companyInsurance"] = 0.0
            next_row["totalIncome"] = round(remaining_income - cap_current)

            result_for_src.append(curr_row)
            result_for_src.append(next_row)
            result_for_src.extend(release_children)
            main_idx = 0
            stats["resignSplitRows"] += 1
        else:
            # Only HOLD release split (no resignation split)
            main_row = _base_split_row(src, eff_period, SPLIT_TYPE_ORIGINAL, True)
            main_row["splitLabel"] = "Dòng chính (đã tách Hoàn KPI)"
            main_row["totalIncome"] = round(remaining_income)
            main_row["releaseKpi"] = max(0.0, round(remaining_release_kpi))
            result_for_src.append(main_row)
            result_for_src.extend(release_children)
            main_idx = 0

        # Step 4: Allocate Q, R, T accurately across result_for_src
        if len(result_for_src) > 1:
            _allocate_tax_and_net(
                result_for_src,
                main_idx=main_idx,
                orig_has_tax=orig_has_tax,
                orig_taxable_income=orig_taxable,
                orig_personal_insurance=orig_personal_ins,
                orig_tax=orig_tax,
                orig_after_tax_adj=orig_after_tax_adj,
                orig_net_income=orig_net,
            )

        for idx_s, r in enumerate(result_for_src, start=1):
            r["splitIndex"] = idx_s
            split_rows.append(r)

    stats["totalSplitRows"] = len(split_rows)
    return split_rows, hold_ledger, stats
