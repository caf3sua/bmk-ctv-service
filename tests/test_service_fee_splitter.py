import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app.services.service_fee_splitter import (
    SPLIT_TYPE_HOLD_RELEASE,
    SPLIT_TYPE_HOLD_RELEASE_PRIOR_YEAR,
    SPLIT_TYPE_NO_SPLIT_JAN,
    SPLIT_TYPE_RESIGN_CURRENT,
    SPLIT_TYPE_RESIGN_NEXT,
    normalize_effective_period,
    run_split_engine,
)

STD_DAYS = {
    "1": 23.5, "2": 23, "3": 20.5, "4": 25, "5": 21,
    "6": 24, "7": 23, "8": 22.5, "9": 23.5, "10": 22, "11": 23.5, "12": None,
}


def _row(
    emp="10001",
    period="202601",
    days=20.0,
    contract=4000000,
    workday=4000000,
    hold=0,
    release=0,
    total=None,
    tax_rate=0.0,
    source_row=1,
    _id="r1",
):
    if total is None:
        total = workday - hold + release
    tax = round(total * tax_rate)
    eff, _, _, is_prior, is_range = normalize_effective_period(period, 2026)
    return {
        "_id": _id,
        "year": 2026,
        "employeeCode": emp,
        "fullName": "CTV Test",
        "taxCode": "0123456789",
        "actualWorkdays": days,
        "contractFee": contract,
        "workdayFee": workday,
        "holdKpi": hold,
        "releaseKpi": release,
        "taxableAdjustment": 0,
        "totalIncome": total,
        "personalInsurance": 0,
        "companyInsurance": 0,
        "taxableIncome": total,
        "personalIncomeTax": tax,
        "afterTaxAdjustment": 0,
        "netIncome": total - tax,
        "payrollPeriod": period,
        "rawPeriod": period,
        "effectivePeriod": eff,
        "isPriorYearCarryover": is_prior,
        "isRangePeriod": is_range,
        "sourceRow": source_row,
    }


def test_jan_skips_hold_release_but_records_hold_and_splits_resign():
    rows = [
        _row(_id="j1", period="202601", hold=500000, release=200000, total=3700000),
        _row(_id="j2", emp="10002", period="202601", days=26.0, contract=4000000, workday=4400000, tax_rate=0.1, source_row=2),
        _row(_id="f1", period="202602", hold=0, release=500000, total=4500000, source_row=3),
    ]
    splits, ledger, stats = run_split_engine(rows, 2026, STD_DAYS)
    j1_splits = [s for s in splits if s["sourceFeeId"] == "j1"]
    assert len(j1_splits) == 1
    assert j1_splits[0]["splitType"] == SPLIT_TYPE_NO_SPLIT_JAN

    # Hold from Jan IS recorded and released by Feb
    assert len(ledger) == 1
    assert ledger[0]["holdPeriod"] == "202601"
    assert ledger[0]["releasedAmount"] == 500000
    assert ledger[0]["status"] == "RELEASED"

    # Jan resignation STILL splits into Feb
    j2_splits = [s for s in splits if s["sourceFeeId"] == "j2"]
    assert len(j2_splits) == 2
    assert j2_splits[0]["splitType"] == SPLIT_TYPE_RESIGN_CURRENT
    assert j2_splits[0]["targetPeriod"] == "202601"
    assert j2_splits[0]["totalIncome"] == 4000000
    assert j2_splits[1]["splitType"] == SPLIT_TYPE_RESIGN_NEXT
    assert j2_splits[1]["targetPeriod"] == "202602"
    assert j2_splits[1]["totalIncome"] == 400000
    assert sum(s["personalIncomeTax"] for s in j2_splits) == 440000
    assert sum(s["netIncome"] for s in j2_splits) == 3960000


def test_fifo_release_across_months_and_prior_year_overflow_to_jan():
    rows = [
        _row(_id="h2", period="202602", hold=300000, total=3700000, source_row=1),
        _row(_id="h3", period="202603", hold=200000, total=3800000, source_row=2),
        _row(_id="r5", period="202605", hold=0, release=700000, total=4700000, tax_rate=0.1, source_row=3),
    ]
    splits, ledger, stats = run_split_engine(rows, 2026, STD_DAYS)
    r5 = [s for s in splits if s["sourceFeeId"] == "r5"]
    assert len(r5) == 4  # main + Feb + Mar + Jan(overflow)
    assert sum(s["totalIncome"] for s in r5) == 4700000
    assert sum(s["personalIncomeTax"] for s in r5) == 470000
    assert sum(s["netIncome"] for s in r5) == 4230000

    by_period = {s["targetPeriod"]: s for s in r5}
    assert by_period["202605"]["totalIncome"] == 4000000
    assert by_period["202602"]["totalIncome"] == 300000
    assert by_period["202602"]["holdKpi"] == 0 and by_period["202602"]["releaseKpi"] == 0
    assert by_period["202602"]["splitType"] == SPLIT_TYPE_HOLD_RELEASE
    assert by_period["202603"]["totalIncome"] == 200000
    assert by_period["202601"]["totalIncome"] == 200000
    assert by_period["202601"]["splitType"] == SPLIT_TYPE_HOLD_RELEASE_PRIOR_YEAR


def test_release_priority_before_resign_split():
    rows = [
        _row(_id="h2", period="202602", hold=500000, total=3500000, source_row=1),
        _row(_id="r4", period="202604", days=27.0, contract=4000000, workday=4300000, release=500000, total=4800000, tax_rate=0.0, source_row=2),
    ]
    splits, ledger, stats = run_split_engine(rows, 2026, STD_DAYS)
    r4 = [s for s in splits if s["sourceFeeId"] == "r4"]
    assert len(r4) == 3  # resign current (4M) + resign next (300k) + hold release Feb (500k)
    assert sum(s["totalIncome"] for s in r4) == 4800000
    assert all(s["personalIncomeTax"] == 0 for s in r4)
    by_type = {s["splitType"]: s for s in r4}
    assert by_type[SPLIT_TYPE_HOLD_RELEASE]["targetPeriod"] == "202602"
    assert by_type[SPLIT_TYPE_HOLD_RELEASE]["totalIncome"] == 500000
    assert by_type[SPLIT_TYPE_RESIGN_CURRENT]["targetPeriod"] == "202604"
    assert by_type[SPLIT_TYPE_RESIGN_CURRENT]["totalIncome"] == 4000000
    assert by_type[SPLIT_TYPE_RESIGN_NEXT]["targetPeriod"] == "202605"
    assert by_type[SPLIT_TYPE_RESIGN_NEXT]["totalIncome"] == 300000


def test_prior_year_and_range_periods_normalize_to_jan():
    assert normalize_effective_period("202512", 2026) == ("202601", 2026, 1, True, False)
    assert normalize_effective_period("202512-202601", 2026) == ("202601", 2026, 1, True, True)
    assert normalize_effective_period("202509-202510", 2026) == ("202601", 2026, 1, True, True)
    assert normalize_effective_period("202604", 2026) == ("202604", 2026, 4, False, False)


def test_resign_split_with_hold_deducts_hold_from_contract_cap():
    # Case 1: totalIncome > contractFee with HOLD > 0 (e.g. contract=4M, hold=800k, total=4,136,170)
    # Row 1 (09/2026) = 4,000,000 - 800,000 = 3,200,000
    # Row 2 (10/2026) = 4,136,170 - 3,200,000 = 936,170
    # Later release of 800k in 11/2026 brings 09/2026 total back to 4,000,000 (not exceeding contractFee)
    rows = [
        _row(
            _id="s1",
            emp="43543",
            period="202609",
            days=29.0,
            contract=4000000,
            workday=4936170,
            hold=800000,
            total=4136170,
            source_row=1,
        ),
        _row(
            _id="s2",
            emp="43543",
            period="202611",
            days=20.0,
            contract=4000000,
            workday=4000000,
            release=800000,
            total=4800000,
            source_row=2,
        ),
    ]
    splits, ledger, _ = run_split_engine(rows, 2026, STD_DAYS)
    s1 = [s for s in splits if s["sourceFeeId"] == "s1"]
    assert len(s1) == 2
    assert s1[0]["splitType"] == SPLIT_TYPE_RESIGN_CURRENT
    assert s1[0]["targetPeriod"] == "202609"
    assert s1[0]["totalIncome"] == 3200000
    assert s1[1]["splitType"] == SPLIT_TYPE_RESIGN_NEXT
    assert s1[1]["targetPeriod"] == "202610"
    assert s1[1]["totalIncome"] == 936170
    assert sum(s["totalIncome"] for s in s1) == 4136170

    # Verify total 09/2026 income after 11/2026 release equals contractFee (4,000,000)
    sep_total = sum(s["totalIncome"] for s in splits if s["targetPeriod"] == "202609")
    assert sep_total == 4000000
    assert ledger[0]["status"] == "RELEASED"

    # Case 2: totalIncome < contractFee (3.6M < 4M) but > (contractFee - holdKpi) (3.6M > 3.2M)
    rows2 = [
        _row(
            _id="s3",
            emp="43544",
            period="202609",
            days=26.0,
            contract=4000000,
            workday=4400000,
            hold=800000,
            total=3600000,
            source_row=1,
        )
    ]
    splits2, _, _ = run_split_engine(rows2, 2026, STD_DAYS)
    assert len(splits2) == 2
    assert splits2[0]["targetPeriod"] == "202609"
    assert splits2[0]["totalIncome"] == 3200000
    assert splits2[1]["targetPeriod"] == "202610"
    assert splits2[1]["totalIncome"] == 400000


if __name__ == "__main__":
    test_jan_skips_hold_release_but_records_hold_and_splits_resign()
    test_fifo_release_across_months_and_prior_year_overflow_to_jan()
    test_release_priority_before_resign_split()
    test_prior_year_and_range_periods_normalize_to_jan()
    test_resign_split_with_hold_deducts_hold_from_contract_cap()
    print("ALL SPLITTER TESTS PASSED!")
