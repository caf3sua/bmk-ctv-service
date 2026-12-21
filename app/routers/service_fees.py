import math
import re
import uuid
from collections import defaultdict
from copy import copy
from datetime import date, datetime, timezone
from io import BytesIO
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import quote

from bson import ObjectId
from fastapi import APIRouter, Depends, File, Form, HTTPException, Query, UploadFile, status
from fastapi.responses import StreamingResponse
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from pymongo import UpdateOne

from app.core.activity_log import record_activity
from app.core.config import settings
from app.core.database import get_db
from app.core.logging import get_logger
from app.core.s3 import get_s3_client, upload_to_s3
from app.core.security import get_current_admin_user, get_current_user
from app.models.service_fee import (
    HoldTrackingResponse,
    HoldTrackingRow,
    MonthlyHoldReleaseCell,
    PaginatedServiceFeeResponse,
    ServiceFeeImportResponse,
    ServiceFeeSplitRunResponse,
    ServiceFeeStatsResponse,
    StandardWorkdaysResponse,
    StandardWorkdaysUpdate,
)
from app.services.service_fee_splitter import (
    normalize_effective_period,
    parse_period_yyyy_mm,
    run_split_engine,
)

logger = get_logger(__name__)

router = APIRouter(prefix="/api/service-fees", tags=["Service Fees"])

STANDARD_WORKDAYS_COLLECTION = "bmk_ctv_standard_workdays"
SERVICE_FEES_COLLECTION = "bmk_ctv_service_fees"
SERVICE_FEE_SPLITS_COLLECTION = "bmk_ctv_service_fee_splits"
SERVICE_FEE_HOLDS_COLLECTION = "bmk_ctv_service_fee_holds"
SERVICE_FEE_HISTORY_COLLECTION = "bmk_ctv_service_fee_history"

SERVICE_FEE_ACTION_LABELS = {
    "IMPORT": "Import Excel phí dịch vụ",
    "DELETE": "Xóa dữ liệu phí dịch vụ",
    "EXPORT": "Export Excel phí dịch vụ",
    "EXPORT_HOLD_TRACKING": "Export Theo dõi Hoàn & Hold",
    "UPDATE_STANDARD_WORKDAYS": "Cập nhật ngày công chuẩn",
    "IMPORT_STANDARD_WORKDAYS": "Import ngày công chuẩn",
    "SPLIT": "Chạy tách chi phí",
}

EXPORT_TEMPLATE_PATH = Path(__file__).resolve().parent.parent.parent / "templates" / "template_phi_dich_vu.xlsx"


def _now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _actor_name(user: dict) -> str:
    return user.get("name") or user.get("fullName") or user.get("username", "System")


def _store_import_file_to_s3(
    content: bytes,
    year: int,
    category: str,
    filename: str,
) -> Tuple[str, str, Optional[str]]:
    """Upload imported Excel bytes to S3/MinIO for audit trace. Returns (s3_key, s3_bucket, error)."""
    safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", filename or "import.xlsx")
    ts = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    s3_key = f"service-fees/{category}/{year}/{ts}_{uuid.uuid4().hex[:8]}_{safe_name}"
    s3_bucket = settings.S3_BUCKET
    try:
        upload_to_s3(content, s3_key)
        return s3_key, s3_bucket, None
    except Exception as e:
        logger.warning(f"Không thể lưu file import phí dịch vụ lên S3 ({s3_key}): {e}")
        return "", s3_bucket, str(e)


async def _record_service_fee_history(
    db,
    *,
    action: str,
    status_val: str,
    year: int,
    user: dict,
    message: str,
    warnings: Optional[List[str]] = None,
    error_detail: Optional[str] = None,
    details: Optional[Dict[str, Any]] = None,
    filename: Optional[str] = None,
    s3_key: Optional[str] = None,
    s3_bucket: Optional[str] = None,
) -> None:
    doc = {
        "action": action,
        "actionLabel": SERVICE_FEE_ACTION_LABELS.get(action, action),
        "status": status_val,
        "year": year,
        "message": message,
        "warnings": warnings or [],
        "errorDetail": error_detail,
        "details": details or {},
        "filename": filename or "",
        "s3Key": s3_key or "",
        "s3Bucket": s3_bucket or "",
        "actorName": _actor_name(user),
        "username": user.get("username", ""),
        "createdAt": _now(),
    }
    try:
        await db[SERVICE_FEE_HISTORY_COLLECTION].insert_one(doc)
    except Exception as e:
        logger.error(f"Lỗi ghi lịch sử thay đổi phí dịch vụ: {e}")


def _parse_str(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    if s.lower() in ("none", "null"):
        return ""
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


def _parse_emp_code(val: Any) -> Optional[str]:
    s = _parse_str(val)
    if not s or s == "-":
        return None
    return s


def _parse_float(val: Any) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = (
        str(val)
        .strip()
        .replace(",", "")
        .replace(" ", "")
        .replace("₫", "")
        .replace("VND", "")
        .replace("vnd", "")
    )
    if not s or s == "-":
        return 0.0
    try:
        return float(s)
    except (ValueError, TypeError):
        return 0.0


def _parse_date(val: Any) -> Optional[str]:
    if val is None:
        return None
    if isinstance(val, datetime):
        if val.year <= 1900:
            return None
        return val.strftime("%Y-%m-%d")
    if isinstance(val, date):
        if val.year <= 1900:
            return None
        return val.strftime("%Y-%m-%d")
    s = str(val).strip()
    if not s or s.lower() in ("-", "none", "null"):
        return None
    if " " in s:
        s = s.split(" ")[0].strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%m/%d/%Y"):
        try:
            dt = datetime.strptime(s, fmt)
            if dt.year <= 1900:
                return None
            return dt.strftime("%Y-%m-%d")
        except ValueError:
            pass
    return None


def _default_months() -> Dict[str, Optional[float]]:
    return {str(m): None for m in range(1, 13)}


def _serialize_doc(doc: dict) -> dict:
    out = {}
    for k, v in doc.items():
        if k == "_id":
            out["id"] = str(v)
        elif isinstance(v, ObjectId):
            out[k] = str(v)
        else:
            out[k] = v
    return out


async def _get_standard_workdays_map(db, year: int) -> Dict[str, Optional[float]]:
    doc = await db[STANDARD_WORKDAYS_COLLECTION].find_one({"year": year})
    months = _default_months()
    if doc and isinstance(doc.get("months"), dict):
        for m in range(1, 13):
            key = str(m)
            val = doc["months"].get(key)
            months[key] = float(val) if val is not None else None
    return months


async def _recompute_splits_and_holds(db, year: int) -> Optional[Dict[str, int]]:
    """Rebuild split results and FIFO hold ledger for a year from bmk_ctv_service_fees."""
    source_rows = await db[SERVICE_FEES_COLLECTION].find({"year": year}).to_list(length=None)
    if not source_rows:
        await db[SERVICE_FEE_SPLITS_COLLECTION].delete_many({"year": year})
        await db[SERVICE_FEE_HOLDS_COLLECTION].delete_many({"year": year})
        return None

    std_days = await _get_standard_workdays_map(db, year)
    split_rows, hold_ledger, stats = run_split_engine(source_rows, year, std_days)

    await db[SERVICE_FEE_SPLITS_COLLECTION].delete_many({"year": year})
    if split_rows:
        for i in range(0, len(split_rows), 1000):
            await db[SERVICE_FEE_SPLITS_COLLECTION].insert_many(split_rows[i : i + 1000])

    await db[SERVICE_FEE_HOLDS_COLLECTION].delete_many({"year": year})
    if hold_ledger:
        for i in range(0, len(hold_ledger), 1000):
            await db[SERVICE_FEE_HOLDS_COLLECTION].insert_many(hold_ledger[i : i + 1000])

    return stats


# ---------------------------------------------------------------------------
# Standard Workdays (All users view, Admin edit/import)
# ---------------------------------------------------------------------------


@router.get("/standard-workdays", response_model=StandardWorkdaysResponse)
async def get_standard_workdays(
    year: int = Query(..., ge=2000, le=2100),
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    doc = await db[STANDARD_WORKDAYS_COLLECTION].find_one({"year": year})
    months = _default_months()
    if doc and isinstance(doc.get("months"), dict):
        for m in range(1, 13):
            key = str(m)
            val = doc["months"].get(key)
            months[key] = float(val) if val is not None else None
    return StandardWorkdaysResponse(
        year=year,
        months=months,
        updatedAt=doc.get("updatedAt") if doc else None,
        updatedBy=doc.get("updatedBy") if doc else None,
    )


@router.put("/standard-workdays/{year}", response_model=StandardWorkdaysResponse)
async def update_standard_workdays(
    year: int,
    payload: StandardWorkdaysUpdate,
    db=Depends(get_db),
    current_user: dict = Depends(get_current_admin_user),
):
    if year < 2000 or year > 2100:
        raise HTTPException(status_code=400, detail="Năm không hợp lệ")

    months = _default_months()
    for m in range(1, 13):
        key = str(m)
        val = payload.months.get(key)
        if val is None or val == "":
            months[key] = None
        else:
            fval = float(val)
            if fval <= 0 or fval > 31:
                err_msg = f"Ngày công chuẩn tháng {m} phải nằm trong khoảng (0, 31]"
                await _record_service_fee_history(
                    db,
                    action="UPDATE_STANDARD_WORKDAYS",
                    status_val="fail",
                    year=year,
                    user=current_user,
                    message=err_msg,
                    error_detail=err_msg,
                )
                raise HTTPException(
                    status_code=400,
                    detail=err_msg,
                )
            months[key] = round(fval, 2)

    now_iso = _now()
    actor = _actor_name(current_user)
    await db[STANDARD_WORKDAYS_COLLECTION].update_one(
        {"year": year},
        {"$set": {"year": year, "months": months, "updatedAt": now_iso, "updatedBy": actor}},
        upsert=True,
    )
    await _recompute_splits_and_holds(db, year)
    await _record_service_fee_history(
        db,
        action="UPDATE_STANDARD_WORKDAYS",
        status_val="success",
        year=year,
        user=current_user,
        message=f"Cập nhật ngày công chuẩn năm {year}",
        details={"months": months},
    )
    await record_activity(
        db,
        action="UPDATE_STANDARD_WORKDAYS",
        result="success",
        full_name=actor,
        username=current_user.get("username", ""),
        message=f"Cập nhật ngày công chuẩn năm {year}",
    )
    return StandardWorkdaysResponse(year=year, months=months, updatedAt=now_iso, updatedBy=actor)


@router.post("/standard-workdays/import", response_model=StandardWorkdaysResponse)
async def import_standard_workdays(
    year: int = Form(...),
    file: UploadFile = File(...),
    db=Depends(get_db),
    current_user: dict = Depends(get_current_admin_user),
):
    if not file.filename or not file.filename.lower().endswith((".xlsx", ".xlsm")):
        err_msg = "Chỉ hỗ trợ file Excel (.xlsx)"
        await _record_service_fee_history(
            db,
            action="IMPORT_STANDARD_WORKDAYS",
            status_val="fail",
            year=year,
            user=current_user,
            message=err_msg,
            error_detail=err_msg,
            filename=file.filename,
        )
        raise HTTPException(status_code=400, detail=err_msg)

    content = await file.read()
    s3_key, s3_bucket, s3_err = _store_import_file_to_s3(
        content, year, "standard-workdays", file.filename
    )
    try:
        wb = load_workbook(BytesIO(content), data_only=True, read_only=True)
    except Exception as e:
        err_msg = f"Không đọc được file Excel: {e}"
        await _record_service_fee_history(
            db,
            action="IMPORT_STANDARD_WORKDAYS",
            status_val="fail",
            year=year,
            user=current_user,
            message=err_msg,
            error_detail=str(e),
            details={"s3Error": s3_err} if s3_err else {},
            filename=file.filename,
            s3_key=s3_key,
            s3_bucket=s3_bucket,
        )
        raise HTTPException(status_code=400, detail=err_msg)

    ws = wb.active
    months = _default_months()
    for row in ws.iter_rows(values_only=True):
        if not row:
            continue
        # Search for "Tháng X" in any of the first 3 columns
        for col_idx in range(min(3, len(row))):
            cell_val = row[col_idx]
            if isinstance(cell_val, str):
                match = re.search(r"th[aá]ng\s*(\d{1,2})", cell_val.strip(), re.IGNORECASE)
                if match:
                    m = int(match.group(1))
                    if 1 <= m <= 12 and col_idx + 1 < len(row):
                        num_val = row[col_idx + 1]
                        if isinstance(num_val, (int, float)) and num_val > 0:
                            months[str(m)] = round(float(num_val), 2)
                    break
    wb.close()

    now_iso = _now()
    actor = _actor_name(current_user)
    await db[STANDARD_WORKDAYS_COLLECTION].update_one(
        {"year": year},
        {"$set": {"year": year, "months": months, "updatedAt": now_iso, "updatedBy": actor}},
        upsert=True,
    )
    await _recompute_splits_and_holds(db, year)
    await _record_service_fee_history(
        db,
        action="IMPORT_STANDARD_WORKDAYS",
        status_val="success",
        year=year,
        user=current_user,
        message=f"Import ngày công chuẩn năm {year} từ file {file.filename}",
        warnings=[f"Lưu file S3 thất bại: {s3_err}"] if s3_err else [],
        details={"months": months},
        filename=file.filename,
        s3_key=s3_key,
        s3_bucket=s3_bucket,
    )
    await record_activity(
        db,
        action="IMPORT_STANDARD_WORKDAYS",
        result="success",
        full_name=actor,
        username=current_user.get("username", ""),
        message=f"Import ngày công chuẩn năm {year} từ file {file.filename}",
    )
    return StandardWorkdaysResponse(year=year, months=months, updatedAt=now_iso, updatedBy=actor)


# ---------------------------------------------------------------------------
# Import / List / Stats / Split / Export
# ---------------------------------------------------------------------------


@router.post("/import", response_model=ServiceFeeImportResponse)
async def import_service_fees(
    year: int = Form(...),
    file: UploadFile = File(...),
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    if not file.filename or not file.filename.lower().endswith((".xlsx", ".xlsm")):
        err_msg = "Chỉ hỗ trợ file Excel (.xlsx)"
        await _record_service_fee_history(
            db,
            action="IMPORT",
            status_val="fail",
            year=year,
            user=current_user,
            message=err_msg,
            error_detail=err_msg,
            filename=file.filename,
        )
        raise HTTPException(status_code=400, detail=err_msg)

    content = await file.read()
    s3_key, s3_bucket, s3_err = _store_import_file_to_s3(
        content, year, "imports", file.filename
    )
    try:
        wb = load_workbook(BytesIO(content), data_only=True, read_only=True)
    except Exception as e:
        err_msg = f"Không đọc được file Excel: {e}"
        await _record_service_fee_history(
            db,
            action="IMPORT",
            status_val="fail",
            year=year,
            user=current_user,
            message=err_msg,
            error_detail=str(e),
            details={"s3Error": s3_err} if s3_err else {},
            filename=file.filename,
            s3_key=s3_key,
            s3_bucket=s3_bucket,
        )
        raise HTTPException(status_code=400, detail=err_msg)

    ws = wb["TH"] if "TH" in wb.sheetnames else wb.active
    now_iso = _now()
    actor = _actor_name(current_user)

    total_rows = 0
    skipped_count = 0
    prior_year_count = 0
    range_period_count = 0
    seen_keys = set()
    duplicate_in_file = 0
    periods_affected = set()
    warnings: List[str] = []
    ops: List[UpdateOne] = []

    for row_idx, row in enumerate(ws.iter_rows(min_row=11, values_only=True), start=11):
        if not row or len(row) < 27:
            continue
        emp_code = _parse_emp_code(row[1])
        full_name = _parse_str(row[2])
        if not emp_code and not full_name:
            continue
        if not emp_code:
            skipped_count += 1
            if len(warnings) < 20:
                warnings.append(f"Dòng {row_idx}: Thiếu MNV ({full_name})")
            continue

        total_rows += 1
        raw_period = _parse_str(row[26]) or f"{year}01"
        payment_date = _parse_date(row[27]) if len(row) > 27 else None
        eff_period, eff_year, eff_month, is_prior, is_range = normalize_effective_period(
            raw_period, year
        )
        if is_prior:
            prior_year_count += 1
        if is_range:
            range_period_count += 1

        key = (year, emp_code, payment_date)
        if key in seen_keys:
            duplicate_in_file += 1
            if len(warnings) < 20:
                warnings.append(
                    f"Dòng {row_idx}: Trùng (MNV={emp_code}, Ngày BMK TT={payment_date or 'trống'}) trong file — sẽ ghi đè bản ghi trước"
                )
        seen_keys.add(key)
        periods_affected.add(raw_period)

        contract_fee = _parse_float(row[8])
        workday_fee = _parse_float(row[9])
        hold_kpi = _parse_float(row[10])
        release_kpi = _parse_float(row[11])
        taxable_adj = _parse_float(row[12])
        total_income_raw = row[13]
        personal_ins = _parse_float(row[14])
        company_ins = _parse_float(row[15])
        taxable_income = _parse_float(row[16])
        personal_tax = _parse_float(row[17])
        after_tax_adj = _parse_float(row[18])
        net_income = _parse_float(row[19])
        total_income = (
            _parse_float(total_income_raw)
            if total_income_raw is not None
            else (personal_ins + taxable_income)
        )
        check_diff = round(contract_fee - total_income)
        raw_class = _parse_str(row[30]) if len(row) > 30 else ""

        doc = {
            "year": year,
            "employeeCode": emp_code,
            "fullName": full_name,
            "taxCode": _parse_str(row[3]),
            "bankAccountName": _parse_str(row[4]),
            "bankAccountNumber": _parse_str(row[5]),
            "bankName": _parse_str(row[6]),
            "actualWorkdays": _parse_float(row[7]),
            "contractFee": contract_fee,
            "workdayFee": workday_fee,
            "holdKpi": hold_kpi,
            "releaseKpi": release_kpi,
            "taxableAdjustment": taxable_adj,
            "totalIncome": total_income,
            "personalInsurance": personal_ins,
            "companyInsurance": company_ins,
            "taxableIncome": taxable_income,
            "personalIncomeTax": personal_tax,
            "afterTaxAdjustment": after_tax_adj,
            "netIncome": net_income,
            "workLocation": _parse_str(row[20]),
            "note": _parse_str(row[21]),
            "coldHoldInfo": _parse_str(row[22]),
            "onboardDate": _parse_date(row[23]),
            "offboardDate": _parse_date(row[24]),
            "email": _parse_str(row[25]),
            "payrollPeriod": raw_period,
            "rawPeriod": raw_period,
            "effectivePeriod": eff_period,
            "periodYear": eff_year,
            "periodMonth": eff_month,
            "paymentDate": payment_date,
            "paymentContent": _parse_str(row[28]) if len(row) > 28 else "",
            "checkDiff": check_diff,
            "rawClassification": raw_class,
            "isPriorYearCarryover": is_prior,
            "isRangePeriod": is_range,
            "sourceRow": row_idx,
            "updatedAt": now_iso,
            "updatedBy": actor,
        }

        ops.append(
            UpdateOne(
                {"year": year, "employeeCode": emp_code, "paymentDate": payment_date},
                {"$set": doc, "$setOnInsert": {"createdAt": now_iso, "createdBy": actor}},
                upsert=True,
            )
        )

    wb.close()

    inserted = 0
    updated = 0
    if ops:
        for i in range(0, len(ops), 1000):
            res = await db[SERVICE_FEES_COLLECTION].bulk_write(ops[i : i + 1000], ordered=False)
            inserted += res.upserted_count
            updated += res.matched_count

    # Automatically rebuild FIFO Hold/Release ledger & split results after import
    split_stats = await _recompute_splits_and_holds(db, year)

    sync_note = (
        f", đã tự động cập nhật Theo dõi Hoàn & Hold ({split_stats['holdRecordsCount']} bản ghi HOLD, "
        f"{split_stats['totalSplitRows']} dòng sau tách)"
        if split_stats
        else ""
    )

    all_warnings = list(warnings)
    if s3_err:
        all_warnings.append(f"Lưu file S3 thất bại: {s3_err}")

    await _record_service_fee_history(
        db,
        action="IMPORT",
        status_val="success",
        year=year,
        user=current_user,
        message=f"Đã import {total_rows} dòng (thêm mới {inserted}, ghi đè {updated}){sync_note}.",
        warnings=all_warnings,
        details={
            "totalRows": total_rows,
            "insertedCount": inserted,
            "updatedCount": updated,
            "skippedCount": skipped_count,
            "duplicateInFileCount": duplicate_in_file,
            "priorYearCount": prior_year_count,
            "rangePeriodCount": range_period_count,
            "periodsAffected": sorted(periods_affected),
        },
        filename=file.filename,
        s3_key=s3_key,
        s3_bucket=s3_bucket,
    )

    await record_activity(
        db,
        action="IMPORT_SERVICE_FEES",
        result="success",
        full_name=actor,
        username=current_user.get("username", ""),
        message=(
            f"Import phí dịch vụ CTV năm {year} ({file.filename}): "
            f"{total_rows} dòng (thêm mới {inserted}, ghi đè {updated}, trùng trong file {duplicate_in_file}){sync_note}"
        ),
    )

    return ServiceFeeImportResponse(
        success=True,
        year=year,
        totalRows=total_rows,
        insertedCount=inserted,
        updatedCount=updated,
        skippedCount=skipped_count,
        duplicateInFileCount=duplicate_in_file,
        priorYearCount=prior_year_count,
        rangePeriodCount=range_period_count,
        periodsAffected=sorted(periods_affected),
        warnings=warnings,
        message=f"Đã import {total_rows} dòng (thêm mới {inserted}, ghi đè {updated}){sync_note}.",
    )


@router.get("/stats", response_model=ServiceFeeStatsResponse)
async def get_service_fee_stats(
    year: int = Query(..., ge=2000, le=2100),
    period: Optional[str] = Query(None),
    paymentDate: Optional[str] = Query(None),
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    query: Dict[str, Any] = {"year": year}
    if period:
        query["$or"] = [{"payrollPeriod": period}, {"effectivePeriod": period}]
    if paymentDate:
        query["paymentDate"] = paymentDate.strip()

    pipeline = [
        {"$match": query},
        {
            "$group": {
                "_id": None,
                "totalRows": {"$sum": 1},
                "emps": {"$addToSet": "$employeeCode"},
                "totalContractFee": {"$sum": "$contractFee"},
                "totalWorkdayFee": {"$sum": "$workdayFee"},
                "totalHoldKpi": {"$sum": "$holdKpi"},
                "totalReleaseKpi": {"$sum": "$releaseKpi"},
                "totalIncome": {"$sum": "$totalIncome"},
                "totalTaxableIncome": {"$sum": "$taxableIncome"},
                "totalPersonalIncomeTax": {"$sum": "$personalIncomeTax"},
                "totalNetIncome": {"$sum": "$netIncome"},
                "bothHoldAndReleaseCount": {
                    "$sum": {
                        "$cond": [
                            {"$and": [{"$gt": ["$holdKpi", 0]}, {"$gt": ["$releaseKpi", 0]}]},
                            1,
                            0,
                        ]
                    }
                },
            }
        },
    ]
    agg = await db[SERVICE_FEES_COLLECTION].aggregate(pipeline).to_list(length=1)
    s = agg[0] if agg else {}

    split_query: Dict[str, Any] = {"year": year}
    if period:
        split_query["targetPeriod"] = period
    if paymentDate:
        split_query["paymentDate"] = paymentDate.strip()
    split_total = await db[SERVICE_FEE_SPLITS_COLLECTION].count_documents(split_query)
    release_split_count = await db[SERVICE_FEE_SPLITS_COLLECTION].count_documents(
        {
            **split_query,
            "splitType": {"$in": ["HOLD_RELEASE", "HOLD_RELEASE_PRIOR_YEAR"]},
        }
    )
    resign_split_count = await db[SERVICE_FEE_SPLITS_COLLECTION].count_documents(
        {**split_query, "splitType": "RESIGN_NEXT"}
    )

    return ServiceFeeStatsResponse(
        year=year,
        totalRows=s.get("totalRows", 0),
        totalCollaborators=len(s.get("emps", [])),
        totalContractFee=round(s.get("totalContractFee", 0.0)),
        totalWorkdayFee=round(s.get("totalWorkdayFee", 0.0)),
        totalHoldKpi=round(s.get("totalHoldKpi", 0.0)),
        totalReleaseKpi=round(s.get("totalReleaseKpi", 0.0)),
        totalIncome=round(s.get("totalIncome", 0.0)),
        totalTaxableIncome=round(s.get("totalTaxableIncome", 0.0)),
        totalPersonalIncomeTax=round(s.get("totalPersonalIncomeTax", 0.0)),
        totalNetIncome=round(s.get("totalNetIncome", 0.0)),
        totalSplitRows=split_total,
        releaseSplitRows=release_split_count,
        resignSplitRows=resign_split_count,
        bothHoldAndReleaseCount=s.get("bothHoldAndReleaseCount", 0),
    )


@router.post("/split", response_model=ServiceFeeSplitRunResponse)
async def run_service_fee_split(
    year: int = Query(..., ge=2000, le=2100),
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    stats = await _recompute_splits_and_holds(db, year)
    if stats is None:
        raise HTTPException(
            status_code=400,
            detail=f"Chưa có dữ liệu phí dịch vụ cho năm {year}. Vui lòng import Excel trước.",
        )

    actor = _actor_name(current_user)
    await _record_service_fee_history(
        db,
        action="SPLIT",
        status_val="success",
        year=year,
        user=current_user,
        message=(
            f"Tách chi phí năm {year}: {stats['totalSourceRows']} dòng gốc → "
            f"{stats['totalSplitRows']} dòng sau tách."
        ),
        details=stats,
    )
    await record_activity(
        db,
        action="RUN_SERVICE_FEE_SPLIT",
        result="success",
        full_name=actor,
        username=current_user.get("username", ""),
        message=(
            f"Chạy tách chi phí năm {year}: {stats['totalSourceRows']} dòng gốc → "
            f"{stats['totalSplitRows']} dòng tách ({stats['releaseSplitRows']} hoàn KPI, "
            f"{stats['resignSplitRows']} nghỉ việc)"
        ),
    )

    return ServiceFeeSplitRunResponse(
        success=True,
        year=year,
        totalSourceRows=stats["totalSourceRows"],
        totalSplitRows=stats["totalSplitRows"],
        holdRecordsCount=stats["holdRecordsCount"],
        releaseSplitRows=stats["releaseSplitRows"],
        resignSplitRows=stats["resignSplitRows"],
        janSkippedHoldCount=stats["janSkippedHoldCount"],
        priorYearReleasedToJanCount=stats["priorYearReleasedToJanCount"],
        message=(
            f"Tách chi phí thành công: {stats['totalSourceRows']} dòng gốc → "
            f"{stats['totalSplitRows']} dòng sau tách."
        ),
    )


@router.delete("")
async def delete_service_fees_by_year(
    year: int = Query(..., ge=2000, le=2100),
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    del_fees = await db[SERVICE_FEES_COLLECTION].delete_many({"year": year})
    del_splits = await db[SERVICE_FEE_SPLITS_COLLECTION].delete_many({"year": year})
    del_holds = await db[SERVICE_FEE_HOLDS_COLLECTION].delete_many({"year": year})

    actor = _actor_name(current_user)
    await _record_service_fee_history(
        db,
        action="DELETE",
        status_val="success",
        year=year,
        user=current_user,
        message=(
            f"Đã xóa dữ liệu năm {year}: {del_fees.deleted_count} dòng gốc, "
            f"{del_splits.deleted_count} dòng tách, {del_holds.deleted_count} bản ghi HOLD."
        ),
        details={
            "deletedFees": del_fees.deleted_count,
            "deletedSplits": del_splits.deleted_count,
            "deletedHolds": del_holds.deleted_count,
        },
    )
    await record_activity(
        db,
        action="DELETE_SERVICE_FEES",
        result="success",
        full_name=actor,
        username=current_user.get("username", ""),
        message=(
            f"Xóa dữ liệu phí dịch vụ CTV năm {year}: "
            f"{del_fees.deleted_count} dòng gốc, {del_splits.deleted_count} dòng tách, "
            f"{del_holds.deleted_count} bản ghi HOLD"
        ),
    )

    return {
        "success": True,
        "year": year,
        "deletedFees": del_fees.deleted_count,
        "deletedSplits": del_splits.deleted_count,
        "deletedHolds": del_holds.deleted_count,
        "message": (
            f"Đã xóa dữ liệu năm {year}: {del_fees.deleted_count} dòng gốc, "
            f"{del_splits.deleted_count} dòng tách."
        ),
    }


@router.get("/splits", response_model=PaginatedServiceFeeResponse)
async def list_service_fee_splits(
    year: int = Query(..., ge=2000, le=2100),
    targetPeriod: Optional[str] = Query(None),
    originalPeriod: Optional[str] = Query(None),
    splitType: Optional[str] = Query(None),
    onlySplit: bool = Query(False),
    paymentDate: Optional[str] = Query(None),
    search: Optional[str] = Query(None),
    page: int = Query(1, ge=1),
    pageSize: int = Query(20, ge=1, le=200),
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    query: Dict[str, Any] = {"year": year}
    if targetPeriod:
        query["targetPeriod"] = targetPeriod
    if originalPeriod:
        query["originalPeriod"] = originalPeriod
    if splitType:
        query["splitType"] = splitType
    if onlySplit:
        query["isSplit"] = True
    if paymentDate:
        query["paymentDate"] = paymentDate.strip()
    if search:
        s = search.strip()
        query["$or"] = [
            {"employeeCode": {"$regex": re.escape(s), "$options": "i"}},
            {"fullName": {"$regex": re.escape(s), "$options": "i"}},
            {"taxCode": {"$regex": re.escape(s), "$options": "i"}},
        ]

    total = await db[SERVICE_FEE_SPLITS_COLLECTION].count_documents(query)
    total_pages = max(1, math.ceil(total / pageSize))
    skip = (page - 1) * pageSize
    cursor = (
        db[SERVICE_FEE_SPLITS_COLLECTION]
        .find(query)
        .sort([("employeeCode", 1), ("paymentDate", -1), ("targetPeriod", 1), ("splitIndex", 1)])
        .skip(skip)
        .limit(pageSize)
    )
    items = [_serialize_doc(d) async for d in cursor]
    return PaginatedServiceFeeResponse(
        items=items, total=total, page=page, pageSize=pageSize, totalPages=total_pages
    )


@router.get("/export")
async def export_service_fees(
    year: int = Query(..., ge=2000, le=2100),
    period: Optional[str] = Query(None),
    paymentDate: Optional[str] = Query(None),
    mode: str = Query("split", pattern="^(split|raw)$"),
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    if not EXPORT_TEMPLATE_PATH.exists():
        raise HTTPException(
            status_code=500,
            detail=f"Không tìm thấy file template export: {EXPORT_TEMPLATE_PATH.name}",
        )

    wb = load_workbook(EXPORT_TEMPLATE_PATH)
    ws = wb["TH"] if "TH" in wb.sheetnames else wb.active

    highlight_release = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
    highlight_resign = PatternFill(start_color="D1ECF1", end_color="D1ECF1", fill_type="solid")
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    if mode == "split":
        query: Dict[str, Any] = {"year": year}
        if period:
            query["targetPeriod"] = period
        if paymentDate:
            query["paymentDate"] = paymentDate.strip()
        rows = (
            await db[SERVICE_FEE_SPLITS_COLLECTION]
            .find(query)
            .sort([("employeeCode", 1), ("paymentDate", -1), ("targetPeriod", 1), ("splitIndex", 1)])
            .to_list(length=None)
        )
    else:
        query = {"year": year}
        if period:
            query["$or"] = [{"payrollPeriod": period}, {"effectivePeriod": period}]
        if paymentDate:
            query["paymentDate"] = paymentDate.strip()
        rows = (
            await db[SERVICE_FEES_COLLECTION]
            .find(query)
            .sort([("effectivePeriod", 1), ("employeeCode", 1)])
            .to_list(length=None)
        )

    # Update report title year in cell A6 (e.g. "NĂM …" -> "NĂM 2026")
    title_val = ws.cell(row=6, column=1).value
    if isinstance(title_val, str) and "…" in title_val:
        ws.cell(row=6, column=1).value = title_val.replace("…", str(year))
    elif isinstance(title_val, str) and "..." in title_val:
        ws.cell(row=6, column=1).value = title_val.replace("...", str(year))

    # Add extra column headers AD..AG matching template header row 9 style
    ref_hdr = ws.cell(row=9, column=29)  # AC9
    extra_headers = [
        (30, "Check", 14),
        (31, "PHÂN LOẠI GỐC", 16),
        (32, "TRẠNG THÁI TÁCH (AF)", 28),
        (33, "KỲ LƯƠNG GỐC", 14),
    ]
    for col_idx, label, width in extra_headers:
        c = ws.cell(row=9, column=col_idx, value=label)
        if ref_hdr.has_style:
            c.font = copy(ref_hdr.font)
            c.fill = copy(ref_hdr.fill)
            c.alignment = copy(ref_hdr.alignment)
            c.border = copy(ref_hdr.border)
        ws.column_dimensions[c.column_letter].width = width

    # Start filling data from row 11
    start_row = 11
    money_cols = {9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 30}
    total_cols = 33
    for idx, r in enumerate(rows, start=1):
        row_num = start_row + idx - 1
        target_p = r.get("targetPeriod") if mode == "split" else r.get("payrollPeriod", "")
        orig_p = r.get("originalPeriod") if mode == "split" else r.get("rawPeriod", "")
        split_label = r.get("splitLabel", "Dòng gốc") if mode == "split" else "Dữ liệu gốc"
        vals = [
            idx, r.get("employeeCode", ""), r.get("fullName", ""), r.get("taxCode", ""),
            r.get("bankAccountName", ""), r.get("bankAccountNumber", ""), r.get("bankName", ""),
            r.get("actualWorkdays", 0), r.get("contractFee", 0), r.get("workdayFee", 0),
            r.get("holdKpi", 0), r.get("releaseKpi", 0), r.get("taxableAdjustment", 0),
            r.get("totalIncome", 0), r.get("personalInsurance", 0), r.get("companyInsurance", 0),
            r.get("taxableIncome", 0), r.get("personalIncomeTax", 0), r.get("afterTaxAdjustment", 0),
            r.get("netIncome", 0), r.get("workLocation", ""), r.get("note", ""),
            r.get("coldHoldInfo", ""), r.get("onboardDate") or "", r.get("offboardDate") or "",
            r.get("email", ""), target_p, r.get("paymentDate") or "", r.get("paymentContent", ""),
            r.get("checkDiff", 0), r.get("rawClassification", ""), split_label, orig_p,
        ]
        stype = r.get("splitType", "")
        row_fill = None
        if stype in ("HOLD_RELEASE", "HOLD_RELEASE_PRIOR_YEAR"):
            row_fill = highlight_release
        elif stype in ("RESIGN_CURRENT", "RESIGN_NEXT"):
            row_fill = highlight_resign
        for col_idx in range(1, total_cols + 1):
            c = ws.cell(row=row_num, column=col_idx, value=vals[col_idx - 1])
            c.border = border
            if col_idx in money_cols:
                c.number_format = "#,##0"
            if row_fill:
                c.fill = row_fill

    # Update SUBTOTAL ranges in rows 7 & 10 to cover all exported rows
    end_row = max(start_row, start_row + len(rows) - 1)
    for col_letter in ("J", "K", "L", "M", "Q", "R", "S", "T"):
        ws[f"{col_letter}7"] = f"=SUBTOTAL(9,{col_letter}{start_row}:{col_letter}{end_row})"
    for col_letter in ("J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T"):
        ws[f"{col_letter}10"] = f"=SUBTOTAL(9,{col_letter}{start_row}:{col_letter}{end_row})"
    ws["N8"] = "=O10+Q10"
    ws["Q8"] = "=Q7-R7+S7"

    ws.freeze_panes = "D11"
    ws.auto_filter.ref = f"A9:AG{max(10, end_row)}"

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"phi_dich_vu_ctv_{year}_{mode}{'_' + period if period else ''}.xlsx"
    await _record_service_fee_history(
        db,
        action="EXPORT",
        status_val="success",
        year=year,
        user=current_user,
        message=(
            f"Export Excel ({'sau tách' if mode == 'split' else 'dữ liệu gốc'}) năm {year}: "
            f"{len(rows)} dòng."
        ),
        details={
            "mode": mode,
            "period": period or "",
            "paymentDate": paymentDate or "",
            "rowCount": len(rows),
        },
        filename=filename,
    )
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}"},
    )


# ---------------------------------------------------------------------------
# Hold & Release Tracking (12 months matrix + FIFO detail)
# ---------------------------------------------------------------------------


async def _build_hold_tracking_rows(
    db,
    year: int,
    search: Optional[str] = None,
    only_with_activity: bool = False,
    status_filter: Optional[str] = None,
) -> tuple[List[HoldTrackingRow], Dict[str, float]]:
    query: Dict[str, Any] = {"year": year}
    if search:
        s = search.strip()
        query["$or"] = [
            {"employeeCode": {"$regex": re.escape(s), "$options": "i"}},
            {"fullName": {"$regex": re.escape(s), "$options": "i"}},
            {"taxCode": {"$regex": re.escape(s), "$options": "i"}},
        ]

    docs = await db[SERVICE_FEES_COLLECTION].find(query).to_list(length=None)
    emp_map: Dict[str, Dict[str, Any]] = {}
    for d in docs:
        emp = d.get("employeeCode", "")
        if emp not in emp_map:
            emp_map[emp] = {
                "employeeCode": emp,
                "fullName": d.get("fullName", ""),
                "taxCode": d.get("taxCode", ""),
                "contractFee": float(d.get("contractFee", 0.0) or 0.0),
                "months": {str(m): {"hold": 0.0, "release": 0.0} for m in range(1, 13)},
                "totalHold": 0.0,
                "totalRelease": 0.0,
                "note": "",
            }
        entry = emp_map[emp]
        if d.get("fullName"):
            entry["fullName"] = d["fullName"]
        if d.get("taxCode"):
            entry["taxCode"] = d["taxCode"]
        cf = float(d.get("contractFee", 0.0) or 0.0)
        if cf > entry["contractFee"]:
            entry["contractFee"] = cf

        eff = d.get("effectivePeriod") or d.get("payrollPeriod") or ""
        _, m = parse_period_yyyy_mm(eff)
        if 1 <= m <= 12:
            h = float(d.get("holdKpi", 0.0) or 0.0)
            rel = float(d.get("releaseKpi", 0.0) or 0.0)
            entry["months"][str(m)]["hold"] += h
            entry["months"][str(m)]["release"] += rel
            entry["totalHold"] += h
            entry["totalRelease"] += rel

    rows: List[HoldTrackingRow] = []
    sum_hold = 0.0
    sum_release = 0.0
    sum_remaining = 0.0

    for emp in sorted(emp_map.keys()):
        e = emp_map[emp]
        th = round(e["totalHold"])
        tr = round(e["totalRelease"])
        rem = th - tr
        has_activity = th != 0 or tr != 0
        if only_with_activity and not has_activity:
            continue

        if not has_activity:
            st = "NONE"
        elif rem == 0:
            st = "RELEASED"
        elif rem < 0:
            st = "OVER_RELEASED"
        elif tr > 0:
            st = "PARTIAL"
        else:
            st = "OPEN"

        if status_filter and st != status_filter:
            continue

        note = "Hoàn vượt (có hoàn từ năm trước)" if st == "OVER_RELEASED" else ""
        sum_hold += th
        sum_release += tr
        sum_remaining += rem
        rows.append(
            HoldTrackingRow(
                stt=len(rows) + 1,
                employeeCode=e["employeeCode"],
                fullName=e["fullName"],
                taxCode=e["taxCode"],
                contractFee=round(e["contractFee"]),
                months={
                    k: MonthlyHoldReleaseCell(hold=round(v["hold"]), release=round(v["release"]))
                    for k, v in e["months"].items()
                },
                totalHold=th,
                totalRelease=tr,
                remaining=rem,
                status=st,
                note=note,
            )
        )

    summary = {
        "totalHold": round(sum_hold),
        "totalRelease": round(sum_release),
        "totalRemaining": round(sum_remaining),
    }
    return rows, summary


@router.get("/hold-tracking", response_model=HoldTrackingResponse)
async def get_hold_tracking(
    year: int = Query(..., ge=2000, le=2100),
    search: Optional[str] = Query(None),
    onlyWithActivity: bool = Query(True),
    status: Optional[str] = Query(None),
    page: int = Query(1, ge=1),
    pageSize: int = Query(20, ge=1, le=200),
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    rows, summary = await _build_hold_tracking_rows(
        db, year, search=search, only_with_activity=onlyWithActivity, status_filter=status
    )
    total = len(rows)
    total_pages = max(1, math.ceil(total / pageSize))
    start = (page - 1) * pageSize
    paged = rows[start : start + pageSize]
    return HoldTrackingResponse(
        year=year,
        items=paged,
        total=total,
        page=page,
        pageSize=pageSize,
        totalPages=total_pages,
        summary=summary,
    )


@router.get("/hold-tracking/export")
async def export_hold_tracking(
    year: int = Query(..., ge=2000, le=2100),
    onlyWithActivity: bool = Query(True),
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    rows, _ = await _build_hold_tracking_rows(db, year, only_with_activity=onlyWithActivity)
    wb = Workbook()
    ws = wb.active
    ws.title = f"Theo doi HOLD HOAN {year}"

    fill_base = PatternFill(start_color="F6C6AD", end_color="F6C6AD", fill_type="solid")
    fill_hold = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    fill_rel = PatternFill(start_color="83CBEB", end_color="83CBEB", fill_type="solid")
    fill_sum = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Row 1: merged month headers
    for m in range(1, 13):
        c1 = 6 + (m - 1) * 2
        ws.merge_cells(start_row=1, start_column=c1, end_row=1, end_column=c1 + 1)
        cell = ws.cell(row=1, column=c1, value=f"Tháng {m}")
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=1, start_column=30, end_row=1, end_column=33)
    s_hdr = ws.cell(row=1, column=30, value=f"TỔNG HỢP CẢ NĂM {year} & CHÚ Ý")
    s_hdr.font = Font(bold=True)
    s_hdr.fill = fill_sum
    s_hdr.alignment = Alignment(horizontal="center", vertical="center")

    # Row 2: sub-headers
    base_headers = ["STT", "MNV", "HỌ VÀ TÊN", "MÃ SỐ THUẾ", "PHÍ DỊCH VỤ THEO HĐ"]
    for i, h in enumerate(base_headers, start=1):
        c = ws.cell(row=2, column=i, value=h)
        c.fill = fill_base
        c.font = Font(bold=True)
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center")

    for m in range(1, 13):
        ch = ws.cell(row=2, column=6 + (m - 1) * 2, value="HOLD KPIs")
        cr = ws.cell(row=2, column=7 + (m - 1) * 2, value="HOÀN KPIs")
        ch.fill = fill_hold
        cr.fill = fill_rel
        ch.font = Font(bold=True)
        cr.font = Font(bold=True)
        ch.border = border
        cr.border = border

    sum_headers = ["Tổng HOLD KPIs", "Tổng HOÀN KPIs", "Còn lại (HOLD - HOÀN)", "CHÚ Ý"]
    for i, h in enumerate(sum_headers, start=30):
        c = ws.cell(row=2, column=i, value=h)
        c.fill = fill_sum
        c.font = Font(bold=True)
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, row in enumerate(rows, start=3):
        vals = [row.stt, row.employeeCode, row.fullName, row.taxCode, row.contractFee]
        for m in range(1, 13):
            cell_data = row.months[str(m)]
            vals.extend([cell_data.hold, cell_data.release])
        vals.extend([row.totalHold, row.totalRelease, row.remaining, row.note])
        for c_idx, v in enumerate(vals, start=1):
            c = ws.cell(row=r_idx, column=c_idx, value=v)
            c.border = border
            if 5 <= c_idx <= 32:
                c.number_format = "#,##0"

    ws.freeze_panes = "F3"
    ws.auto_filter.ref = f"A2:AG{max(2, len(rows) + 2)}"

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"theo_doi_hold_hoan_ctv_{year}.xlsx"
    await _record_service_fee_history(
        db,
        action="EXPORT_HOLD_TRACKING",
        status_val="success",
        year=year,
        user=current_user,
        message=f"Export Theo dõi Hoàn & Hold năm {year}: {len(rows)} CTV.",
        details={"onlyWithActivity": onlyWithActivity, "rowCount": len(rows)},
        filename=filename,
    )
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}"},
    )


@router.get("/hold-tracking/{employee_code}")
async def get_employee_hold_detail(
    employee_code: str,
    year: int = Query(..., ge=2000, le=2100),
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    holds = (
        await db[SERVICE_FEE_HOLDS_COLLECTION]
        .find({"year": year, "employeeCode": employee_code})
        .sort("holdPeriod", 1)
        .to_list(length=None)
    )
    # Fallback-enrich paymentDate from source fees if missing in older ledger records
    missing_ids = set()
    for h in holds:
        if not h.get("paymentDate") and h.get("sourceFeeId") and ObjectId.is_valid(str(h["sourceFeeId"])):
            missing_ids.add(ObjectId(str(h["sourceFeeId"])))
        for a in h.get("allocations") or []:
            if not a.get("paymentDate") and a.get("sourceFeeId") and ObjectId.is_valid(str(a["sourceFeeId"])):
                missing_ids.add(ObjectId(str(a["sourceFeeId"])))
    if missing_ids:
        pdate_map: Dict[str, Optional[str]] = {}
        async for sf in db[SERVICE_FEES_COLLECTION].find(
            {"_id": {"$in": list(missing_ids)}}, {"paymentDate": 1}
        ):
            pdate_map[str(sf["_id"])] = sf.get("paymentDate")
        for h in holds:
            if not h.get("paymentDate") and h.get("sourceFeeId"):
                h["paymentDate"] = pdate_map.get(str(h["sourceFeeId"]))
            for a in h.get("allocations") or []:
                if not a.get("paymentDate") and a.get("sourceFeeId"):
                    a["paymentDate"] = pdate_map.get(str(a["sourceFeeId"]))

    splits = (
        await db[SERVICE_FEE_SPLITS_COLLECTION]
        .find({"year": year, "employeeCode": employee_code})
        .sort([("originalPeriod", 1), ("splitIndex", 1)])
        .to_list(length=None)
    )
    return {
        "year": year,
        "employeeCode": employee_code,
        "holds": [_serialize_doc(h) for h in holds],
        "splits": [_serialize_doc(s) for s in splits],
    }


# ---------------------------------------------------------------------------
# Change History & Audit Trace
# ---------------------------------------------------------------------------


@router.get("/history", response_model=PaginatedServiceFeeResponse)
async def list_service_fee_history(
    year: Optional[int] = Query(None, ge=2000, le=2100),
    action: Optional[str] = Query(None),
    status_filter: Optional[str] = Query(None, alias="status"),
    search: Optional[str] = Query(None),
    page: int = Query(1, ge=1),
    pageSize: int = Query(20, ge=1, le=200),
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    query: Dict[str, Any] = {}
    if year is not None:
        query["year"] = year
    if action:
        query["action"] = action
    if status_filter:
        query["status"] = status_filter
    if search:
        s = search.strip()
        query["$or"] = [
            {"filename": {"$regex": re.escape(s), "$options": "i"}},
            {"actorName": {"$regex": re.escape(s), "$options": "i"}},
            {"username": {"$regex": re.escape(s), "$options": "i"}},
            {"message": {"$regex": re.escape(s), "$options": "i"}},
        ]

    total = await db[SERVICE_FEE_HISTORY_COLLECTION].count_documents(query)
    total_pages = max(1, math.ceil(total / pageSize))
    skip = (page - 1) * pageSize
    cursor = (
        db[SERVICE_FEE_HISTORY_COLLECTION]
        .find(query)
        .sort("createdAt", -1)
        .skip(skip)
        .limit(pageSize)
    )
    items = [_serialize_doc(d) async for d in cursor]
    return PaginatedServiceFeeResponse(
        items=items, total=total, page=page, pageSize=pageSize, totalPages=total_pages
    )


@router.get("/history/{history_id}/download")
async def download_service_fee_history_file(
    history_id: str,
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    if not ObjectId.is_valid(history_id):
        raise HTTPException(status_code=400, detail="Mã lịch sử không hợp lệ")

    doc = await db[SERVICE_FEE_HISTORY_COLLECTION].find_one({"_id": ObjectId(history_id)})
    if not doc:
        raise HTTPException(status_code=404, detail="Không tìm thấy bản ghi lịch sử")

    s3_key = doc.get("s3Key")
    s3_bucket = doc.get("s3Bucket") or settings.S3_BUCKET
    filename = doc.get("filename") or "import.xlsx"

    if not s3_key:
        raise HTTPException(
            status_code=400,
            detail="Bản ghi này không có file lưu trữ để tải xuống",
        )

    try:
        s3 = get_s3_client()
        response = s3.get_object(Bucket=s3_bucket, Key=s3_key)

        def iter_chunks():
            for chunk in response["Body"].iter_chunks(chunk_size=1024 * 1024):
                yield chunk

        return StreamingResponse(
            iter_chunks(),
            media_type=response.get("ContentType", "application/octet-stream"),
            headers={
                "Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}"
            },
        )
    except Exception as e:
        logger.error(f"Lỗi khi tải file lịch sử phí dịch vụ ID={history_id}: {e}")
        raise HTTPException(
            status_code=500,
            detail="Không thể tải file từ S3 MinIO",
        )


# ---------------------------------------------------------------------------
# List & Detail (kept after static routes)
# ---------------------------------------------------------------------------


@router.get("", response_model=PaginatedServiceFeeResponse)
async def list_service_fees(
    year: int = Query(..., ge=2000, le=2100),
    period: Optional[str] = Query(None),
    classification: Optional[str] = Query(None),
    paymentDate: Optional[str] = Query(None),
    search: Optional[str] = Query(None),
    page: int = Query(1, ge=1),
    pageSize: int = Query(20, ge=1, le=200),
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    query: Dict[str, Any] = {"year": year}
    if period:
        query["$or"] = [{"payrollPeriod": period}, {"effectivePeriod": period}]
    if paymentDate:
        query["paymentDate"] = paymentDate.strip()
    if classification == "HOAN":
        query["releaseKpi"] = {"$gt": 0}
    elif classification == "HOLD":
        query["holdKpi"] = {"$gt": 0}
    elif classification == "BOTH":
        query["holdKpi"] = {"$gt": 0}
        query["releaseKpi"] = {"$gt": 0}
    elif classification == "NGHI_VIEC":
        query["rawClassification"] = "Nghỉ việc"
    elif classification == "PRIOR_YEAR":
        query["isPriorYearCarryover"] = True
    if search:
        s = search.strip()
        search_or = [
            {"employeeCode": {"$regex": re.escape(s), "$options": "i"}},
            {"fullName": {"$regex": re.escape(s), "$options": "i"}},
            {"taxCode": {"$regex": re.escape(s), "$options": "i"}},
        ]
        if "$or" in query:
            query = {"$and": [query, {"$or": search_or}]}
        else:
            query["$or"] = search_or

    total = await db[SERVICE_FEES_COLLECTION].count_documents(query)
    total_pages = max(1, math.ceil(total / pageSize))
    skip = (page - 1) * pageSize
    cursor = (
        db[SERVICE_FEES_COLLECTION]
        .find(query)
        .sort([("effectivePeriod", 1), ("employeeCode", 1)])
        .skip(skip)
        .limit(pageSize)
    )
    items = [_serialize_doc(d) async for d in cursor]
    if items:
        item_ids = [item["id"] for item in items]
        split_map: Dict[str, Dict[str, Any]] = {}
        async for sd in db[SERVICE_FEE_SPLITS_COLLECTION].find(
            {"sourceFeeId": {"$in": item_ids}},
            {"sourceFeeId": 1, "isSplit": 1},
        ):
            sid = sd.get("sourceFeeId", "")
            entry = split_map.setdefault(sid, {"count": 0, "hasSplit": False})
            entry["count"] += 1
            if sd.get("isSplit"):
                entry["hasSplit"] = True
        for item in items:
            meta = split_map.get(item["id"])
            item["splitCount"] = meta["count"] if meta else 0
            item["hasSplit"] = bool(meta and (meta["hasSplit"] or meta["count"] > 1))
    return PaginatedServiceFeeResponse(
        items=items, total=total, page=page, pageSize=pageSize, totalPages=total_pages
    )


@router.get("/{fee_id}")
async def get_service_fee_detail(
    fee_id: str,
    db=Depends(get_db),
    current_user: dict = Depends(get_current_user),
):
    if not ObjectId.is_valid(fee_id):
        raise HTTPException(status_code=400, detail="Mã bản ghi không hợp lệ")
    doc = await db[SERVICE_FEES_COLLECTION].find_one({"_id": ObjectId(fee_id)})
    if not doc:
        raise HTTPException(status_code=404, detail="Không tìm thấy bản ghi phí dịch vụ")
    splits = (
        await db[SERVICE_FEE_SPLITS_COLLECTION]
        .find({"sourceFeeId": fee_id})
        .sort("splitIndex", 1)
        .to_list(length=None)
    )
    return {
        "item": _serialize_doc(doc),
        "splits": [_serialize_doc(s) for s in splits],
    }
