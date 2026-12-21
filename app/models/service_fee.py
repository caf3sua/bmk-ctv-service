from typing import Any, Dict, List, Optional
from pydantic import BaseModel, Field


class StandardWorkdaysUpdate(BaseModel):
    months: Dict[str, Optional[float]] = Field(
        default_factory=dict,
        description="Mapping từ số tháng '1'..'12' sang ngày công chuẩn (null nếu chưa chốt).",
    )


class StandardWorkdaysResponse(BaseModel):
    year: int
    months: Dict[str, Optional[float]]
    updatedAt: Optional[str] = None
    updatedBy: Optional[str] = None


class ServiceFeeItem(BaseModel):
    id: Optional[str] = None
    year: int
    employeeCode: str
    fullName: str = ""
    taxCode: str = ""
    bankAccountName: str = ""
    bankAccountNumber: str = ""
    bankName: str = ""
    actualWorkdays: float = 0.0
    contractFee: float = 0.0
    workdayFee: float = 0.0
    holdKpi: float = 0.0
    releaseKpi: float = 0.0
    taxableAdjustment: float = 0.0
    totalIncome: float = 0.0
    personalInsurance: float = 0.0
    companyInsurance: float = 0.0
    taxableIncome: float = 0.0
    personalIncomeTax: float = 0.0
    afterTaxAdjustment: float = 0.0
    netIncome: float = 0.0
    workLocation: str = ""
    note: str = ""
    coldHoldInfo: str = ""
    onboardDate: Optional[str] = None
    offboardDate: Optional[str] = None
    email: str = ""
    payrollPeriod: str = ""
    rawPeriod: str = ""
    effectivePeriod: str = ""
    periodYear: int = 0
    periodMonth: int = 0
    paymentDate: Optional[str] = None
    paymentContent: str = ""
    checkDiff: float = 0.0
    rawClassification: str = ""
    isPriorYearCarryover: bool = False
    isRangePeriod: bool = False
    sourceRow: Optional[int] = None
    createdAt: Optional[str] = None
    updatedAt: Optional[str] = None


class ServiceFeeSplitItem(BaseModel):
    id: Optional[str] = None
    year: int
    sourceFeeId: str
    employeeCode: str
    fullName: str = ""
    taxCode: str = ""
    bankAccountName: str = ""
    bankAccountNumber: str = ""
    bankName: str = ""
    actualWorkdays: float = 0.0
    contractFee: float = 0.0
    workdayFee: float = 0.0
    holdKpi: float = 0.0
    releaseKpi: float = 0.0
    taxableAdjustment: float = 0.0
    totalIncome: float = 0.0
    personalInsurance: float = 0.0
    companyInsurance: float = 0.0
    taxableIncome: float = 0.0
    personalIncomeTax: float = 0.0
    afterTaxAdjustment: float = 0.0
    netIncome: float = 0.0
    workLocation: str = ""
    note: str = ""
    coldHoldInfo: str = ""
    onboardDate: Optional[str] = None
    offboardDate: Optional[str] = None
    email: str = ""
    paymentDate: Optional[str] = None
    paymentContent: str = ""
    checkDiff: float = 0.0
    rawClassification: str = ""
    originalPeriod: str = ""
    targetPeriod: str = ""
    targetYear: int = 0
    targetMonth: int = 0
    splitType: str = "ORIGINAL"
    splitLabel: str = "Dòng gốc"
    splitIndex: int = 1
    isSplit: bool = False
    allocatedFromHoldPeriod: Optional[str] = None


class ServiceFeeImportResponse(BaseModel):
    success: bool
    year: int
    totalRows: int
    insertedCount: int
    updatedCount: int
    skippedCount: int
    duplicateInFileCount: int
    priorYearCount: int
    rangePeriodCount: int
    periodsAffected: List[str] = Field(default_factory=list)
    warnings: List[str] = Field(default_factory=list)
    message: str


class ServiceFeeSplitRunResponse(BaseModel):
    success: bool
    year: int
    totalSourceRows: int
    totalSplitRows: int
    holdRecordsCount: int
    releaseSplitRows: int
    resignSplitRows: int
    janSkippedHoldCount: int
    priorYearReleasedToJanCount: int
    message: str


class ServiceFeeStatsResponse(BaseModel):
    year: int
    totalRows: int = 0
    totalCollaborators: int = 0
    totalContractFee: float = 0.0
    totalWorkdayFee: float = 0.0
    totalHoldKpi: float = 0.0
    totalReleaseKpi: float = 0.0
    totalIncome: float = 0.0
    totalTaxableIncome: float = 0.0
    totalPersonalIncomeTax: float = 0.0
    totalNetIncome: float = 0.0
    totalSplitRows: int = 0
    releaseSplitRows: int = 0
    resignSplitRows: int = 0
    bothHoldAndReleaseCount: int = 0


class PaginatedServiceFeeResponse(BaseModel):
    items: List[Dict[str, Any]]
    total: int
    page: int
    pageSize: int
    totalPages: int


class HoldAllocationItem(BaseModel):
    releasePeriod: str
    sourceFeeId: str
    amount: float
    paymentDate: Optional[str] = None


class HoldLedgerRecord(BaseModel):
    year: int
    employeeCode: str
    fullName: str = ""
    taxCode: str = ""
    contractFee: float = 0.0
    holdPeriod: str
    paymentDate: Optional[str] = None
    holdAmount: float = 0.0
    releasedAmount: float = 0.0
    remainingAmount: float = 0.0
    status: str = "OPEN"  # OPEN | PARTIAL | RELEASED
    allocations: List[HoldAllocationItem] = Field(default_factory=list)


class MonthlyHoldReleaseCell(BaseModel):
    hold: float = 0.0
    release: float = 0.0


class HoldTrackingRow(BaseModel):
    stt: int
    employeeCode: str
    fullName: str = ""
    taxCode: str = ""
    contractFee: float = 0.0
    months: Dict[str, MonthlyHoldReleaseCell] = Field(default_factory=dict)
    totalHold: float = 0.0
    totalRelease: float = 0.0
    remaining: float = 0.0
    status: str = "NONE"  # NONE | OPEN | PARTIAL | RELEASED | OVER_RELEASED
    note: str = ""


class HoldTrackingResponse(BaseModel):
    year: int
    items: List[HoldTrackingRow]
    total: int
    page: int
    pageSize: int
    totalPages: int
    summary: Dict[str, float] = Field(default_factory=dict)
