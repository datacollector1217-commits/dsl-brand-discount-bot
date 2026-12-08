"""Standalone converter / helper for DSL Brandwise Discount Report & SAP B1 DTW sheets.

Reads brand detail sheets (e.g. ``GABRIEL``, ``LEYPARTS``, ``MERITOR``) from a
``<BRAND> - BRAND DISCOUNT REPORT - <MONTH> <YEAR>.xlsx`` workbook, fetches
``SPO_CODES`` and ``BRAND_MASTER`` (including optional per-brand ``Discount %``) live
via the Google Sheets API v4, applies fixed SAP B1 DTW defaults, and writes SAP upload
sheets (``Sheet``, ``H``, ``D``) right after ``ADD DIS`` inside the same report Excel
file (or optionally to a separate workbook via ``--separate`` / ``--output-dir``).

Google Sheets API authentication (loaded automatically via environment / ``.env``):
  - Service Account JSON: ``GOOGLE_SERVICE_ACCOUNT_JSON`` (raw JSON) or
    ``GOOGLE_SERVICE_ACCOUNT_FILE`` / ``service_account.json``
  - OAuth Desktop Client: ``GOOGLE_OAUTH_CLIENT_FILE`` / ``credentials.json``
    (writes/refreshes ``token.json``)
  - API Key (if sheet is link-shared Viewer): ``GOOGLE_SHEETS_API_KEY``
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from itertools import zip_longest
from pathlib import Path
from typing import Any

import openpyxl
import requests
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.indexed_list import IndexedList

# ---------------------------------------------------------------------------
# Google Sheets API config & fixed SAP Business One constants
# ---------------------------------------------------------------------------

SHEETS_READONLY_SCOPE = ("https://www.googleapis.com/auth/spreadsheets.readonly",)
MASTER_TABS: tuple[str, ...] = (
    "SPO_CODES",
    "BRAND_MASTER",
    "EXCLUDED_CUSTOMERS",
    "EXCLUDED_SPO",
    "SETTINGS",
    "SAP_SETTINGS",
)
OPTIONAL_SETTINGS_TABS: tuple[str, ...] = ("BRAND_TIERS",)
WORKING_SHEET_NAME = "Sheet"

TIERED_DISCOUNT_KEYWORDS: frozenset[str] = frozenset({"TIERED", "TIER"})

# Forbidden fallback keys — if any of these are populated in SETTINGS / SAP_SETTINGS, abort immediately.
FORBIDDEN_FALLBACK_KEYS: tuple[str, ...] = (
    "WAREHOUSE_CODE",
    "COSTING_CODE_5",
    "DEFAULT_DISCOUNT_PCT",
    "MIN_SALES_THRESHOLD",
)

# All SAP B1 DTW settings, brand groups, sections, thresholds, discounts, warehouses,
# and exclusions are loaded strictly live from Google Sheets (zero hardcoded defaults/fallbacks).

NON_DETAIL_SHEETS: frozenset[str] = frozenset({
    "DSL Sales Details - Spares",
    "COPY",
    "CN",
    "NON ARCH",
    "FULL GRN",
    "ADD DIS",
    "Sheet",
    "Sheet1",
    "H",
    "D",
})

# Exact SAP B1 DTW two-row template headers from REEF_006.xlsx (218 cols for ORIN, 171 for RIN1)
ORIN_HEADERS_R1: tuple[str, ...] = (
    "DocNum", "DocEntry", "DocType", "HandWritten", "Printed", "DocDate", "DocDueDate",
    "CardCode", "CardName", "Address", "NumAtCard", "DocTotal", "AttachmentEntry",
    "DocCurrency", "DocRate", "Reference1", "Reference2", "Comments", "JournalMemo",
    "PaymentGroupCode", "DocTime", "SalesPersonCode", "TransportationCode", "Confirmed",
    "ImportFileNum", "SummeryType", "ContactPersonCode", "ShowSCN", "Series", "TaxDate",
    "PartialSupply", "DocObjectCode", "ShipToCode", "Indicator", "FederalTaxID",
    "DiscountPercent", "PaymentReference", "DocTotalFc", "Form1099", "Box1099",
    "RevisionPo", "RequriedDate", "CancelDate", "BlockDunning", "Pick", "PaymentMethod",
    "PaymentBlock", "PaymentBlockEntry", "CentralBankIndicator", "MaximumCashDiscount",
    "Project", "ExemptionValidityDateFrom", "ExemptionValidityDateTo",
    "WareHouseUpdateType", "Rounding", "ExternalCorrectedDocNum", "InternalCorrectedDocNum",
    "DeferredTax", "TaxExemptionLetterNum", "AgentCode", "NumberOfInstallments",
    "ApplyTaxOnFirstInstallment", "VatDate", "DocumentsOwner", "FolioPrefixString",
    "FolioNumber", "DocumentSubType", "BPChannelCode", "BPChannelContact", "Address2",
    "PayToCode", "ManualNumber", "UseShpdGoodsAct", "IsPayToBank", "PayToBankCountry",
    "PayToBankCode", "PayToBankAccountNo", "PayToBankBranch", "BPL_IDAssignedToInvoice",
    "DownPayment", "ReserveInvoice", "LanguageCode", "TrackingNumber", "PickRemark",
    "ClosingDate", "SequenceCode", "SequenceSerial", "SeriesString", "SubSeriesString",
    "SequenceModel", "UseCorrectionVATGroup", "DownPaymentAmount", "DownPaymentPercentage",
    "DownPaymentType", "DownPaymentAmountSC", "DownPaymentAmountFC", "VatPercent",
    "ServiceGrossProfitPercent", "OpeningRemarks", "ClosingRemarks", "RoundingDiffAmount",
    "ControlAccount", "InsuranceOperation347", "ArchiveNonremovableSalesQuotation",
    "GTSChecker", "GTSPayee", "ExtraMonth", "ExtraDays", "CashDiscountDateOffset",
    "StartFrom", "NTSApproved", "ETaxWebSite", "ETaxNumber", "NTSApprovedNumber",
    "EDocGenerationType", "EDocSeries", "EDocNum", "EDocExportFormat", "EDocStatus",
    "EDocErrorCode", "EDocErrorMessage", "DownPaymentStatus", "GroupSeries", "GroupNumber",
    "GroupHandWritten", "ReopenOriginalDocument", "ReopenManuallyClosedOrCanceledDocument",
    "CreateOnlineQuotation", "POSEquipmentNumber", "POSManufacturerSerialNumber",
    "POSCashierNumber", "ApplyCurrentVATRatesForDownPaymentsToDraw", "ClosingOption",
    "SpecifiedClosingDate", "OpenForLandedCosts", "RelevantToGTS",
    "AnnualInvoiceDeclarationReference", "Supplier", "Releaser", "Receiver",
    "BlanketAgreementNumber", "IsAlteration", "AssetValueDate", "DocumentDelivery",
    "AuthorizationCode", "StartDeliveryDate", "StartDeliveryTime", "EndDeliveryDate",
    "EndDeliveryTime", "VehiclePlate", "ATDocumentType", "ElecCommStatus",
    "ReuseDocumentNum", "ReuseNotaFiscalNum", "PrintSEPADirect", "FiscalDocNum",
    "POSDailySummaryNo", "POSReceiptNo", "PointOfIssueCode", "Letter", "FolioNumberFrom",
    "FolioNumberTo", "InterimType", "RelatedType", "RelatedEntry", "SAPPassport",
    "DocumentTaxID", "DateOfReportingControlStatementVAT",
    "ReportingSectionControlStatementVAT", "ExcludeFromTaxReportControlStatementVAT",
    "POS_CashRegister", "CreateQRCodeFrom", "PriceMode", "Revision", "OriginalRefNo",
    "OriginalRefDate", "GSTTransactionType", "OriginalCreditOrDebitNo",
    "OriginalCreditOrDebitDate", "CommissionTrade", "CommissionTradeReturn",
    "UseBillToAddrToDetermineTax", "IssuingReason", "Cig", "Cup", "EDocType",
    "FCEAsPaymentMeans", "FatherCard", "FatherType", "ShipState", "ShipPlace",
    "CustOffice", "FCI", "AddLegIn", "LegTextF", "IndFinal", "U_DSL_ORDN_01",
    "U_DSL_ORDN_02", "U_DSL_ORDN_03", "U_DSL_ORDN_04", "U_DSL_OPRQ_01", "U_DSL_OPRQ_02",
    "U_DSL_OPRQ_03", "U_DSL_ORDR_01", "U_DSL_OINV_02", "U_DSL_OINV_03", "U_DSL_ORDR_02",
    "U_DSL_ORDR_03", "U_DSL_ORDR_04", "U_DSL_ORIN_01", "U_DSL_OPOR_01", "U_DSL_OPOR_02",
    "U_DSL_OPOR_03", "U_DSL_OINV_04", "U_DSL_OINV_05", "U_DSL_OINV_06", "U_DSL_OINV_07",
    "U_DSL_OINV_08",
)

ORIN_HEADERS_R2: tuple[str, ...] = (
    "DocNum", "DocEntry", "DocType", "Handwrtten", "Printed", "DocDate", "DocDueDate",
    "CardCode", "CardName", "Address", "NumAtCard", "DocTotal", "AtcEntry", "DocCur",
    "DocRate", "Ref1", "Ref2", "Comments", "JrnlMemo", "GroupNum", "DocTime", "SlpCode",
    "TrnspCode", "Confirmed", "ImportEnt", "SummryType", "CntctCode", "ShowSCN", "Series",
    "TaxDate", "PartSupply", "ObjType", "ShipToCode", "Indicator", "LicTradNum",
    "DiscPrcnt", "PaymentRef", "UserSign", "DocTotalFC", "Form1099", "Box1099",
    "RevisionPo", "ReqDate", "CancelDate", "BlockDunn", "Pick", "PeyMethod", "PayBlock",
    "PayBlckRef", "CntrlBnk", "MaxDscn", "Project", "FromDate", "ToDate", "UpdInvnt",
    "Rounding", "CorrExt", "CorrInv", "DeferrTax", "LetterNum", "AgentCode", "Installmnt",
    "VATFirst", "VatDate", "OwnerCode", "FolioPref", "FolioNum", "DocSubType", "BPChCode",
    "BPChCntc", "Address2", "PayToCode", "ManualNum", "UseShpdGd", "IsPaytoBnk",
    "BnkCntry", "BankCode", "BnkAccount", "BnkBranch", "BPLId", "DpmPrcnt", "isIns",
    "LangCode", "TrackNo", "PickRmrk", "ClsDate", "SeqCode", "Serial", "SeriesStr",
    "SubStr", "Model", "UseCorrVat", "DpmAmnt", "DpmPrcnt", "Posted", "DpmAmntSC",
    "DpmAmntFC", "VatPercent", "SrvGpPrcnt", "Header", "Footer", "RoundDif", "CtlAccount",
    "InsurOp347", "IgnRelDoc", "Checker", "Payee", "ExtraMonth", "ExtraDays", "CdcOffset",
    "PayDuMonth", "NTSApprov", "NTSWebSite", "NTSeTaxNo", "NTSApprNo", "EDocGenTyp",
    "ESeries", "EDocNum", "EDocExpFrm", "EDocStatus", "EDocErrCod", "EDocErrMsg",
    "DpmStatus", "PQTGrpSer", "PQTGrpNum", "PQTGrpHW", "ReopOriDoc", "ReopManCls",
    "OnlineQuo", "POSEqNum", "POSManufSN", "POSCashN", "DpmAsDscnt", "ClosingOpt",
    "SpecDate", "OpenForLaC", "GTSRlvnt", "AnnInvDecR", "Supplier", "Releaser",
    "Receiver", "AgrNo", "IsAlt", "AssetDate", "DocDlvry", "AuthCode", "StDlvDate",
    "StDlvTime", "EndDlvDate", "EndDlvTime", "VclPlate", "AtDocType", "ElCoStatus",
    "IsReuseNum", "IsReuseNFN", "PrintSEPA", "FiscDocNum", "ZrdAbs", "POSRcptNo",
    "PTICode", "Letter", "FolNumFrom", "FolNumTo", "InterimTyp", "RelatedTyp",
    "RelatedEnt", "SAPPassprt", "DocTaxID", "DateReport", "RepSection", "ExclTaxRep",
    "PosCashReg", "QRCodeSrc", "PriceMode", "Revision", "RevRefNo", "RevRefDate",
    "GSTTranTyp", "RevCreRefN", "RevCreRefD", "ShipToCode", "ComTrade", "ComTradeRt",
    "UseBilAddr", "IssReason", "CIG", "CUP", "EDocType", "FCEPmnMean", "FatherCard",
    "FatherType", "ShipState", "ShipPlace", "CustOffice", "FCI", "AddLegIn", "LegTextF",
    "DANFELgTxt", "IndFinal", "DataVers", "LPgFolioN", "U_DSL_ORDN_01", "U_DSL_ORDN_02",
    "U_DSL_ORDN_03", "U_DSL_ORDN_04", "U_DSL_OPRQ_01", "U_DSL_OPRQ_02", "U_DSL_OPRQ_03",
    "U_DSL_ORDR_01", "U_DSL_OINV_02", "U_DSL_OINV_03", "U_DSL_ORDR_02", "U_DSL_ORDR_03",
    "U_DSL_ORDR_04", "U_DSL_ORIN_01", "U_DSL_OPOR_01", "U_DSL_OPOR_02", "U_DSL_OPOR_03",
)

RIN1_HEADERS_R1: tuple[str, ...] = (
    "ParentKey", "LineNum", "ItemCode", "ItemDescription", "Quantity", "ShipDate",
    "Price", "PriceAfterVAT", "Currency", "Rate", "DiscountPercent", "VendorNum",
    "SerialNum", "WarehouseCode", "SalesPersonCode", "CommisionPercent", "TreeType",
    "AccountCode", "UseBaseUnits", "SupplierCatNum", "CostingCode", "ProjectCode",
    "BarCode", "VatGroup", "Height1", "Hight1Unit", "Height2", "Height2Unit", "Lengh1",
    "Lengh1Unit", "Lengh2", "Lengh2Unit", "Weight1", "Weight1Unit", "Weight2",
    "Weight2Unit", "Factor1", "Factor2", "Factor3", "Factor4", "BaseType", "BaseEntry",
    "BaseLine", "Volume", "VolumeUnit", "Width1", "Width1Unit", "Width2", "Width2Unit",
    "Address", "TaxCode", "TaxType", "TaxLiable", "BackOrder", "FreeText",
    "ShippingMethod", "CorrectionInvoiceItem", "CorrInvAmountToStock",
    "CorrInvAmountToDiffAcct", "WTLiable", "DeferredTax", "MeasureUnit",
    "UnitsOfMeasurment", "LineTotal", "TaxPercentagePerRow", "TaxTotal",
    "ConsumerSalesForecast", "ExciseAmount", "CountryOrg", "SWW", "TransactionType",
    "DistributeExpense", "RowTotalFC", "CFOPCode", "CSTCode", "Usage", "TaxOnly",
    "UnitPrice", "LineStatus", "PackageQuantity", "LineType", "COGSCostingCode",
    "COGSAccountCode", "ChangeAssemlyBoMWarehouse", "GrossBuyPrice", "GrossBase",
    "GrossProfitTotalBasePrice", "CostingCode2", "CostingCode3", "CostingCode4",
    "CostingCode5", "ItemDetails", "LocationCode", "ActualDeliveryDate", "ExLineNo",
    "RequiredDate", "RequiredQuantity", "COGSCostingCode2", "COGSCostingCode3",
    "COGSCostingCode4", "COGSCostingCode5", "CSTforIPI", "CSTforPIS", "CSTforCOFINS",
    "CreditOriginCode", "WithoutInventoryMovement", "AgreementNo", "AgreementRowNumber",
    "ActualBaseEntry", "ActualBaseLine", "DocEntry", "Surpluses", "DefectAndBreakup",
    "Shortages", "ConsiderQuantity", "PartialRetirement", "RetirementQuantity",
    "RetirementAPC", "ThirdParty", "PoNum", "PoItmNum", "ExpenseType", "ReceiptNumber",
    "ExpenseOperationType", "FederalTaxID", "GrossProfit", "GrossProfitFC",
    "GrossProfitSC", "EnableReturnCost", "ReturnCost", "ReturnAction", "ReturnReason",
    "UoMEntry", "InventoryQuantity", "ParentLineNum", "Incoterms", "TransportMode",
    "NatureOfTransaction", "DestinationCountryForImport", "DestinationRegionForImport",
    "OriginCountryForExport", "OriginRegionForExport",
    "ChangeInventoryQuantityIndependently", "FreeOfChargeBP", "SACEntry", "HSNEntry",
    "GrossPrice", "GrossTotal", "GrossTotalFC", "NCMCode", "NVECode", "IndEscala",
    "CtrSealQty", "CNJPMan", "CESTCode", "UFFiscalBenefitCode", "ReverseCharge",
    "ShipToCode", "ShipToDescription", "ExternalCalcTaxRate", "ExternalCalcTaxAmount",
    "StandardItemIdentification", "CommodityClassification", "UnencumberedReason",
    "CUSplit", "U_DSL_RDR1_01", "U_DSL_RDR1_02", "U_DSL_RDR1_03", "U_DSL_RDR1_04",
    "U_DSL_RDR1_05", "U_DSL_RDN1_01",
)

RIN1_HEADERS_R2: tuple[str, ...] = (
    "DocNum", "LineNum", "ItemCode", "Dscription", "Quantity", "ShipDate", "Price",
    "PriceAfVAT", "Currency", "Rate", "DiscPrcnt", "VendorNum", "SerialNum", "WhsCode",
    "SlpCode", "Commission", "TreeType", "AcctCode", "UseBaseUn", "SubCatNum", "OcrCode",
    "Project", "CodeBars", "VatGroup", "Height1", "Hght1Unit", "Height2", "Hght2Unit",
    "Length1", "Len1Unit", "length2", "Len2Unit", "Weight1", "Wght1Unit", "Weight2",
    "Wght2Unit", "Factor1", "Factor2", "Factor3", "Factor4", "BaseType", "BaseEntry",
    "BaseLine", "Volume", "VolUnit", "Width1", "Wdth1Unit", "Width2", "Wdth2Unit",
    "Address", "TaxCode", "TaxType", "TaxStatus", "BackOrdr", "FreeTxt", "TrnsCode",
    "CEECFlag", "ToStock", "ToDiff", "WtLiable", "DeferrTax", "unitMsr", "NumPerMsr",
    "LineTotal", "VatPrcnt", "VatSum", "ConsumeFCT", "ExciseAmt", "CountryOrg", "SWW",
    "TranType", "DistribExp", "TotalFrgn", "CFOPCode", "CSTCode", "Usage", "TaxOnly",
    "PriceBefDi", "LineStatus", "PackQty", "LineType", "CogsOcrCod", "CogsAcct",
    "ChgAsmBoMW", "GrossBuyPr", "GrossBase", "GPTtlBasPr", "OcrCode2", "OcrCode3",
    "OcrCode4", "OcrCode5", "Text", "LocCode", "ActDelDate", "ExLineNo", "PQTReqDate",
    "PQTReqQty", "CogsOcrCo2", "CogsOcrCo3", "CogsOcrCo4", "CogsOcrCo5", "CSTfIPI",
    "CSTfPIS", "CSTfCOFINS", "CredOrigin", "NoInvtryMv", "AgrNo", "AgrLnNum",
    "ActBaseEnt", "ActBaseLn", "DocEntry", "Surpluses", "DefBreak", "Shortages",
    "NeedQty", "PartRetire", "RetireQty", "RetireAPC", "ThirdParty", "PoNum",
    "PoItmNum", "ExpType", "ExpUUID", "ExpOpType", "LicTradNum", "GrssProfit",
    "GrssProfFC", "GrssProfSC", "SpecPrice", "EnSetCost", "RetCost", "ReturnAct",
    "ReturnRsn", "UomEntry", "InvQty", "PrntLnNum", "Incoterms", "TransMod",
    "NatOfTrans", "ISDtCryImp", "ISDtRgnImp", "ISOrCryExp", "ISOrRgnExp", "InvQtyOnly",
    "FreeChrgBP", "SacEntry", "HsnEntry", "GPBefDisc", "GTotal", "GTotalFC", "NCMCode",
    "NVECode", "IndEscala", "CtrSealQty", "CNJPMan", "CESTCode", "UFFiscBene",
    "RevCharge", "ShipToCode", "ShipToDesc", "ExtTaxRate", "ExtTaxSum", "ExtTaxSumF",
    "ExtTaxSumS", "StdItemId", "CommClass", "UnencReasn", "CUSplit", "U_DSL_RDR1_01",
    "U_DSL_RDR1_02", "U_DSL_RDR1_03",
)

ORIN_IDX: dict[str, int] = {name: i for i, name in enumerate(ORIN_HEADERS_R1)}
RIN1_IDX: dict[str, int] = {name: i for i, name in enumerate(RIN1_HEADERS_R1)}

ORIN_DATE_COLS: frozenset[int] = frozenset({
    ORIN_IDX["DocDate"],
    ORIN_IDX["DocDueDate"],
    ORIN_IDX["TaxDate"],
})


@dataclass(frozen=True)
class DiscountSourceRow:
    """Single invoice-brand discount record extracted from the monthly report."""

    cus_code: str
    cus_name: str
    docnum: int
    rep: str
    add_dis: Decimal
    add_value: Decimal
    brand: str
    source_sheet: str
    gross_amnt: Decimal | None = None


@dataclass(frozen=True)
class ConvertedRecord:
    """Computed SAP B1 DTW values aligned across Sheet1, ORIN (H), and RIN1 (D)."""

    seq_num: int
    cus_code: str
    cus_name: str
    docnum: int
    add_dis: Decimal
    doc_pct_text: str
    month_suffix_text: str
    num_at_card: str
    rep: str
    slp_code: int
    add_value: Decimal
    wo_raw: Decimal
    wo_rounded: Decimal
    brand: str
    item_code: str
    costing_code_1: str
    costing_code_4: str
    orin_row: list[Any]
    rin1_row: list[Any]


@dataclass(frozen=True)
class BrandDiscountTier:
    """Single net-sales tier bracket and invoice-discount netting rule for a brand."""

    min_sales: float
    target_rate: Decimal
    net_existing_disc: bool = False
    allowed_inv_disc_rates: tuple[float, ...] = ()


@dataclass(frozen=True)
class MasterConfig:
    """Dynamic Brand, SPO, and SAP B1 settings loaded strictly live from Google Sheets."""

    rep_map: dict[str, int]
    brand_lookup: dict[str, tuple[str, str]]
    master_source: str
    brand_discounts: dict[str, Decimal]
    brand_thresholds: dict[str, float]
    brand_warehouses: dict[str, str]
    report_brand_groups: tuple[tuple[str, tuple[str, ...]], ...]
    multi_brand_groups: frozenset[str]
    cash_discount_rates: tuple[float, ...]
    excluded_customers: tuple[str, ...]
    excluded_reps: tuple[str, ...]
    excluded_customer_reasons: dict[str, str]
    excluded_rep_reasons: dict[str, str]
    vat_divisor: Decimal
    doc_type: str
    comments: str
    sap_series: int
    tax_code: str
    costing_code_3: str
    num_at_card_tag: str
    warehouse_code: str = ""
    costing_code_5: str = ""
    has_settings_tab: bool = True
    has_sap_settings_tab: bool = True
    has_excluded_customers_tab: bool = True
    has_excluded_spo_tab: bool = True
    brand_tiers: dict[str, tuple[BrandDiscountTier, ...]] = field(default_factory=dict)
    brand_allowed_inv_discs: dict[str, tuple[float, ...]] = field(default_factory=dict)
    has_brand_tiers_tab: bool = False


# ---------------------------------------------------------------------------
# Google Sheets API v4 & shared master table loaders
# ---------------------------------------------------------------------------

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent


def _search_dirs(*preferred: Path) -> list[Path]:
    """Return deduplicated existing directories in priority order."""
    seen: set[Path] = set()
    ordered: list[Path] = []
    for candidate in preferred:
        resolved = candidate.resolve()
        if resolved not in seen:
            seen.add(resolved)
            ordered.append(resolved)
    return ordered


def _load_env_file() -> None:
    """Load optional .env values without overwriting existing environment variables."""
    env_paths = [
        env_dir / ".env"
        for env_dir in _search_dirs(Path.cwd(), PROJECT_ROOT, PROJECT_ROOT / "config", SCRIPT_DIR / "config", SCRIPT_DIR)
        if (env_dir / ".env").is_file()
    ]
    if not env_paths:
        return
    try:
        from dotenv import load_dotenv
    except ImportError:
        load_dotenv = None

    if load_dotenv is not None:
        for env_path in env_paths:
            load_dotenv(env_path, override=False)
        return

    for env_path in env_paths:
        for raw_line in env_path.read_text(encoding="utf-8").splitlines():
            line = raw_line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, val = line.split("=", 1)
            key = key.strip()
            val = val.strip().strip('"').strip("'")
            if key and key not in os.environ:
                os.environ[key] = val


def extract_spreadsheet_id(raw: str | None = None) -> str:
    """Resolve spreadsheet ID from --sheet-id arg or SAP_MASTER_SHEET_ID/URL env."""
    _load_env_file()
    candidate = (
        raw
        or os.environ.get("SAP_MASTER_SHEET_ID")
        or os.environ.get("SAP_MASTER_SHEET_URL")
        or ""
    ).strip()
    if not candidate:
        raise ValueError(
            "Missing Google Spreadsheet ID. Set SAP_MASTER_SHEET_ID (or SAP_MASTER_SHEET_URL) "
            "in .env / environment variables, or pass --sheet-id."
        )
    match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", candidate)
    return match.group(1) if match else candidate


def _find_first_file(env_keys: tuple[str, ...], patterns: tuple[str, ...]) -> Path | None:
    """Return the first existing file referenced by env vars or local filename/glob patterns."""
    for key in env_keys:
        val = os.environ.get(key, "").strip()
        if val:
            path = Path(val).expanduser().resolve()
            if not path.is_file():
                raise FileNotFoundError(f"Credential file in {key} not found: {path}")
            return path

    for folder in _search_dirs(Path.cwd(), PROJECT_ROOT / "config", PROJECT_ROOT, SCRIPT_DIR / "config", SCRIPT_DIR):
        for pattern in patterns:
            matches = sorted(p for p in folder.glob(pattern) if p.is_file())
            if matches:
                return matches[0]
    return None


def _resolve_oauth_token_path() -> Path:
    token_env = os.environ.get("GOOGLE_OAUTH_TOKEN_FILE", "").strip()
    if token_env:
        return Path(token_env).expanduser().resolve()
    config_dir = PROJECT_ROOT / "config"
    return (config_dir if config_dir.is_dir() else PROJECT_ROOT) / "token.json"


def _create_sheets_session(
    spreadsheet_id: str,
    reauth: bool = False,
) -> tuple[requests.Session, str | None, str]:
    """Build an authenticated HTTP session (or API-key session) for Google Sheets API v4."""
    from google.auth.transport.requests import AuthorizedSession, Request as GoogleAuthRequest
    from google.oauth2 import service_account
    from google.oauth2.credentials import Credentials as UserCredentials

    sa_raw_json = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    if sa_raw_json:
        creds = service_account.Credentials.from_service_account_info(
            json.loads(sa_raw_json), scopes=SHEETS_READONLY_SCOPE
        )
        return AuthorizedSession(creds), None, f"Service Account {creds.service_account_email} (env JSON)"

    sa_file = _find_first_file(
        ("GOOGLE_SERVICE_ACCOUNT_FILE", "GOOGLE_APPLICATION_CREDENTIALS"),
        ("service_account.json", "google_service_account.json"),
    )
    if sa_file:
        creds = service_account.Credentials.from_service_account_file(
            str(sa_file), scopes=SHEETS_READONLY_SCOPE
        )
        return AuthorizedSession(creds), None, f"Service Account {creds.service_account_email} ({sa_file.name})"

    oauth_client_file = _find_first_file(
        ("GOOGLE_OAUTH_CLIENT_FILE",),
        ("credentials.json", "oauth_credentials.json", "client_secret*.json"),
    )
    if oauth_client_file:
        from google_auth_oauthlib.flow import InstalledAppFlow

        token_path = _resolve_oauth_token_path()
        if reauth and token_path.is_file():
            token_path.unlink()

        creds = None
        if token_path.is_file():
            creds = UserCredentials.from_authorized_user_file(str(token_path), SHEETS_READONLY_SCOPE)
        if not creds or not creds.valid:
            if creds and creds.expired and creds.refresh_token:
                creds.refresh(GoogleAuthRequest())
            else:
                flow = InstalledAppFlow.from_client_secrets_file(
                    str(oauth_client_file), list(SHEETS_READONLY_SCOPE)
                )
                creds = flow.run_local_server(port=0)
            token_path.write_text(creds.to_json(), encoding="utf-8")
        return AuthorizedSession(creds), None, f"OAuth ({oauth_client_file.name})"

    access_token = os.environ.get("GOOGLE_ACCESS_TOKEN", "").strip()
    if access_token:
        session = requests.Session()
        session.headers["Authorization"] = f"Bearer {access_token}"
        return session, None, "Bearer Access Token"

    api_key = os.environ.get("GOOGLE_SHEETS_API_KEY", "").strip()
    if api_key:
        return requests.Session(), api_key, "API Key"

    sheet_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit"
    raise RuntimeError(
        "No Google Sheets API credentials configured.\n"
        f"Live master sheet: {sheet_url}\n"
        "Provide ONE of the following:\n"
        "  1. Service Account JSON (recommended for any Google Cloud account / GitHub Actions):\n"
        "     Place 'config/service_account.json' (or set GOOGLE_SERVICE_ACCOUNT_FILE / GOOGLE_SERVICE_ACCOUNT_JSON)\n"
        "     and share the Google Sheet (Viewer) with the service account email.\n"
        "  2. OAuth Desktop Client JSON (sign in with ANY Google account once):\n"
        "     Place 'config/credentials.json' or 'client_secret*.json' (or set GOOGLE_OAUTH_CLIENT_FILE).\n"
        "  3. API Key (if sheet is link-shared as Viewer): set GOOGLE_SHEETS_API_KEY."
    )


def _overlay_formatted_rate_list_cells(
    tables: dict[str, list[list[Any]]],
    formatted_tables: dict[str, list[list[Any]]],
) -> None:
    """Use Google Sheets formatted text for rate-list cells (e.g. '5, 10') that Sheets may auto-parse as dates."""
    if "BRAND_TIERS" in tables and "BRAND_TIERS" in formatted_tables:
        raw_rows = tables["BRAND_TIERS"]
        fmt_rows = formatted_tables["BRAND_TIERS"]
        col_idx: int | None = None
        header_idx: int | None = None
        for idx, row in enumerate(raw_rows[:5]):
            cleaned = [str(c).strip() if c is not None else "" for c in row]
            if "Allowed Invoice Disc %" in cleaned:
                header_idx = idx
                col_idx = cleaned.index("Allowed Invoice Disc %")
                break
        if header_idx is not None and col_idx is not None:
            for r_idx in range(header_idx + 1, min(len(raw_rows), len(fmt_rows))):
                fmt_row = fmt_rows[r_idx]
                if col_idx < len(fmt_row):
                    fmt_val = fmt_row[col_idx]
                    if fmt_val is not None and str(fmt_val).strip() != "":
                        while len(raw_rows[r_idx]) <= col_idx:
                            raw_rows[r_idx].append("")
                        raw_rows[r_idx][col_idx] = str(fmt_val).strip()

    if "SETTINGS" in tables and "SETTINGS" in formatted_tables:
        raw_rows = tables["SETTINGS"]
        fmt_rows = formatted_tables["SETTINGS"]
        key_idx: int | None = None
        val_idx: int | None = None
        header_idx = None
        for idx, row in enumerate(raw_rows[:5]):
            cleaned = [str(c).strip() if c is not None else "" for c in row]
            if "Setting Key" in cleaned and "Value" in cleaned:
                header_idx = idx
                key_idx = cleaned.index("Setting Key")
                val_idx = cleaned.index("Value")
                break
        if header_idx is not None and key_idx is not None and val_idx is not None:
            for r_idx in range(header_idx + 1, min(len(raw_rows), len(fmt_rows))):
                raw_row = raw_rows[r_idx]
                fmt_row = fmt_rows[r_idx]
                if key_idx < len(raw_row) and str(raw_row[key_idx]).strip().upper() == "CASH_DISCOUNT_RATES":
                    if val_idx < len(fmt_row) and fmt_row[val_idx] is not None and str(fmt_row[val_idx]).strip() != "":
                        while len(raw_row) <= val_idx:
                            raw_row.append("")
                        raw_row[val_idx] = str(fmt_row[val_idx]).strip()


def fetch_google_sheet_tables(
    spreadsheet_id: str,
    reauth: bool = False,
) -> tuple[dict[str, list[list[Any]]], str]:
    """Fetch required master tabs and optional SETTINGS/SAP_SETTINGS tabs via Google Sheets API v4."""
    session, api_key, auth_mode = _create_sheets_session(spreadsheet_id, reauth=reauth)
    try:
        meta_params: list[tuple[str, str]] = [("fields", "sheets.properties.title")]
        if api_key:
            meta_params.append(("key", api_key))
        meta_resp = session.get(
            f"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheet_id}",
            params=meta_params,
            timeout=30,
        )
        if meta_resp.status_code != 200:
            raise RuntimeError(
                f"Google Sheets API error ({meta_resp.status_code}) reading spreadsheet '{spreadsheet_id}': {meta_resp.text}"
            )
        existing_titles = {
            s["properties"]["title"]
            for s in meta_resp.json().get("sheets", [])
            if s.get("properties", {}).get("title")
        }
        tabs_to_fetch = list(MASTER_TABS) + [
            t for t in OPTIONAL_SETTINGS_TABS if t in existing_titles
        ]

        url = f"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheet_id}/values:batchGet"
        params: list[tuple[str, str]] = [
            ("ranges", f"'{tab}'!A1:Z") for tab in tabs_to_fetch
        ]
        params.append(("valueRenderOption", "UNFORMATTED_VALUE"))
        if api_key:
            params.append(("key", api_key))

        resp = session.get(url, params=params, timeout=30)
        if resp.status_code != 200:
            raise RuntimeError(
                f"Google Sheets API error ({resp.status_code}) reading spreadsheet '{spreadsheet_id}': {resp.text}"
            )

        payload = resp.json()
        value_ranges = payload.get("valueRanges", [])
        tables: dict[str, list[list[Any]]] = {}
        for tab, value_range in zip(tabs_to_fetch, value_ranges):
            tables[tab] = value_range.get("values", [])

        formatted_tabs = [t for t in ("BRAND_TIERS", "SETTINGS") if t in tables]
        if formatted_tabs:
            fmt_params: list[tuple[str, str]] = [
                ("ranges", f"'{tab}'!A1:Z") for tab in formatted_tabs
            ]
            fmt_params.append(("valueRenderOption", "FORMATTED_VALUE"))
            if api_key:
                fmt_params.append(("key", api_key))
            fmt_resp = session.get(url, params=fmt_params, timeout=30)
            if fmt_resp.status_code != 200:
                raise RuntimeError(
                    f"Google Sheets API error ({fmt_resp.status_code}) reading formatted values for '{spreadsheet_id}': {fmt_resp.text}"
                )
            fmt_tables = {
                tab: vr.get("values", [])
                for tab, vr in zip(formatted_tabs, fmt_resp.json().get("valueRanges", []))
            }
            _overlay_formatted_rate_list_cells(tables, fmt_tables)
    finally:
        session.close()

    return tables, f"Google Sheets API ({spreadsheet_id} via {auth_mode})"


def _is_active_flag(val: Any) -> bool:
    if val is None or str(val).strip() == "":
        return True
    return str(val).strip().upper() in {"Y", "YES", "TRUE", "1"}


def _extract_table_dicts(
    all_rows: list[list[Any]] | list[tuple[Any, ...]],
    sheet_title: str,
    required_cols: tuple[str, ...],
) -> list[dict[str, Any]]:
    """Locate header row in the first 5 rows and return non-empty rows as dicts."""
    header_idx: int | None = None
    header: list[str] = []

    for idx, row in enumerate(all_rows[:5]):
        cleaned = [str(c).strip() if c is not None else "" for c in row]
        if all(col in cleaned for col in required_cols):
            header_idx = idx
            header = cleaned
            break

    if header_idx is None:
        raise ValueError(
            f"Master tab '{sheet_title}' missing required header columns: {list(required_cols)}"
        )

    records: list[dict[str, Any]] = []
    for row in all_rows[header_idx + 1:]:
        if not row or all(v is None or str(v).strip() == "" for v in row):
            continue
        records.append(
            {col_name: (row[i] if i < len(row) else None) for i, col_name in enumerate(header) if col_name}
        )
    return records


DISCOUNT_COLUMN_ALIASES: tuple[str, ...] = (
    "Discount %",
    "Discount%",
    "ADD DIS",
    "Discount Rate",
    "Discount",
)

THRESHOLD_COLUMN_ALIASES: tuple[str, ...] = (
    "Min Sales Threshold",
    "Min Threshold",
    "Threshold",
    "MIN_SALES_THRESHOLD",
)

WAREHOUSE_COLUMN_ALIASES: tuple[str, ...] = (
    "Warehouse Code",
    "WarehouseCode",
    "WhsCode",
    "Warehouse",
    "W/H",
)


def parse_discount_rate(raw_val: Any) -> Decimal:
    """Parse percentage ('10%', '7.5%', 0.1, 10) into Decimal ratio (e.g. Decimal('0.10'))."""
    if isinstance(raw_val, Decimal):
        val = raw_val
    elif isinstance(raw_val, (int, float)) and not isinstance(raw_val, bool):
        val = Decimal(str(raw_val))
    else:
        text = str(raw_val).strip()
        if text.endswith("%"):
            return Decimal(text[:-1].strip()) / Decimal("100")
        val = Decimal(text)

    if val >= Decimal("1"):
        return val / Decimal("100")
    return val


def _first_non_empty(row: dict[str, Any], aliases: tuple[str, ...]) -> Any:
    """Return the first non-blank value among column aliases in a master row."""
    for col in aliases:
        if col in row and row[col] is not None and str(row[col]).strip() != "":
            return row[col]
    return None


def _is_tiered_discount_marker(raw_val: Any) -> bool:
    """Return True when a BRAND_MASTER Discount % cell delegates rules to BRAND_TIERS."""
    return raw_val is not None and str(raw_val).strip().upper() in TIERED_DISCOUNT_KEYWORDS


def _parse_strict_bool_flag(raw_val: Any, field_name: str, context: str) -> bool:
    """Strictly parse Y/N boolean flag from Google Sheets with zero silent fallbacks."""
    if raw_val is None or str(raw_val).strip() == "":
        raise ValueError(
            f"Required boolean column '{field_name}' is blank in {context} (fallbacks are disabled)."
        )
    if isinstance(raw_val, bool):
        return raw_val
    text = str(raw_val).strip().upper()
    if text in {"Y", "YES", "TRUE", "1"}:
        return True
    if text in {"N", "NO", "FALSE", "0"}:
        return False
    raise ValueError(
        f"Invalid boolean value '{raw_val}' in '{field_name}' of {context}; expected 'Y' or 'N'."
    )


def _parse_rate_tuple_value(
    raw_val: Any,
    context: str,
) -> tuple[float, ...]:
    """Parse percentage list like '5, 10', '5%, 10%', or 'NONE' into float percentages (e.g. (5.0, 10.0))."""
    if raw_val is None or str(raw_val).strip() == "":
        return ()
    if isinstance(raw_val, (date, datetime)):
        raise ValueError(
            f"Date value {raw_val!r} found in {context}; format the spreadsheet cell as Plain Text "
            "(e.g. '5, 10') so Google Sheets / Excel does not auto-convert it to a date."
        )
    if str(raw_val).strip().upper() in {"NONE", "OFF", "NO", "-"}:
        return ()
    if isinstance(raw_val, (int, float)) and not isinstance(raw_val, bool):
        val = float(raw_val)
        if val <= 0:
            return ()
        pct = val * 100.0 if 0 < val < 1 else val
        if pct >= 100.0:
            raise ValueError(
                f"Invalid percentage value {raw_val!r} (parsed as {pct:g}%) in {context}. "
                "If entered as '5, 10' in Google Sheets, format the cell as Plain Text so it is not stored as a date serial."
            )
        return (pct,)

    rates: list[float] = []
    for tok in re.split(r"[,;\n]+", str(raw_val)):
        raw_tok = tok.strip()
        if not raw_tok:
            continue
        has_pct = raw_tok.endswith("%")
        cleaned = raw_tok.rstrip("%").strip()
        try:
            fval = float(cleaned)
        except ValueError as exc:
            raise ValueError(f"Invalid percentage token '{tok}' in {context}: {exc}") from exc
        if fval <= 0:
            continue
        pct = fval if has_pct or fval >= 1 else fval * 100.0
        if pct >= 100.0:
            raise ValueError(
                f"Invalid percentage token '{tok}' (parsed as {pct:g}%) in {context}; expected 0 < rate < 100."
            )
        rates.append(pct)
    return tuple(dict.fromkeys(rates))


def _parse_brand_tiers_tab(
    tables: dict[str, Any],
    source_desc: str,
) -> dict[str, tuple[BrandDiscountTier, ...]]:
    """Parse optional BRAND_TIERS sheet into {BRAND_GROUP: sorted tuple[BrandDiscountTier, ...]}."""
    if "BRAND_TIERS" not in tables or not tables["BRAND_TIERS"]:
        return {}

    required_cols = (
        "Brand Group",
        "Min Net Sales",
        "Target Discount %",
        "Net Existing Disc",
        "Allowed Invoice Disc %",
    )
    rows = _extract_table_dicts(tables["BRAND_TIERS"], "BRAND_TIERS", required_cols)
    tiers_by_group: dict[str, list[BrandDiscountTier]] = {}

    for row in rows:
        if not _is_active_flag(row.get("Active")):
            continue
        group_raw = row.get("Brand Group")
        if group_raw is None or str(group_raw).strip() == "":
            continue
        brand_group = str(group_raw).strip().upper()
        ctx = f"BRAND_TIERS ('{brand_group}') in '{source_desc}'"

        min_raw = row.get("Min Net Sales")
        if min_raw is None or str(min_raw).strip() == "":
            raise ValueError(f"Missing 'Min Net Sales' in {ctx} (fallbacks disabled).")
        min_sales = float(str(min_raw).replace(",", "").strip())
        if min_sales < 0:
            raise ValueError(f"Negative 'Min Net Sales' ({min_sales}) in {ctx}.")

        target_raw = row.get("Target Discount %")
        if target_raw is None or str(target_raw).strip() == "":
            raise ValueError(f"Missing 'Target Discount %' in {ctx} (fallbacks disabled).")
        target_rate = parse_discount_rate(target_raw)
        if target_rate <= Decimal("0"):
            raise ValueError(f"'Target Discount %' must be > 0 in {ctx}, got {target_raw!r}.")

        net_existing_disc = _parse_strict_bool_flag(row.get("Net Existing Disc"), "Net Existing Disc", ctx)
        allowed_rates = _parse_rate_tuple_value(row.get("Allowed Invoice Disc %"), context=ctx)
        if net_existing_disc and not allowed_rates:
            raise ValueError(
                f"When 'Net Existing Disc' is 'Y' in {ctx}, 'Allowed Invoice Disc %' must list at least "
                "one positive percentage (e.g. '5, 10') — fallbacks are disabled."
            )

        tiers_by_group.setdefault(brand_group, []).append(
            BrandDiscountTier(
                min_sales=min_sales,
                target_rate=target_rate,
                net_existing_disc=net_existing_disc,
                allowed_inv_disc_rates=allowed_rates,
            )
        )

    validated: dict[str, tuple[BrandDiscountTier, ...]] = {}
    for group_name, tier_list in tiers_by_group.items():
        sorted_tiers = tuple(sorted(tier_list, key=lambda t: t.min_sales))
        seen_mins: set[float] = set()
        for tier in sorted_tiers:
            if tier.min_sales in seen_mins:
                raise ValueError(
                    f"Duplicate Min Net Sales threshold ({tier.min_sales:g}) for '{group_name}' in BRAND_TIERS."
                )
            seen_mins.add(tier.min_sales)
        validated[group_name] = sorted_tiers
    return validated


def build_master_config_from_tables(
    tables: dict[str, list[list[Any]]] | dict[str, Any],
    source_desc: str,
) -> MasterConfig:
    """Validate and parse all required master tabs (plus optional BRAND_TIERS) strictly with zero fallbacks."""
    missing_tabs = [tab for tab in MASTER_TABS if tab not in tables or not tables[tab]]
    if missing_tabs:
        raise ValueError(
            f"Master source '{source_desc}' missing required tab(s): {missing_tabs} (fallbacks are disabled)."
        )

    rep_map: dict[str, int] = {}
    for r in _extract_table_dicts(tables["SPO_CODES"], "SPO_CODES", ("Rep Code", "SlpCode")):
        if not _is_active_flag(r.get("Active")):
            continue
        if r.get("Rep Code") is None or r.get("SlpCode") is None or str(r["Rep Code"]).strip() == "":
            continue
        rep_map[str(r["Rep Code"]).strip().upper()] = int(str(r["SlpCode"]).strip())
    if not rep_map:
        raise ValueError(f"SPO_CODES in '{source_desc}' yielded no active Rep -> SlpCode rows.")

    brand_lookup: dict[str, tuple[str, str]] = {}
    brand_discounts: dict[str, Decimal] = {}
    brand_thresholds: dict[str, float] = {}
    brand_warehouses: dict[str, str] = {}
    group_raw_brands: dict[str, list[str]] = {}
    canonical_count_by_group: dict[str, set[str]] = {}
    tiered_group_names: set[str] = set()
    tiered_brand_keys: set[str] = set()
    alias_pairs_pending: list[tuple[str, tuple[str, str], Decimal | None, float | None, str | None]] = []

    for r in _extract_table_dicts(
        tables["BRAND_MASTER"], "BRAND_MASTER", ("Brand Name", "ItemCode", "Brand Costing Code")
    ):
        if not _is_active_flag(r.get("Active")):
            continue
        brand_raw = r.get("Brand Name")
        item_raw = r.get("ItemCode")
        cost_raw = r.get("Brand Costing Code")
        if not brand_raw or not item_raw or not cost_raw:
            continue
        pair = (str(item_raw).strip(), str(cost_raw).strip())
        canonical_key = str(brand_raw).strip().upper()
        brand_lookup[canonical_key] = pair

        rate_raw = _first_non_empty(r, DISCOUNT_COLUMN_ALIASES)
        is_tiered = _is_tiered_discount_marker(rate_raw)
        discount_rate = None if (rate_raw is None or is_tiered) else parse_discount_rate(rate_raw)
        if discount_rate is not None:
            brand_discounts[canonical_key] = discount_rate
        elif is_tiered:
            tiered_brand_keys.add(canonical_key)

        thresh_raw = _first_non_empty(r, THRESHOLD_COLUMN_ALIASES)
        thresh_val = float(str(thresh_raw).replace(",", "").strip()) if thresh_raw is not None else None
        if thresh_val is not None:
            brand_thresholds[canonical_key] = thresh_val

        whs_raw = _first_non_empty(r, WAREHOUSE_COLUMN_ALIASES)
        whs_val = str(whs_raw).strip().upper() if whs_raw is not None else None
        if whs_val:
            brand_warehouses[canonical_key] = whs_val

        aliases_list: list[str] = []
        aliases_raw = r.get("Report Aliases")
        if aliases_raw:
            for alias in str(aliases_raw).split(","):
                cleaned_alias = alias.strip().upper()
                if cleaned_alias:
                    aliases_list.append(cleaned_alias)
                    alias_pairs_pending.append((cleaned_alias, pair, discount_rate, thresh_val, whs_val))

        # Any row with Discount % (flat or TIERED) or Min Sales Threshold is an active discount report brand.
        if is_tiered or discount_rate is not None or thresh_val is not None:
            missing_fields = []
            if not is_tiered and discount_rate is None:
                missing_fields.append("Discount %")
            if thresh_val is None:
                missing_fields.append("Min Sales Threshold")
            if not whs_val:
                missing_fields.append("Warehouse Code")
            if missing_fields:
                raise ValueError(
                    f"Active report brand '{canonical_key}' in BRAND_MASTER is missing required column(s): "
                    f"{missing_fields} — process aborted (fallbacks are disabled)."
                )
            assert thresh_val is not None and whs_val is not None
            group_name = aliases_list[0] if aliases_list else canonical_key
            if is_tiered:
                tiered_group_names.add(group_name)
            else:
                assert discount_rate is not None
                brand_discounts.setdefault(group_name, discount_rate)
            brand_thresholds.setdefault(group_name, thresh_val)
            brand_warehouses.setdefault(group_name, whs_val)
            canonical_count_by_group.setdefault(group_name, set()).add(canonical_key)
            bucket = group_raw_brands.setdefault(group_name, [])
            for candidate in [canonical_key, *aliases_list]:
                if candidate not in bucket:
                    bucket.append(candidate)

    # Register aliases without overwriting any canonical Brand Name lookup (e.g. MERITOR vs MERITOR CLUTCH)
    for cleaned_alias, pair, discount_rate, thresh_val, whs_val in alias_pairs_pending:
        brand_lookup.setdefault(cleaned_alias, pair)
        if discount_rate is not None:
            brand_discounts.setdefault(cleaned_alias, discount_rate)
        if thresh_val is not None:
            brand_thresholds.setdefault(cleaned_alias, thresh_val)
        if whs_val:
            brand_warehouses.setdefault(cleaned_alias, whs_val)

    if not brand_lookup:
        raise ValueError(f"BRAND_MASTER in '{source_desc}' yielded no active Brand -> ItemCode rows.")
    if not group_raw_brands:
        raise ValueError(
            f"BRAND_MASTER in '{source_desc}' has no brands configured with 'Discount %' & 'Min Sales Threshold' — process aborted."
        )

    has_brand_tiers_tab = "BRAND_TIERS" in tables and bool(tables["BRAND_TIERS"])
    parsed_tiers_by_group = _parse_brand_tiers_tab(tables, source_desc)

    for tiered_group in sorted(tiered_group_names):
        if tiered_group not in parsed_tiers_by_group:
            raise ValueError(
                f"Brand '{tiered_group}' has Discount % = 'TIERED' in BRAND_MASTER, "
                f"but no active rows exist for it in BRAND_TIERS of '{source_desc}' — "
                "process aborted (fallbacks are disabled)."
            )
        tiers = parsed_tiers_by_group[tiered_group]
        min_tier_sales = tiers[0].min_sales
        master_thresh = brand_thresholds[tiered_group]
        if abs(min_tier_sales - master_thresh) > 1e-6:
            raise ValueError(
                f"Tiered brand '{tiered_group}' lowest Min Net Sales in BRAND_TIERS ({min_tier_sales:g}) "
                f"does not match BRAND_MASTER Min Sales Threshold ({master_thresh:g}) — "
                "update Google Sheets so both thresholds agree."
            )

    for tier_group in sorted(parsed_tiers_by_group):
        if tier_group not in tiered_group_names:
            raise ValueError(
                f"BRAND_TIERS defines active rules for '{tier_group}', but BRAND_MASTER does not "
                f"configure '{tier_group}' with Discount % = 'TIERED' — process aborted."
            )

    # Reject mixed flat + TIERED brands inside the same Report Group
    for group_name in tiered_group_names:
        if any(rb in brand_discounts for rb in group_raw_brands.get(group_name, ())):
            raise ValueError(
                f"Report group '{group_name}' mixes flat Discount % and TIERED brands in BRAND_MASTER — process aborted."
            )

    brand_tiers: dict[str, tuple[BrandDiscountTier, ...]] = {}
    brand_allowed_inv_discs: dict[str, tuple[float, ...]] = {}
    for group_name, tiers in parsed_tiers_by_group.items():
        allowed_all = tuple(
            dict.fromkeys(
                r
                for t in tiers
                if t.net_existing_disc
                for r in t.allowed_inv_disc_rates
            )
        )
        all_keys = [group_name, *group_raw_brands.get(group_name, ())]
        for key in all_keys:
            brand_tiers.setdefault(key, tiers)
            if allowed_all:
                brand_allowed_inv_discs.setdefault(key, allowed_all)
    for tkey in tiered_brand_keys:
        if tkey in brand_discounts:
            brand_discounts.pop(tkey, None)

    report_brand_groups: tuple[tuple[str, tuple[str, ...]], ...] = tuple(
        (g, tuple(group_raw_brands[g])) for g in sorted(group_raw_brands.keys())
    )
    multi_brand_groups = frozenset(
        g for g, canonicals in canonical_count_by_group.items() if len(canonicals) > 1
    )

    settings_map: dict[str, Any] = {}
    for opt_tab in ("SAP_SETTINGS", "SETTINGS"):
        for row in _extract_table_dicts(tables[opt_tab], opt_tab, ("Setting Key", "Value")):
            raw_key = row.get("Setting Key")
            if raw_key is None or str(raw_key).strip() == "":
                continue
            settings_map[str(raw_key).strip().upper()] = row.get("Value")

    # Strict no-fallback check: abort immediately if ANY forbidden fallback key is populated
    active_fallbacks = [
        k for k in FORBIDDEN_FALLBACK_KEYS
        if settings_map.get(k) is not None and str(settings_map.get(k)).strip() != ""
    ]
    if active_fallbacks:
        raise ValueError(
            f"Forbidden fallback key(s) set in Google Sheets SETTINGS/SAP_SETTINGS: {active_fallbacks} — "
            "process aborted. Remove fallback keys and configure per-brand values in BRAND_MASTER."
        )

    def _require_setting_str(key: str) -> str:
        val = settings_map.get(key)
        if val is None or str(val).strip() == "":
            raise ValueError(
                f"Required setting '{key}' is missing/blank in Google Sheets SETTINGS/SAP_SETTINGS "
                "(fallbacks are disabled)."
            )
        return str(val).strip()

    def _parse_required_rate_tuple(key: str) -> tuple[float, ...]:
        raw_val = settings_map.get(key)
        if raw_val is None or str(raw_val).strip() == "":
            raise ValueError(
                f"Required setting '{key}' is missing/blank in Google Sheets SETTINGS "
                "(set to 'NONE' to disable cash discount gross-up; fallbacks are disabled)."
            )
        return _parse_rate_tuple_value(raw_val, context=f"SETTINGS[{key}]")

    vat_div_raw = settings_map.get("VAT_DIVISOR")
    vat_pct_raw = settings_map.get("VAT_PERCENT")
    if vat_div_raw is not None and str(vat_div_raw).strip() != "":
        vat_divisor = Decimal(str(vat_div_raw).strip())
    elif vat_pct_raw is not None and str(vat_pct_raw).strip() != "":
        vat_divisor = Decimal("1") + parse_discount_rate(vat_pct_raw)
    else:
        raise ValueError(
            "Required setting 'VAT_PERCENT' (or 'VAT_DIVISOR') is missing/blank in SAP_SETTINGS (fallbacks disabled)."
        )

    sap_series = int(float(_require_setting_str("SAP_SERIES")))
    doc_type = _require_setting_str("DOC_TYPE")
    comments = _require_setting_str("COMMENTS")
    tax_code = _require_setting_str("TAX_CODE")
    costing_code_3 = _require_setting_str("COSTING_CODE_3")
    num_at_card_tag = _require_setting_str("NUM_AT_CARD_TAG")
    cash_discount_rates = _parse_required_rate_tuple("CASH_DISCOUNT_RATES")

    def _extract_code_list_from_tab(
        tab_name: str,
        col_candidates: tuple[str, ...],
        default_reason: str,
    ) -> tuple[tuple[str, ...], dict[str, str]]:
        tab_rows = tables.get(tab_name)
        if not tab_rows:
            raise ValueError(f"Required tab '{tab_name}' missing in '{source_desc}' (fallbacks disabled).")
        header_idx_tab: int | None = None
        tab_header: list[str] = []
        for idx, row in enumerate(tab_rows[:5]):
            cleaned = [str(c).strip() if c is not None else "" for c in row]
            if any(col in cleaned for col in col_candidates):
                header_idx_tab = idx
                tab_header = cleaned
                break
        if header_idx_tab is None:
            raise ValueError(
                f"Master tab '{tab_name}' missing required header column: one of {list(col_candidates)}"
            )
        code_col_idx = next(i for i, h in enumerate(tab_header) if h in col_candidates)
        active_col_idx = next((i for i, h in enumerate(tab_header) if h == "Active"), None)
        reason_col_idx = next((i for i, h in enumerate(tab_header) if h == "Reason"), None)
        extracted: list[str] = []
        reasons: dict[str, str] = {}
        seen_codes: set[str] = set()
        for row in tab_rows[header_idx_tab + 1:]:
            if not row or all(v is None or str(v).strip() == "" for v in row):
                continue
            raw_code = row[code_col_idx] if code_col_idx < len(row) else None
            if raw_code is None or str(raw_code).strip() == "":
                continue
            if active_col_idx is not None:
                active_val = row[active_col_idx] if active_col_idx < len(row) else None
                if not _is_active_flag(active_val):
                    continue
            cleaned_code = str(raw_code).strip().upper()
            raw_reason = row[reason_col_idx] if (reason_col_idx is not None and reason_col_idx < len(row)) else None
            reason_text = str(raw_reason).strip() if (raw_reason is not None and str(raw_reason).strip()) else default_reason
            if cleaned_code not in seen_codes:
                seen_codes.add(cleaned_code)
                extracted.append(cleaned_code)
                reasons[cleaned_code] = reason_text
        return tuple(extracted), reasons

    excluded_customers, excluded_customer_reasons = _extract_code_list_from_tab(
        "EXCLUDED_CUSTOMERS", ("Customer Code", "Cus.code", "CardCode", "CustomerCode"), "Excluded Customer"
    )
    excluded_reps, excluded_rep_reasons = _extract_code_list_from_tab(
        "EXCLUDED_SPO", ("Rep Code", "Rep", "SPO Code", "RepCode"), "Excluded SPO"
    )

    return MasterConfig(
        rep_map=rep_map,
        brand_lookup=brand_lookup,
        master_source=source_desc,
        brand_discounts=brand_discounts,
        brand_thresholds=brand_thresholds,
        brand_warehouses=brand_warehouses,
        report_brand_groups=report_brand_groups,
        multi_brand_groups=multi_brand_groups,
        cash_discount_rates=cash_discount_rates,
        excluded_customers=excluded_customers,
        excluded_reps=excluded_reps,
        excluded_customer_reasons=excluded_customer_reasons,
        excluded_rep_reasons=excluded_rep_reasons,
        vat_divisor=vat_divisor,
        doc_type=doc_type,
        comments=comments,
        sap_series=sap_series,
        warehouse_code="",
        tax_code=tax_code,
        costing_code_3=costing_code_3,
        costing_code_5="",
        num_at_card_tag=num_at_card_tag,
        has_settings_tab=True,
        has_sap_settings_tab=True,
        has_excluded_customers_tab=True,
        has_excluded_spo_tab=True,
        brand_tiers=brand_tiers,
        brand_allowed_inv_discs=brand_allowed_inv_discs,
        has_brand_tiers_tab=has_brand_tiers_tab,
    )


def load_master_from_google_sheets(
    spreadsheet_id: str,
    reauth: bool = False,
) -> MasterConfig:
    """Load MasterConfig live via Google Sheets API v4."""
    tables, source_desc = fetch_google_sheet_tables(spreadsheet_id, reauth=reauth)
    return build_master_config_from_tables(tables, source_desc)


def fetch_report_rules(
    sheet_id: str | None = None,
    reauth: bool = False,
    excel_master: Path | str | None = None,
) -> dict[str, Any]:
    """Fetch all brand groups, discounts, thresholds, tiers, warehouses, exclusions, and SAP settings."""
    _load_env_file()
    excel_path = Path(excel_master).expanduser().resolve() if excel_master else None
    cfg = _load_master_config(sheet_id=sheet_id, excel_master=excel_path, reauth=reauth)
    return {
        "brand_groups": [(g, list(brands)) for g, brands in cfg.report_brand_groups],
        "multi_brand_groups": set(cfg.multi_brand_groups),
        "brand_rates": {brand: float(rate) for brand, rate in cfg.brand_discounts.items()},
        "brand_thresholds": dict(cfg.brand_thresholds),
        "brand_warehouses": dict(cfg.brand_warehouses),
        "brand_tiers": {
            brand: [
                {
                    "min_sales": t.min_sales,
                    "target_rate": float(t.target_rate),
                    "net_existing_disc": t.net_existing_disc,
                    "allowed_inv_disc_rates": list(t.allowed_inv_disc_rates),
                }
                for t in tiers
            ]
            for brand, tiers in cfg.brand_tiers.items()
        },
        "brand_allowed_inv_discs": {
            brand: list(rates) for brand, rates in cfg.brand_allowed_inv_discs.items()
        },
        "has_brand_tiers_tab": cfg.has_brand_tiers_tab,
        "cash_discount_rates": cfg.cash_discount_rates,
        "excluded_customers": cfg.excluded_customers,
        "excluded_reps": cfg.excluded_reps,
        "excluded_customer_reasons": dict(cfg.excluded_customer_reasons),
        "excluded_rep_reasons": dict(cfg.excluded_rep_reasons),
        "vat_divisor": float(cfg.vat_divisor),
        "has_settings_tab": cfg.has_settings_tab,
        "has_sap_settings_tab": cfg.has_sap_settings_tab,
        "has_excluded_customers_tab": cfg.has_excluded_customers_tab,
        "has_excluded_spo_tab": cfg.has_excluded_spo_tab,
        "source_desc": cfg.master_source,
    }


def fetch_brand_discount_rates(
    sheet_id: str | None = None,
    reauth: bool = False,
) -> tuple[dict[str, float], str]:
    """Fetch per-brand Discount % ratios (e.g. {'GABRIEL': 0.10}) live from Google Sheets."""
    rules = fetch_report_rules(sheet_id=sheet_id, reauth=reauth)
    return rules["brand_rates"], rules["source_desc"]


def load_master_from_excel(master_path: Path) -> MasterConfig:
    """Load MasterConfig from an explicit offline Excel workbook (--excel-master)."""
    if not master_path.is_file():
        raise FileNotFoundError(f"Excel master file not found: {master_path}")
    wb = openpyxl.load_workbook(master_path, read_only=True, data_only=True)
    try:
        tables = {
            tab: [list(r) for r in wb[tab].iter_rows(values_only=True)]
            for tab in (*MASTER_TABS, *OPTIONAL_SETTINGS_TABS)
            if tab in wb.sheetnames
        }
        return build_master_config_from_tables(tables, f"Excel ({master_path})")
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# Parsing & lookup helpers
# ---------------------------------------------------------------------------

def round_half_up(value: Decimal, places: int = 2) -> Decimal:
    """Round Decimal using Excel ROUND semantics (half away from zero)."""
    quantizer = Decimal("1").scaleb(-places)
    return value.quantize(quantizer, rounding=ROUND_HALF_UP)


def format_discount_percent(add_dis: Decimal) -> str:
    """Format decimal rate (e.g. 0.1 -> '10%', 0.075 -> '7.5%')."""
    pct = (add_dis * Decimal("100")).normalize()
    if pct == pct.to_integral_value():
        return f"{int(pct)}%"
    return f"{pct:f}%"


def resolve_brand_master(raw_brand: str, master_config: MasterConfig) -> tuple[str, str]:
    """Map report brand label (e.g. 'GABRIEL', 'LEYPARTS') to (ItemCode, CostingCode) from live master."""
    normalized = raw_brand.strip().upper()
    if normalized not in master_config.brand_lookup:
        raise ValueError(
            f"Unknown brand '{raw_brand}' — add it to BRAND_MASTER in {master_config.master_source}."
        )
    return master_config.brand_lookup[normalized]


def to_cost_center_customer(cus_code: str) -> str:
    """Convert SAP BP CardCode ('DSCA13359') to Dimension-4 Cost Center ('DSA13359')."""
    cleaned = cus_code.strip().upper()
    if cleaned.startswith(("DSCA", "DSCE", "DSCT")):
        return "DS" + cleaned[3:]
    return cleaned


def detect_report_file(explicit_path: str | None) -> Path:
    """Locate the input Brandwise Discount Report workbook."""
    if explicit_path:
        path = Path(explicit_path).expanduser().resolve()
        if not path.is_file():
            raise FileNotFoundError(f"Input file not found: {path}")
        return path

    candidates: list[Path] = []
    for folder in _search_dirs(Path.cwd(), PROJECT_ROOT / "reports", PROJECT_ROOT, SCRIPT_DIR):
        for pattern in (
            "* - BRAND DISCOUNT REPORT - *.xlsx",
            "DSL - BRANDWISE DISCOUNT REPORT - *.xlsx",
        ):
            for p in folder.glob(pattern):
                if p.name.startswith("~$"):
                    continue
                candidates.append(p)

    if not candidates:
        raise FileNotFoundError(
            "No '* - BRAND DISCOUNT REPORT - *.xlsx' file found in current directory or reports/. "
            "Pass --input <path> explicitly."
        )

    candidates.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidates[0]


def parse_posting_date(date_arg: str | None, allow_prompt: bool) -> date:
    """Determine ORIN DocDate/DocDueDate/TaxDate (default today, optional override/prompt)."""
    if date_arg:
        return datetime.strptime(date_arg.strip(), "%Y-%m-%d").date()

    today = date.today()
    if allow_prompt and sys.stdin.isatty():
        raw = input(
            f"Posting Date (YYYY-MM-DD) [Enter for today {today.isoformat()}]: "
        ).strip()
        if raw:
            return datetime.strptime(raw, "%Y-%m-%d").date()
    return today


def extract_report_month(wb: openpyxl.Workbook, workbook_path: Path) -> str:
    """Extract uppercase month name (e.g. 'OCTOBER') from report banner or filename."""
    month_pattern = re.compile(
        r"\b(JANUARY|FEBRUARY|MARCH|APRIL|MAY|JUNE|JULY|AUGUST|SEPTEMBER|OCTOBER|NOVEMBER|DECEMBER)\b",
        re.IGNORECASE,
    )
    candidate_sheets = [
        s for s in wb.sheetnames if s not in NON_DETAIL_SHEETS and not s.endswith(" SALE")
    ]
    if "ADD DIS" in wb.sheetnames:
        candidate_sheets.append("ADD DIS")
    for sheet_name in candidate_sheets:
        title = wb[sheet_name].cell(1, 1).value
        if isinstance(title, str):
            match = month_pattern.search(title)
            if match:
                return match.group(1).upper()

    match = month_pattern.search(workbook_path.stem)
    if match:
        return match.group(1).upper()

    raise ValueError(
        "Could not detect report month name from workbook headers or filename."
    )


def extract_report_rep_codes(wb: openpyxl.Workbook) -> dict[str, int]:
    """Read Rep -> SPO Code hints from raw sales details tab for diagnostics or optional fallback."""
    hints: dict[str, int] = {}
    raw_sheet_name = "DSL Sales Details - Spares" if "DSL Sales Details - Spares" in wb.sheetnames else None
    if not raw_sheet_name:
        return hints

    ws = wb[raw_sheet_name]
    rows_iter = ws.iter_rows(values_only=True)
    try:
        header = [str(c).strip() if c is not None else "" for c in next(rows_iter)]
    except StopIteration:
        return hints

    rep_col = next((header.index(c) for c in ("Rep.", "Rep") if c in header), None)
    spo_col = header.index("SPO Code") if "SPO Code" in header else None
    if rep_col is None or spo_col is None:
        return hints

    for row in rows_iter:
        rep_val = row[rep_col]
        spo_val = row[spo_col]
        if rep_val is not None and spo_val is not None:
            rep_key = str(rep_val).strip().upper()
            try:
                hints.setdefault(rep_key, int(spo_val))
            except (TypeError, ValueError):
                continue
    return hints


def build_rep_lookup(
    wb: openpyxl.Workbook,
    master_config: MasterConfig,
    allow_report_fallback: bool = False,
) -> tuple[dict[str, int], dict[str, int], dict[str, int]]:
    """Use live master SPO_CODES and optionally collect raw sales sheet hints when fallback is enabled."""
    rep_map = dict(master_config.rep_map)
    if not allow_report_fallback and rep_map:
        return rep_map, {}, {}
    hints = extract_report_rep_codes(wb)
    supplemented: dict[str, int] = {}
    if allow_report_fallback:
        for rep_key, spo_int in hints.items():
            if rep_key not in rep_map:
                rep_map[rep_key] = spo_int
                supplemented[rep_key] = spo_int
    return rep_map, supplemented, hints


def _to_decimal(val: Any) -> Decimal | None:
    """Convert numeric cell value to Decimal cleanly, returning None if non-numeric/formula."""
    if val is None:
        return None
    if isinstance(val, str):
        stripped = val.strip()
        if not stripped or stripped.startswith("="):
            return None
        return Decimal(stripped)
    if isinstance(val, Decimal):
        return val
    return Decimal(str(val))


def _resolve_gross_amount(
    rf: tuple[Any, ...],
    rv: tuple[Any, ...],
    col: dict[str, int],
    cash_discount_rates: tuple[float, ...] = (),
) -> Decimal | None:
    """Resolve GROSS AMNT numerically, evaluating uncached Excel formulas from INVOICE AMNT WITH VAT."""
    gross = _to_decimal(rv[col["GROSS AMNT"]]) or _to_decimal(rf[col["GROSS AMNT"]])
    if gross is not None:
        return gross

    inv_col = col.get("INVOICE AMNT WITH VAT")
    if inv_col is None:
        return None
    inv_val = _to_decimal(rv[inv_col]) or _to_decimal(rf[inv_col])
    if inv_val is None:
        return None

    disc_col = col.get("Discount%")
    disc_pct = Decimal("0")
    if disc_col is not None:
        raw_disc = _to_decimal(rv[disc_col]) or _to_decimal(rf[disc_col])
        if raw_disc is not None:
            disc_pct = raw_disc

    cash_dec = {Decimal(str(r)) for r in cash_discount_rates}
    if disc_pct in cash_dec:
        return inv_val / (Decimal("100") - disc_pct) * Decimal("100")
    return inv_val


def parse_brand_sheet(
    ws_formulas: openpyxl.worksheet.worksheet.Worksheet,
    ws_values: openpyxl.worksheet.worksheet.Worksheet | None,
    fixed_brand: str | None,
    cash_discount_rates: tuple[float, ...] = (),
    brand_allowed_inv_discs: dict[str, tuple[float, ...]] | None = None,
) -> list[DiscountSourceRow]:
    """Parse one brand detail sheet (e.g. 'GABRIEL', 'LEYPARTS', 'MERITOR') into DiscountSourceRows."""
    rows_f = list(ws_formulas.iter_rows(values_only=True))
    rows_v = list(ws_values.iter_rows(values_only=True)) if ws_values else rows_f
    if len(rows_f) < 4 or not rows_f[2]:
        return []

    header = [str(c).strip() if c is not None else "" for c in rows_f[2]]
    required = ["Cus.code", "Cus.name", "Docnum", "Rep", "GROSS AMNT", "ADD DIS", "ADD VALUE"]
    if fixed_brand is None:
        required.append("BRAND")

    missing = [col for col in required if col not in header]
    if missing:
        raise ValueError(f"Sheet '{ws_formulas.title}' missing expected columns: {missing}")

    col = {name: header.index(name) for name in required}
    for opt_col in ("INVOICE AMNT WITH VAT", "Discount%"):
        if opt_col in header:
            col[opt_col] = header.index(opt_col)

    parsed: list[DiscountSourceRow] = []

    for row_idx in range(3, len(rows_f)):
        rf = rows_f[row_idx]
        rv = rows_v[row_idx] if row_idx < len(rows_v) else rf
        if not rf or all(v is None for v in rf):
            continue

        cus_raw = rf[col["Cus.code"]]
        if cus_raw is None or str(cus_raw).strip().lower() == "grand total":
            continue

        docnum_raw = rf[col["Docnum"]]
        if docnum_raw is None:
            continue

        raw_brand_cell = fixed_brand if fixed_brand is not None else rf[col["BRAND"]]
        if raw_brand_cell is None or str(raw_brand_cell).strip() == "":
            continue
        brand = str(raw_brand_cell).strip().upper()

        effective_gross_rates = tuple(
            dict.fromkeys((*cash_discount_rates, *(brand_allowed_inv_discs or {}).get(brand, ())))
        )

        add_dis = _to_decimal(rv[col["ADD DIS"]]) or _to_decimal(rf[col["ADD DIS"]])
        gross_amnt = _resolve_gross_amount(rf, rv, col, cash_discount_rates=effective_gross_rates)
        add_value = _to_decimal(rv[col["ADD VALUE"]])
        if add_value is None:
            if gross_amnt is None or add_dis is None:
                raise ValueError(
                    f"Missing numeric GROSS AMNT / ADD DIS at {ws_formulas.title} row {row_idx + 1}"
                )
            add_value = gross_amnt * add_dis

        if add_dis is None or add_value == 0:
            continue

        parsed.append(
            DiscountSourceRow(
                cus_code=str(cus_raw).strip().upper(),
                cus_name=str(rf[col["Cus.name"]]).strip(),
                docnum=int(docnum_raw),
                rep=str(rf[col["Rep"]]).strip().upper(),
                add_dis=add_dis,
                add_value=add_value,
                brand=brand,
                source_sheet=ws_formulas.title,
                gross_amnt=gross_amnt,
            )
        )
    return parsed


# ---------------------------------------------------------------------------
# DTW record construction
# ---------------------------------------------------------------------------

def _build_orin_row(
    seq_num: int,
    posting_date: date,
    cus_code: str,
    num_at_card: str,
    slp_code: int,
    docnum: int,
    master_config: MasterConfig,
) -> list[Any]:
    row: list[Any] = [None] * len(ORIN_HEADERS_R1)
    row[ORIN_IDX["DocNum"]] = seq_num
    row[ORIN_IDX["DocType"]] = master_config.doc_type
    row[ORIN_IDX["DocDate"]] = posting_date
    row[ORIN_IDX["DocDueDate"]] = posting_date
    row[ORIN_IDX["CardCode"]] = cus_code
    row[ORIN_IDX["NumAtCard"]] = num_at_card
    row[ORIN_IDX["Comments"]] = master_config.comments
    row[ORIN_IDX["JournalMemo"]] = master_config.comments
    row[ORIN_IDX["SalesPersonCode"]] = slp_code
    row[ORIN_IDX["Series"]] = master_config.sap_series
    row[ORIN_IDX["TaxDate"]] = posting_date
    row[ORIN_IDX["U_DSL_ORDR_01"]] = cus_code
    row[ORIN_IDX["U_DSL_ORIN_01"]] = docnum
    return row


def _build_rin1_row(
    seq_num: int,
    item_code: str,
    wo_rounded: Decimal,
    costing_code_1: str,
    rep: str,
    costing_code_4: str,
    master_config: MasterConfig,
    warehouse_code: str,
) -> list[Any]:
    eff_whs = (warehouse_code or "").strip().upper()
    if not eff_whs:
        raise ValueError(
            "Warehouse Code is required per brand from BRAND_MASTER (fallback warehouse codes are disabled)."
        )
    row: list[Any] = [None] * len(RIN1_HEADERS_R1)
    row[RIN1_IDX["ParentKey"]] = seq_num
    row[RIN1_IDX["LineNum"]] = 0
    row[RIN1_IDX["ItemCode"]] = item_code
    row[RIN1_IDX["Quantity"]] = 1
    row[RIN1_IDX["DiscountPercent"]] = 0
    row[RIN1_IDX["WarehouseCode"]] = eff_whs
    row[RIN1_IDX["TaxCode"]] = master_config.tax_code
    row[RIN1_IDX["UnitPrice"]] = float(wo_rounded)
    row[RIN1_IDX["COGSCostingCode"]] = costing_code_1
    row[RIN1_IDX["COGSCostingCode2"]] = rep
    row[RIN1_IDX["COGSCostingCode3"]] = master_config.costing_code_3
    row[RIN1_IDX["COGSCostingCode4"]] = costing_code_4
    row[RIN1_IDX["COGSCostingCode5"]] = eff_whs
    return row


def build_dtw_records(
    source_rows: list[DiscountSourceRow],
    month_label: str,
    posting_date: date,
    master_config: MasterConfig,
    rep_map: dict[str, int] | None = None,
    rep_hints: dict[str, int] | None = None,
) -> list[ConvertedRecord]:
    """Sort by (Cus.name, Docnum) and transform rows into ORIN + RIN1 records."""
    effective_rep_map = rep_map if rep_map is not None else master_config.rep_map
    sorted_rows = sorted(
        source_rows,
        key=lambda r: (r.cus_name, r.docnum, r.brand),
    )

    month_suffix = f"  {master_config.num_at_card_tag} {month_label.upper()}"
    records: list[ConvertedRecord] = []

    for seq_num, src in enumerate(sorted_rows, start=1):
        if src.rep not in effective_rep_map:
            hint_msg = (
                f" (report DSL Sales Details - Spares has SPO Code={rep_hints[src.rep]})"
                if rep_hints and src.rep in rep_hints
                else ""
            )
            raise ValueError(
                f"Unknown Sales Rep '{src.rep}' on Docnum {src.docnum} ({src.source_sheet}){hint_msg}. "
                f"Add it to SPO_CODES in {master_config.master_source}."
            )

        slp_code = effective_rep_map[src.rep]
        item_code, costing_code_1 = resolve_brand_master(src.brand, master_config)
        costing_code_4 = to_cost_center_customer(src.cus_code)

        brand_key = src.brand.strip().upper()
        sheet_rate = master_config.brand_discounts.get(brand_key)
        tier_rules = master_config.brand_tiers.get(brand_key)
        if sheet_rate is not None:
            effective_add_dis = sheet_rate
            if src.gross_amnt is not None and src.add_value != 0:
                effective_add_value = src.gross_amnt * effective_add_dis
            else:
                effective_add_value = src.add_value
        elif tier_rules:
            valid_rates: set[Decimal] = set()
            for t in tier_rules:
                valid_rates.add(round_half_up(t.target_rate, 6))
                if t.net_existing_disc:
                    for inv_r in t.allowed_inv_disc_rates:
                        netted = t.target_rate - (Decimal(str(inv_r)) / Decimal("100"))
                        if netted > Decimal("0"):
                            valid_rates.add(round_half_up(netted, 6))
            rounded_src_rate = round_half_up(src.add_dis, 6)
            if rounded_src_rate not in valid_rates:
                expected_str = ", ".join(format_discount_percent(v) for v in sorted(valid_rates))
                raise ValueError(
                    f"Unexpected ADD DIS rate {format_discount_percent(src.add_dis)} on Docnum {src.docnum} "
                    f"({src.source_sheet}) for tiered brand '{src.brand}'. "
                    f"Allowed rates from BRAND_TIERS: [{expected_str}]."
                )
            effective_add_dis = rounded_src_rate.normalize()
            effective_add_value = (
                src.gross_amnt * effective_add_dis
                if (src.gross_amnt is not None and src.add_value != 0)
                else src.add_value
            )
        else:
            effective_add_dis = src.add_dis
            effective_add_value = src.add_value

        pct_str = format_discount_percent(effective_add_dis)
        doc_pct_text = f"{src.docnum} {pct_str}"
        num_at_card = f"{doc_pct_text}{month_suffix}"

        wo_raw = effective_add_value / master_config.vat_divisor
        wo_rounded = round_half_up(wo_raw, 2)

        orin_row = _build_orin_row(
            seq_num=seq_num,
            posting_date=posting_date,
            cus_code=src.cus_code,
            num_at_card=num_at_card,
            slp_code=slp_code,
            docnum=src.docnum,
            master_config=master_config,
        )
        brand_whs = master_config.brand_warehouses.get(src.brand.strip().upper())
        if not brand_whs:
            raise ValueError(
                f"Missing 'Warehouse Code' for brand '{src.brand}' on Docnum {src.docnum} ({src.source_sheet}). "
                f"Add its Warehouse Code in BRAND_MASTER in {master_config.master_source} "
                "(fallback warehouse codes are disabled — process aborted)."
            )
        rin1_row = _build_rin1_row(
            seq_num=seq_num,
            item_code=item_code,
            wo_rounded=wo_rounded,
            costing_code_1=costing_code_1,
            rep=src.rep,
            costing_code_4=costing_code_4,
            master_config=master_config,
            warehouse_code=brand_whs,
        )

        records.append(
            ConvertedRecord(
                seq_num=seq_num,
                cus_code=src.cus_code,
                cus_name=src.cus_name,
                docnum=src.docnum,
                add_dis=effective_add_dis,
                doc_pct_text=doc_pct_text,
                month_suffix_text=month_suffix,
                num_at_card=num_at_card,
                rep=src.rep,
                slp_code=slp_code,
                add_value=effective_add_value,
                wo_raw=wo_raw,
                wo_rounded=wo_rounded,
                brand=src.brand,
                item_code=item_code,
                costing_code_1=costing_code_1,
                costing_code_4=costing_code_4,
                orin_row=orin_row,
                rin1_row=rin1_row,
            )
        )

    return records


# ---------------------------------------------------------------------------
# Output writers
# ---------------------------------------------------------------------------

def _percent_excel_format(rate: Decimal) -> str:
    """Use whole percent format when exact integer percent, else decimal percent."""
    pct = (rate * Decimal("100")).normalize()
    if pct == pct.to_integral_value():
        return "0%"
    return "0.0%"


def _strip_wrap_text(alignment: Alignment | None) -> Alignment | None:
    """Return a copy of Alignment with wrap_text cleared (preserving all other attributes)."""
    if not alignment or not alignment.wrap_text:
        return alignment
    return Alignment(
        horizontal=alignment.horizontal,
        vertical=alignment.vertical,
        textRotation=alignment.textRotation,
        wrapText=None,
        shrinkToFit=alignment.shrinkToFit,
        indent=alignment.indent,
        relativeIndent=alignment.relativeIndent,
        justifyLastLine=alignment.justifyLastLine,
        readingOrder=alignment.readingOrder,
    )


def disable_workbook_wrap_text(wb: openpyxl.Workbook) -> None:
    """Clear inherited wrapText=1 from workbook named styles and alignment table (e.g. APEX exports)."""
    for named_style in getattr(wb, "_named_styles", ()):
        if getattr(named_style, "alignment", None) and named_style.alignment.wrap_text:
            named_style.alignment = _strip_wrap_text(named_style.alignment)

    alignments = getattr(wb, "_alignments", None)
    if alignments is not None:
        wb._alignments = IndexedList(_strip_wrap_text(al) for al in alignments)


def _write_working_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    records: list[ConvertedRecord],
) -> None:
    """Populate Working Table sheet ('Sheet') with header on row 1."""
    headers = [
        "Cus.code", "Cus.name", "Docnum", "ADD DIS", "Invoice & %",
        "Month Tag", "NumAtCard", "Rep", "SlpCode", "ADD VALUE",
        "W/O", "W/O (Rounded)", "Brand", "ItemCode", "Brand Code",
    ]
    header_fill = PatternFill("solid", fgColor="1F4E3D")
    header_font = Font(bold=True, color="FFFFFF")

    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=text)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    min_widths = [12, 34, 11, 10, 14, 24, 34, 8, 9, 14, 14, 14, 14, 12, 11]
    col_max_lens = [len(h) for h in headers]

    acct_fmt = '#,##0.00'
    for row_offset, rec in enumerate(records, start=2):
        row_vals = [
            rec.cus_code,
            rec.cus_name,
            rec.docnum,
            float(rec.add_dis),
            rec.doc_pct_text,
            rec.month_suffix_text,
            rec.num_at_card,
            rec.rep,
            rec.slp_code,
            float(round_half_up(rec.add_value, 4)),
            float(rec.wo_raw),
            float(rec.wo_rounded),
            rec.brand,
            rec.item_code,
            rec.costing_code_1,
        ]
        for col_idx, val in enumerate(row_vals, start=1):
            c = ws.cell(row=row_offset, column=col_idx, value=val)
            if col_idx == 4:
                c.number_format = _percent_excel_format(rec.add_dis)
                disp_len = len(format_discount_percent(rec.add_dis))
            elif col_idx in (10, 11, 12):
                c.number_format = acct_fmt
                disp_len = len(f"{val:,.2f}")
            else:
                disp_len = len(str(val)) if val is not None else 0
            if disp_len > col_max_lens[col_idx - 1]:
                col_max_lens[col_idx - 1] = disp_len

    for col_idx, (min_w, max_len) in enumerate(zip(min_widths, col_max_lens), start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = max(min_w, max_len + 2)
    ws.freeze_panes = "A2"


def _write_dtw_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    headers_r1: tuple[str, ...],
    headers_r2: tuple[str, ...],
    data_rows: list[list[Any]],
    date_cols: frozenset[int] = frozenset(),
    text_cols: frozenset[int] = frozenset(),
) -> None:
    """Populate SAP B1 DTW sheet (H or D) with 2 header rows and exact column alignment."""
    ws.append(list(headers_r1))
    ws.append(list(headers_r2))
    col_max_lens = [
        max(len(str(h1)), len(str(h2)))
        for h1, h2 in zip_longest(headers_r1, headers_r2, fillvalue="")
    ]
    for r_idx, row in enumerate(data_rows, start=3):
        ws.append(row)
        for c_idx in date_cols:
            ws.cell(row=r_idx, column=c_idx + 1).number_format = "yyyymmdd"
        for c_idx in text_cols:
            ws.cell(row=r_idx, column=c_idx + 1).number_format = "@"
        for c_idx, val in enumerate(row):
            if val is None or c_idx >= len(col_max_lens):
                continue
            val_len = 8 if c_idx in date_cols else len(str(val))
            if val_len > col_max_lens[c_idx]:
                col_max_lens[c_idx] = val_len

    for c_idx, max_len in enumerate(col_max_lens, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(c_idx)].width = max(max_len + 2, 9)


def _populate_dtw_sheets(
    wb: openpyxl.Workbook,
    records: list[ConvertedRecord],
    insert_after: str | None = None,
) -> None:
    """Create (or replace) visible Sheet, H, D tabs positioned after ``insert_after``."""
    disable_workbook_wrap_text(wb)

    for existing in (WORKING_SHEET_NAME, "Sheet1", "H", "D"):
        if existing in wb.sheetnames:
            del wb[existing]

    if insert_after and insert_after in wb.sheetnames:
        base_idx = wb.sheetnames.index(insert_after) + 1
    else:
        base_idx = len(wb.sheetnames)

    ws_work = wb.create_sheet(WORKING_SHEET_NAME, index=base_idx)
    ws_work.views.sheetView[0].showGridLines = True
    _write_working_sheet(ws_work, records)

    ws_h = wb.create_sheet("H", index=base_idx + 1)
    ws_h.views.sheetView[0].showGridLines = True
    _write_dtw_sheet(
        ws=ws_h,
        headers_r1=ORIN_HEADERS_R1,
        headers_r2=ORIN_HEADERS_R2,
        data_rows=[r.orin_row for r in records],
        date_cols=ORIN_DATE_COLS,
        text_cols=frozenset({ORIN_IDX["NumAtCard"], ORIN_IDX["U_DSL_ORIN_01"]}),
    )

    ws_d = wb.create_sheet("D", index=base_idx + 2)
    ws_d.views.sheetView[0].showGridLines = True
    _write_dtw_sheet(
        ws=ws_d,
        headers_r1=RIN1_HEADERS_R1,
        headers_r2=RIN1_HEADERS_R2,
        data_rows=[r.rin1_row for r in records],
    )


def write_excel_workbook(
    output_path: Path,
    records: list[ConvertedRecord],
) -> None:
    """Write standalone workbook containing Sheet / H / D."""
    wb = openpyxl.Workbook()
    default_sheet = wb.active
    _populate_dtw_sheets(wb, records)
    if default_sheet.title in wb.sheetnames:
        del wb[default_sheet.title]
    wb.save(output_path)


def _load_master_config(
    sheet_id: str | None = None,
    excel_master: Path | None = None,
    reauth: bool = False,
) -> MasterConfig:
    if excel_master:
        return load_master_from_excel(excel_master)
    resolved_sheet_id = extract_spreadsheet_id(sheet_id)
    return load_master_from_google_sheets(resolved_sheet_id, reauth=reauth)


def _discover_brand_sheets(
    wb: openpyxl.Workbook,
    master_config: MasterConfig,
) -> list[tuple[str, str | None]]:
    """Return active (sheet_name, fixed_brand) pairs present in ``wb`` using live BRAND_MASTER groups."""
    configured: list[tuple[str, str | None]] = []
    for group_name, raw_brands in master_config.report_brand_groups:
        if group_name in wb.sheetnames:
            fixed_brand = None if group_name in master_config.multi_brand_groups else raw_brands[0]
            configured.append((group_name, fixed_brand))
    if configured:
        return configured

    discovered: list[tuple[str, str | None]] = []
    for s in wb.sheetnames:
        if s in NON_DETAIL_SHEETS or s.endswith(" SALE"):
            continue
        ws = wb[s]
        rows_head = list(ws.iter_rows(min_row=3, max_row=3, values_only=True))
        if not rows_head or not rows_head[0]:
            continue
        hdr = [str(c).strip() if c is not None else "" for c in rows_head[0]]
        if "Cus.code" in hdr and "Docnum" in hdr and "ADD VALUE" in hdr:
            fixed_brand = None if "BRAND" in hdr else s
            discovered.append((s, fixed_brand))
    return discovered


def _extract_report_inputs_from_wb(
    wb: openpyxl.Workbook,
    input_path: Path,
    master_config: MasterConfig,
    allow_report_rep_fallback: bool,
) -> tuple[str, dict[str, int], dict[str, int], dict[str, int], list[DiscountSourceRow], dict[str, int]]:
    month_label = extract_report_month(wb, input_path)
    rep_map, supplemented_reps, rep_hints = build_rep_lookup(
        wb,
        master_config,
        allow_report_fallback=allow_report_rep_fallback,
    )

    active_sheets = _discover_brand_sheets(wb, master_config)
    if not active_sheets:
        raise ValueError(f"No brand detail sheets found in {input_path.name}")

    source_rows: list[DiscountSourceRow] = []
    sheet_counts: dict[str, int] = {}

    for sheet_name, fixed_brand in active_sheets:
        ws = wb[sheet_name]
        rows_head = list(ws.iter_rows(min_row=3, max_row=3, values_only=True))
        hdr = [str(c).strip() if c is not None else "" for c in (rows_head[0] if rows_head else ())]
        effective_fixed_brand = None if "BRAND" in hdr else fixed_brand
        rows = parse_brand_sheet(
            ws_formulas=ws,
            ws_values=None,
            fixed_brand=effective_fixed_brand,
            cash_discount_rates=master_config.cash_discount_rates,
            brand_allowed_inv_discs=master_config.brand_allowed_inv_discs,
        )
        source_rows.extend(rows)
        sheet_counts[sheet_name] = len(rows)

    if not source_rows:
        raise ValueError(f"No discount rows found in {input_path}")

    return month_label, rep_map, supplemented_reps, rep_hints, source_rows, sheet_counts


def _extract_report_inputs(
    input_path: Path,
    master_config: MasterConfig,
    allow_report_rep_fallback: bool,
) -> tuple[str, dict[str, int], dict[str, int], dict[str, int], list[DiscountSourceRow], dict[str, int]]:
    wb_formulas = openpyxl.load_workbook(input_path, read_only=True, data_only=False)
    try:
        return _extract_report_inputs_from_wb(
            wb_formulas, input_path, master_config, allow_report_rep_fallback
        )
    finally:
        wb_formulas.close()


def append_sap_dtw_sheets_to_workbook(
    report_path: str | Path,
    posting_date: date | None = None,
    sheet_id: str | None = None,
    excel_master: Path | None = None,
    allow_report_rep_fallback: bool = False,
    reauth: bool = False,
    insert_after: str | None = None,
) -> dict[str, Any]:
    """Append visible Sheet, H, D tabs right after ``insert_after`` (or active brand / ADD DIS tab)."""
    _load_env_file()
    target_path = Path(report_path).expanduser().resolve()
    effective_date = posting_date or date.today()
    master_config = _load_master_config(sheet_id=sheet_id, excel_master=excel_master, reauth=reauth)

    wb = openpyxl.load_workbook(target_path)
    try:
        month_label, rep_map, supplemented_reps, rep_hints, source_rows, sheet_counts = (
            _extract_report_inputs_from_wb(wb, target_path, master_config, allow_report_rep_fallback)
        )
        records = build_dtw_records(
            source_rows=source_rows,
            month_label=month_label,
            posting_date=effective_date,
            master_config=master_config,
            rep_map=rep_map,
            rep_hints=rep_hints,
        )
        anchor = insert_after
        if not anchor or anchor not in wb.sheetnames:
            if "ADD DIS" in wb.sheetnames:
                anchor = "ADD DIS"
            elif sheet_counts:
                anchor = next(iter(sheet_counts.keys()))
        _populate_dtw_sheets(wb, records, insert_after=anchor)
        if anchor and anchor in wb.sheetnames:
            anchor_idx = wb.sheetnames.index(anchor)
            wb.active = anchor_idx
            if wb.views:
                wb.views[0].activeTab = anchor_idx
        wb.save(target_path)
    finally:
        wb.close()

    return _build_summary_dict(
        input_path=target_path,
        output_path=target_path,
        master_config=master_config,
        supplemented_reps=supplemented_reps,
        month_label=month_label,
        posting_date=effective_date,
        sheet_counts=sheet_counts,
        records=records,
        embedded=True,
    )


def _build_summary_dict(
    input_path: Path,
    output_path: Path,
    master_config: MasterConfig,
    supplemented_reps: dict[str, int],
    month_label: str,
    posting_date: date,
    sheet_counts: dict[str, int],
    records: list[ConvertedRecord],
    embedded: bool,
) -> dict[str, Any]:
    sheet_totals: dict[str, Decimal] = {sname: Decimal("0") for sname in sheet_counts}
    # Attribute each converted record's effective add_value back to its live BRAND_MASTER Report Group
    source_sheet_by_brand: dict[str, str] = {}
    for group_name, raw_brands in master_config.report_brand_groups:
        source_sheet_by_brand[group_name.upper()] = group_name
        for rb in raw_brands:
            source_sheet_by_brand[rb.upper()] = group_name
    for rec in records:
        target_sheet = source_sheet_by_brand.get(rec.brand.upper(), rec.brand.upper())
        if target_sheet in sheet_totals:
            sheet_totals[target_sheet] += rec.add_value
        elif len(sheet_totals) == 1:
            only_key = next(iter(sheet_totals))
            sheet_totals[only_key] += rec.add_value

    docnum_counts = Counter(r.docnum for r in records)
    multi_brand_docs = {
        doc: [(r.seq_num, r.brand, float(round_half_up(r.add_value, 2))) for r in records if r.docnum == doc]
        for doc, cnt in docnum_counts.items()
        if cnt > 1
    }

    total_add_val = sum((r.add_value for r in records), Decimal("0"))
    total_wo_rounded = sum((r.wo_rounded for r in records), Decimal("0"))

    return {
        "input_path": input_path,
        "output_path": output_path,
        "embedded": embedded,
        "master_source": master_config.master_source,
        "brand_discounts_from_sheet": len(master_config.brand_discounts),
        "brand_tiers_from_sheet": len(master_config.brand_tiers),
        "has_settings_tab": master_config.has_settings_tab,
        "vat_divisor": float(master_config.vat_divisor),
        "supplemented_reps": supplemented_reps,
        "month_label": month_label,
        "posting_date": posting_date,
        "total_records": len(records),
        "unique_docnums": len(docnum_counts),
        "sheet_counts": sheet_counts,
        "sheet_totals": sheet_totals,
        "total_add_value": round_half_up(total_add_val, 2),
        "total_wo_rounded": total_wo_rounded,
        "multi_brand_docs": multi_brand_docs,
        "files": {
            "xlsx": output_path,
        },
    }


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def convert_report(
    input_path: Path,
    posting_date: date,
    output_dir: Path | None = None,
    sheet_id: str | None = None,
    excel_master: Path | None = None,
    allow_report_rep_fallback: bool = False,
    reauth: bool = False,
    separate: bool = False,
) -> dict[str, Any]:
    """Run conversion using live Google Sheets API; embeds Sheet/H/D in-place unless separate=True."""
    if not separate and output_dir is None:
        return append_sap_dtw_sheets_to_workbook(
            report_path=input_path,
            posting_date=posting_date,
            sheet_id=sheet_id,
            excel_master=excel_master,
            allow_report_rep_fallback=allow_report_rep_fallback,
            reauth=reauth,
        )

    master_config = _load_master_config(sheet_id=sheet_id, excel_master=excel_master, reauth=reauth)
    month_label, rep_map, supplemented_reps, rep_hints, source_rows, sheet_counts = _extract_report_inputs(
        input_path, master_config, allow_report_rep_fallback
    )
    records = build_dtw_records(
        source_rows=source_rows,
        month_label=month_label,
        posting_date=posting_date,
        master_config=master_config,
        rep_map=rep_map,
        rep_hints=rep_hints,
    )

    year_match = re.search(r"\b(20\d{2})\b", input_path.stem)
    year_tag = year_match.group(1) if year_match else str(posting_date.year)
    target_dir = output_dir or (input_path.parent / f"SAP_DTW_{month_label}_{year_tag}")
    target_dir.mkdir(parents=True, exist_ok=True)

    xlsx_path = target_dir / f"SAP_B1_DTW_{month_label}_{year_tag}.xlsx"
    write_excel_workbook(xlsx_path, records)

    return _build_summary_dict(
        input_path=input_path,
        output_path=xlsx_path,
        master_config=master_config,
        supplemented_reps=supplemented_reps,
        month_label=month_label,
        posting_date=posting_date,
        sheet_counts=sheet_counts,
        records=records,
        embedded=False,
    )


def _print_summary(summary: dict[str, Any]) -> None:
    print("=" * 68)
    print("SAP B1 DTW CONVERSION COMPLETE")
    print("=" * 68)
    print(f"Input Report   : {summary['input_path']}")
    print(f"Master Source  : {summary['master_source']}")
    if summary.get("brand_discounts_from_sheet") or summary.get("brand_tiers_from_sheet"):
        print(
            f"Discount Rules : Loaded live from Google Sheet BRAND_MASTER/BRAND_TIERS "
            f"({summary.get('brand_discounts_from_sheet', 0)} flat keys, "
            f"{summary.get('brand_tiers_from_sheet', 0)} tiered keys)"
        )
    else:
        print("Discount % Col : NOTE - No 'Discount %' column populated in BRAND_MASTER yet; using report ADD DIS")
    mode_desc = f"Embedded sheets ({WORKING_SHEET_NAME}, H, D) after ADD DIS" if summary.get("embedded") else "Standalone workbook"
    print(f"Output Mode    : {mode_desc}")
    print(f"Report Month   : {summary['month_label']}")
    print(f"Posting Date   : {summary['posting_date'].isoformat()} (DTW: {summary['posting_date'].strftime('%Y%m%d')})")
    print(f"Total Credit Memos (ORIN / RIN1): {summary['total_records']} "
          f"(Unique Docnums: {summary['unique_docnums']})")
    print("-" * 68)
    for sname, cnt in summary["sheet_counts"].items():
        tot = summary["sheet_totals"][sname]
        print(f"  {sname:<10} : {cnt:>4} rows | ADD VALUE (incl. VAT) = {tot:>14,.2f}")
    print("-" * 68)
    print(f"  Grand ADD VALUE (incl. VAT) : {summary['total_add_value']:>14,.2f}")
    print(f"  Sum RIN1 UnitPrice (W/O VAT): {summary['total_wo_rounded']:>14,.2f}")

    if summary.get("supplemented_reps"):
        print("-" * 68)
        pairs = ", ".join(f"{k}={v}" for k, v in sorted(summary["supplemented_reps"].items()))
        print(f"NOTE: Rep(s) fell back to DSL Sales Details - Spares: {pairs}")
        print(f"      Add them to SPO_CODES in {summary['master_source']}.")

    if summary["multi_brand_docs"]:
        print("-" * 68)
        print(f"NOTICE: {len(summary['multi_brand_docs'])} invoice(s) span multiple brands "
              "(each given a separate DocNum/NumAtCard, matching REEF_001.xlsx):")
        for doc, items in summary["multi_brand_docs"].items():
            detail = ", ".join(f"DocNum={seq} [{brand}: {val:,.2f}]" for seq, brand, val in items)
            print(f"  Invoice {doc}: {detail}")

    print("-" * 68)
    print("Output Excel:")
    for label, path in summary["files"].items():
        print(f"  [{label:<8}] {path}")
    print("=" * 68)


def main() -> int:
    _load_env_file()
    parser = argparse.ArgumentParser(
        description="Append SAP B1 DTW (Sheet, H, D) to DSL Brandwise Discount Report (.xlsx) "
        "using live Google Sheets API master tables."
    )
    parser.add_argument(
        "--input", "-i",
        help="Path to <BRAND> - BRAND DISCOUNT REPORT - *.xlsx (auto-detects latest if omitted)",
    )
    parser.add_argument(
        "--sheet-id", "-s",
        help="Google Spreadsheet ID or URL (default: env SAP_MASTER_SHEET_ID or SAP_MASTER_SHEET_URL)",
    )
    parser.add_argument(
        "--test-sheets",
        action="store_true",
        help="Authenticate to Google Sheets API, verify SPO_CODES & BRAND_MASTER tabs, and exit",
    )
    parser.add_argument(
        "--reauth",
        action="store_true",
        help="Clear cached OAuth token.json before authenticating (switch Google account)",
    )
    parser.add_argument(
        "--excel-master", "-e",
        help="Optional local .xlsx master workbook path (overrides Google Sheets API for offline runs)",
    )
    parser.add_argument(
        "--separate",
        action="store_true",
        help="Write a separate SAP_B1_DTW_<MONTH>_<YEAR>.xlsx workbook instead of embedding in the report file",
    )
    parser.add_argument(
        "--allow-report-rep-fallback",
        action="store_true",
        help="Fallback to DSL Sales Details - Spares SPO Code if a Rep is missing from SPO_CODES",
    )
    parser.add_argument(
        "--date", "-d",
        help="Posting date YYYY-MM-DD for DocDate/DocDueDate/TaxDate (default: today)",
    )
    parser.add_argument(
        "--output-dir", "-o",
        help="Output folder path (implies --separate)",
    )
    parser.add_argument(
        "--no-prompt",
        action="store_true",
        help="Never prompt interactively for posting date",
    )
    args = parser.parse_args()

    if args.test_sheets:
        resolved_id = extract_spreadsheet_id(args.sheet_id)
        cfg = load_master_from_google_sheets(resolved_id, reauth=args.reauth)
        print("=" * 68)
        print("GOOGLE SHEETS API CONNECTION VERIFIED")
        print("=" * 68)
        print(f"Master Source    : {cfg.master_source}")
        print(f"Active SPO Codes : {len(cfg.rep_map)} ({', '.join(sorted(cfg.rep_map)[:8])}, ...)")
        print(f"Active Brand Keys: {len(cfg.brand_lookup)}")
        print(f"Report Groups    : {len(cfg.report_brand_groups)} "
              + ", ".join(
                  f"{g}[{cfg.brand_warehouses[g]}{'/TIERED' if g in cfg.brand_tiers else ''}]"
                  for g, _ in cfg.report_brand_groups
              ))
        print(f"Discount % Keys  : {len(cfg.brand_discounts)} flat, {len(cfg.brand_tiers)} tiered")
        if cfg.has_brand_tiers_tab:
            active_group_names = {g for g, _ in cfg.report_brand_groups}
            tier_parts = []
            tier_row_count = 0
            for grp, tlist in sorted(cfg.brand_tiers.items()):
                if grp not in active_group_names:
                    continue
                tier_row_count += len(tlist)
                brackets = ", ".join(
                    f">={t.min_sales:,.0f}->{format_discount_percent(t.target_rate)}"
                    + (
                        f"[net {','.join(f'{r:g}%' for r in t.allowed_inv_disc_rates)}]"
                        if t.net_existing_disc
                        else ""
                    )
                    for t in tlist
                )
                tier_parts.append(f"{grp}({brackets})")
            tiers_status = f"Loaded ({tier_row_count} active tier row(s): {'; '.join(tier_parts)})"
        else:
            tiers_status = "Not present (no TIERED brands)"
        print(f"BRAND_TIERS Tab  : {tiers_status}")
        print(f"EXCLUDED_CUSTS   : Loaded ({len(cfg.excluded_customers)} codes: {', '.join(cfg.excluded_customers) or '(none)'})")
        print(f"EXCLUDED_SPO     : Loaded ({len(cfg.excluded_reps)} codes: {', '.join(cfg.excluded_reps) or '(none)'})")
        print(f"SETTINGS Tab     : Loaded (CashDisc={cfg.cash_discount_rates}, no fallbacks)")
        print(f"SAP_SETTINGS Tab : Loaded "
              f"(VATDiv={cfg.vat_divisor}, Series={cfg.sap_series}, Whs=Per-Brand[{len(cfg.brand_warehouses)} keys, no fallback], "
              f"Tax={cfg.tax_code}, CC3={cfg.costing_code_3}, Tag='{cfg.num_at_card_tag}')")
        print("=" * 68)
        return 0

    input_path = detect_report_file(args.input)
    posting_date = parse_posting_date(args.date, allow_prompt=not args.no_prompt)
    output_dir = Path(args.output_dir).expanduser().resolve() if args.output_dir else None
    excel_master = Path(args.excel_master).expanduser().resolve() if args.excel_master else None

    summary = convert_report(
        input_path=input_path,
        posting_date=posting_date,
        output_dir=output_dir,
        sheet_id=args.sheet_id,
        excel_master=excel_master,
        allow_report_rep_fallback=args.allow_report_rep_fallback,
        reauth=args.reauth,
        separate=args.separate,
    )
    _print_summary(summary)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
