"""Standalone converter / helper for Ekway Brandwise Discount Report & SAP B1 DTW sheets.

Reads the ``BI TVS``, ``3BS``, and ``WABCO`` detail sheets from an
``EKWAY - BRANDWISE DISCOUNT REPORT - <MONTH> <YEAR>.xlsx`` workbook, fetches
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

DEFAULT_GOOGLE_SPREADSHEET_ID = "1c0X36lEbGf8_0FLM3c37cKX-wgrRTeUasUwoYu9ED0w"
SHEETS_READONLY_SCOPE = ("https://www.googleapis.com/auth/spreadsheets.readonly",)
MASTER_TABS: tuple[str, ...] = (
    "SPO_CODES",
    "BRAND_MASTER",
)
OPTIONAL_SETTINGS_TABS: tuple[str, ...] = (
    "SETTINGS",
    "SAP_SETTINGS",
    "EXCLUDED_CUSTOMERS",
    "EXCLUDED_SPO",
)
WORKING_SHEET_NAME = "Sheet"

# Offline/fallback calculation & SAP B1 DTW defaults (overridden live by Google Sheet SETTINGS tab)
DEFAULT_ADD_DIS = Decimal("0.10")
DEFAULT_MIN_SALES_THRESHOLD = 100000.0
DEFAULT_CASH_DISCOUNT_RATES: tuple[float, ...] = (5.0, 7.5)
DEFAULT_EXCLUDED_CUSTOMERS: tuple[str, ...] = ("ELCA10008", "ELCA11384", "ELCA11386", "ELCA11404")
DEFAULT_EXCLUDED_REPS: tuple[str, ...] = ("E31",)

VAT_DIVISOR = Decimal("1.18")
DOC_TYPE = "dDocument_Items"
COMMENTS = "CREDIT NOTE - ADDITIONAL DISCOUNTS"
SAP_SERIES = 5
WAREHOUSE_CODE = "F01"
TAX_CODE = "VAT18"
COSTING_CODE_3 = "D03"
COSTING_CODE_5 = "F01"
NUM_AT_CARD_TAG = "ADD BRAND WISE"
CUS_OLD_PREFIX = "ELCA"
CUS_NEW_PREFIX = "ELA"

SOURCE_SHEETS: tuple[tuple[str, str | None], ...] = (
    ("BI TVS", "BI TVS"),
    ("3BS", None),  # Brand per row comes from column 'BRAND' (DANA, SVL, SVL CLUTCH)
    ("WABCO", "WABCO"),
)

# Exact SAP B1 DTW two-row template headers from REEF_001.xlsx (213 cols for ORIN, 171 for RIN1)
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
    "U_DSL_OPOR_03",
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
class MasterConfig:
    """Dynamic Brand, SPO, and calculation settings loaded live from Google Sheets API."""

    rep_map: dict[str, int]
    brand_lookup: dict[str, tuple[str, str]]
    master_source: str
    brand_discounts: dict[str, Decimal] = field(default_factory=dict)
    default_discount_rate: Decimal = DEFAULT_ADD_DIS
    min_sales_threshold: float = DEFAULT_MIN_SALES_THRESHOLD
    cash_discount_rates: tuple[float, ...] = DEFAULT_CASH_DISCOUNT_RATES
    excluded_customers: tuple[str, ...] = DEFAULT_EXCLUDED_CUSTOMERS
    excluded_reps: tuple[str, ...] = DEFAULT_EXCLUDED_REPS
    vat_divisor: Decimal = VAT_DIVISOR
    doc_type: str = DOC_TYPE
    comments: str = COMMENTS
    sap_series: int = SAP_SERIES
    warehouse_code: str = WAREHOUSE_CODE
    tax_code: str = TAX_CODE
    costing_code_3: str = COSTING_CODE_3
    costing_code_5: str = COSTING_CODE_5
    num_at_card_tag: str = NUM_AT_CARD_TAG
    has_settings_tab: bool = False
    has_sap_settings_tab: bool = False
    has_excluded_customers_tab: bool = False
    has_excluded_spo_tab: bool = False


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
    """Load optional .env values if python-dotenv is available."""
    try:
        from dotenv import load_dotenv
    except ImportError:
        return
    for env_dir in _search_dirs(Path.cwd(), PROJECT_ROOT, PROJECT_ROOT / "config", SCRIPT_DIR):
        env_path = env_dir / ".env"
        if env_path.is_file():
            load_dotenv(env_path, override=False)


def extract_spreadsheet_id(raw: str | None = None) -> str:
    """Resolve spreadsheet ID from --sheet-id arg, SAP_MASTER_SHEET_ID/URL env, or default ID."""
    candidate = (
        raw
        or os.environ.get("SAP_MASTER_SHEET_ID")
        or os.environ.get("SAP_MASTER_SHEET_URL")
        or DEFAULT_GOOGLE_SPREADSHEET_ID
    ).strip()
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

    for folder in _search_dirs(Path.cwd(), PROJECT_ROOT / "config", PROJECT_ROOT, SCRIPT_DIR):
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
    finally:
        session.close()

    if resp.status_code != 200:
        raise RuntimeError(
            f"Google Sheets API error ({resp.status_code}) reading spreadsheet '{spreadsheet_id}': {resp.text}"
        )

    payload = resp.json()
    value_ranges = payload.get("valueRanges", [])
    tables: dict[str, list[list[Any]]] = {}
    for tab, value_range in zip(tabs_to_fetch, value_ranges):
        tables[tab] = value_range.get("values", [])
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


def build_master_config_from_tables(
    tables: dict[str, list[list[Any]]] | dict[str, Any],
    source_desc: str,
) -> MasterConfig:
    """Validate and parse SPO_CODES and BRAND_MASTER tables."""
    missing_tabs = [tab for tab in MASTER_TABS if tab not in tables]
    if missing_tabs:
        raise ValueError(f"Master source '{source_desc}' missing required tab(s): {missing_tabs}")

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

        rate_raw = next(
            (r[col] for col in DISCOUNT_COLUMN_ALIASES if col in r and r[col] is not None and str(r[col]).strip() != ""),
            None,
        )
        discount_rate = parse_discount_rate(rate_raw) if rate_raw is not None else None
        if discount_rate is not None:
            brand_discounts[canonical_key] = discount_rate

        aliases_raw = r.get("Report Aliases")
        if aliases_raw:
            for alias in str(aliases_raw).split(","):
                cleaned_alias = alias.strip().upper()
                if cleaned_alias:
                    brand_lookup[cleaned_alias] = pair
                    if discount_rate is not None:
                        brand_discounts[cleaned_alias] = discount_rate
    if not brand_lookup:
        raise ValueError(f"BRAND_MASTER in '{source_desc}' yielded no active Brand -> ItemCode rows.")

    settings_map: dict[str, Any] = {}
    has_settings_tab = False
    has_sap_settings_tab = False
    for opt_tab in ("SAP_SETTINGS", "SETTINGS"):
        if opt_tab not in tables or not tables[opt_tab]:
            continue
        if opt_tab == "SETTINGS":
            has_settings_tab = True
        else:
            has_sap_settings_tab = True
        for row in _extract_table_dicts(tables[opt_tab], opt_tab, ("Setting Key", "Value")):
            raw_key = row.get("Setting Key")
            if raw_key is None or str(raw_key).strip() == "":
                continue
            settings_map[str(raw_key).strip().upper()] = row.get("Value")

    def _setting_str(key: str, fallback: str) -> str:
        val = settings_map.get(key)
        if val is None or str(val).strip() == "":
            return fallback
        return str(val).strip()

    def _parse_csv_tokens(raw_val: Any, fallback: tuple[str, ...]) -> tuple[str, ...]:
        if raw_val is None or str(raw_val).strip() == "":
            return fallback
        tokens = [t.strip().upper() for t in re.split(r"[,;\n]+", str(raw_val)) if t.strip()]
        return tuple(tokens) if tokens else ()

    def _parse_rate_tuple(raw_val: Any, fallback: tuple[float, ...]) -> tuple[float, ...]:
        if raw_val is None or str(raw_val).strip() == "":
            return fallback
        if isinstance(raw_val, (int, float)) and not isinstance(raw_val, bool):
            val = float(raw_val)
            return (val * 100.0 if 0 < val < 1 else val,)
        rates: list[float] = []
        for tok in re.split(r"[,;\n]+", str(raw_val)):
            cleaned = tok.strip().rstrip("%").strip()
            if not cleaned:
                continue
            rates.append(float(cleaned))
        return tuple(rates) if rates else fallback

    default_disc_raw = settings_map.get("DEFAULT_DISCOUNT_PCT")
    default_discount_rate = (
        parse_discount_rate(default_disc_raw)
        if default_disc_raw is not None and str(default_disc_raw).strip() != ""
        else DEFAULT_ADD_DIS
    )

    min_thresh_raw = settings_map.get("MIN_SALES_THRESHOLD")
    if min_thresh_raw is not None and str(min_thresh_raw).strip() != "":
        min_sales_threshold = float(str(min_thresh_raw).replace(",", "").strip())
    else:
        min_sales_threshold = DEFAULT_MIN_SALES_THRESHOLD

    vat_div_raw = settings_map.get("VAT_DIVISOR")
    vat_pct_raw = settings_map.get("VAT_PERCENT")
    if vat_div_raw is not None and str(vat_div_raw).strip() != "":
        vat_divisor = Decimal(str(vat_div_raw).strip())
    elif vat_pct_raw is not None and str(vat_pct_raw).strip() != "":
        vat_divisor = Decimal("1") + parse_discount_rate(vat_pct_raw)
    else:
        vat_divisor = VAT_DIVISOR

    sap_series_raw = settings_map.get("SAP_SERIES")
    sap_series = (
        int(float(str(sap_series_raw).strip()))
        if sap_series_raw is not None and str(sap_series_raw).strip() != ""
        else SAP_SERIES
    )

    def _extract_code_list_from_tab(
        tab_name: str,
        col_candidates: tuple[str, ...],
    ) -> tuple[tuple[str, ...] | None, bool]:
        tab_rows = tables.get(tab_name)
        if not tab_rows:
            return None, False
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
        extracted: list[str] = []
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
            if cleaned_code not in seen_codes:
                seen_codes.add(cleaned_code)
                extracted.append(cleaned_code)
        return tuple(extracted), True

    tab_excl_custs, has_excluded_customers_tab = _extract_code_list_from_tab(
        "EXCLUDED_CUSTOMERS", ("Customer Code", "Cus.code", "CardCode", "CustomerCode")
    )
    excluded_customers = (
        tab_excl_custs
        if has_excluded_customers_tab and tab_excl_custs is not None
        else _parse_csv_tokens(settings_map.get("EXCLUDED_CUSTOMERS"), DEFAULT_EXCLUDED_CUSTOMERS)
    )

    tab_excl_reps, has_excluded_spo_tab = _extract_code_list_from_tab(
        "EXCLUDED_SPO", ("Rep Code", "Rep", "SPO Code", "RepCode")
    )
    excluded_reps = (
        tab_excl_reps
        if has_excluded_spo_tab and tab_excl_reps is not None
        else _parse_csv_tokens(settings_map.get("EXCLUDED_REPS"), DEFAULT_EXCLUDED_REPS)
    )

    return MasterConfig(
        rep_map=rep_map,
        brand_lookup=brand_lookup,
        master_source=source_desc,
        brand_discounts=brand_discounts,
        default_discount_rate=default_discount_rate,
        min_sales_threshold=min_sales_threshold,
        cash_discount_rates=_parse_rate_tuple(settings_map.get("CASH_DISCOUNT_RATES"), DEFAULT_CASH_DISCOUNT_RATES),
        excluded_customers=excluded_customers,
        excluded_reps=excluded_reps,
        vat_divisor=vat_divisor,
        doc_type=_setting_str("DOC_TYPE", DOC_TYPE),
        comments=_setting_str("COMMENTS", COMMENTS),
        sap_series=sap_series,
        warehouse_code=_setting_str("WAREHOUSE_CODE", WAREHOUSE_CODE),
        tax_code=_setting_str("TAX_CODE", TAX_CODE),
        costing_code_3=_setting_str("COSTING_CODE_3", COSTING_CODE_3),
        costing_code_5=_setting_str("COSTING_CODE_5", COSTING_CODE_5),
        num_at_card_tag=_setting_str("NUM_AT_CARD_TAG", NUM_AT_CARD_TAG),
        has_settings_tab=has_settings_tab,
        has_sap_settings_tab=has_sap_settings_tab,
        has_excluded_customers_tab=has_excluded_customers_tab,
        has_excluded_spo_tab=has_excluded_spo_tab,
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
) -> dict[str, Any]:
    """Fetch per-brand Discount %, exclusions, and settings live from Google Sheets."""
    _load_env_file()
    resolved_id = extract_spreadsheet_id(sheet_id)
    cfg = load_master_from_google_sheets(resolved_id, reauth=reauth)
    return {
        "brand_rates": {brand: float(rate) for brand, rate in cfg.brand_discounts.items()},
        "default_discount_rate": float(cfg.default_discount_rate),
        "min_sales_threshold": cfg.min_sales_threshold,
        "cash_discount_rates": cfg.cash_discount_rates,
        "excluded_customers": cfg.excluded_customers,
        "excluded_reps": cfg.excluded_reps,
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
    """Fetch per-brand Discount % ratios (e.g. {'BI TVS': 0.10}) live from Google Sheets."""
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
    """Map report brand label (e.g. 'DANA', 'BI TVS') to (ItemCode, CostingCode) from live master."""
    normalized = raw_brand.strip().upper()
    if normalized not in master_config.brand_lookup:
        raise ValueError(
            f"Unknown brand '{raw_brand}' — add it to BRAND_MASTER in {master_config.master_source}."
        )
    return master_config.brand_lookup[normalized]


def to_cost_center_customer(cus_code: str) -> str:
    """Convert SAP BP CardCode ('ELCA10182') to Dimension-4 Cost Center ('ELA10182')."""
    cleaned = cus_code.strip().upper()
    if CUS_OLD_PREFIX and cleaned.startswith(CUS_OLD_PREFIX):
        return CUS_NEW_PREFIX + cleaned[len(CUS_OLD_PREFIX):]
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
        for p in folder.glob("EKWAY - BRANDWISE DISCOUNT REPORT - *.xlsx"):
            if p.name.startswith("~$"):
                continue
            candidates.append(p)

    if not candidates:
        raise FileNotFoundError(
            "No 'EKWAY - BRANDWISE DISCOUNT REPORT - *.xlsx' file found in current directory or reports/. "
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
    for sheet_name, _ in SOURCE_SHEETS:
        if sheet_name in wb.sheetnames:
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
    """Read Rep -> SPO Code hints from 'Ekway Sales Details' for diagnostics or optional fallback."""
    hints: dict[str, int] = {}
    if "Ekway Sales Details" not in wb.sheetnames:
        return hints

    ws = wb["Ekway Sales Details"]
    rows_iter = ws.iter_rows(values_only=True)
    try:
        header = next(rows_iter)
    except StopIteration:
        return hints

    if not header or "Rep" not in header or "SPO Code" not in header:
        return hints

    rep_col = header.index("Rep")
    spo_col = header.index("SPO Code")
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
    """Use live master SPO_CODES and collect 'Ekway Sales Details' hints."""
    rep_map = dict(master_config.rep_map)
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

    if disc_pct in (Decimal("5"), Decimal("7.5")):
        return inv_val / (Decimal("100") - disc_pct) * Decimal("100")
    return inv_val


def parse_brand_sheet(
    ws_formulas: openpyxl.worksheet.worksheet.Worksheet,
    ws_values: openpyxl.worksheet.worksheet.Worksheet | None,
    fixed_brand: str | None,
) -> list[DiscountSourceRow]:
    """Parse one brand detail sheet ('BI TVS', '3BS', 'WABCO') into DiscountSourceRows."""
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

        add_dis = _to_decimal(rv[col["ADD DIS"]]) or _to_decimal(rf[col["ADD DIS"]])
        gross_amnt = _resolve_gross_amount(rf, rv, col)
        add_value = _to_decimal(rv[col["ADD VALUE"]])
        if add_value is None:
            if gross_amnt is None or add_dis is None:
                raise ValueError(
                    f"Missing numeric GROSS AMNT / ADD DIS at {ws_formulas.title} row {row_idx + 1}"
                )
            add_value = gross_amnt * add_dis

        if add_dis is None or add_value == 0:
            continue

        brand = (
            fixed_brand
            if fixed_brand is not None
            else str(rf[col["BRAND"]]).strip().upper()
        )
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
) -> list[Any]:
    row: list[Any] = [None] * len(RIN1_HEADERS_R1)
    row[RIN1_IDX["ParentKey"]] = seq_num
    row[RIN1_IDX["LineNum"]] = 0
    row[RIN1_IDX["ItemCode"]] = item_code
    row[RIN1_IDX["Quantity"]] = 1
    row[RIN1_IDX["DiscountPercent"]] = 0
    row[RIN1_IDX["WarehouseCode"]] = master_config.warehouse_code
    row[RIN1_IDX["TaxCode"]] = master_config.tax_code
    row[RIN1_IDX["UnitPrice"]] = float(wo_rounded)
    row[RIN1_IDX["COGSCostingCode"]] = costing_code_1
    row[RIN1_IDX["COGSCostingCode2"]] = rep
    row[RIN1_IDX["COGSCostingCode3"]] = master_config.costing_code_3
    row[RIN1_IDX["COGSCostingCode4"]] = costing_code_4
    row[RIN1_IDX["COGSCostingCode5"]] = master_config.costing_code_5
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
                f" (report Ekway Sales Details has SPO Code={rep_hints[src.rep]})"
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

        sheet_rate = master_config.brand_discounts.get(src.brand.strip().upper())
        effective_add_dis = sheet_rate if sheet_rate is not None else src.add_dis
        if sheet_rate is not None and src.gross_amnt is not None and src.add_value != 0:
            effective_add_value = src.gross_amnt * effective_add_dis
        else:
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
        rin1_row = _build_rin1_row(
            seq_num=seq_num,
            item_code=item_code,
            wo_rounded=wo_rounded,
            costing_code_1=costing_code_1,
            rep=src.rep,
            costing_code_4=costing_code_4,
            master_config=master_config,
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


def _extract_report_inputs(
    input_path: Path,
    master_config: MasterConfig,
    allow_report_rep_fallback: bool,
) -> tuple[str, dict[str, int], dict[str, int], dict[str, int], list[DiscountSourceRow], dict[str, int]]:
    wb_formulas = openpyxl.load_workbook(input_path, read_only=True, data_only=False)
    wb_values = openpyxl.load_workbook(input_path, read_only=True, data_only=True)
    try:
        month_label = extract_report_month(wb_formulas, input_path)
        rep_map, supplemented_reps, rep_hints = build_rep_lookup(
            wb_formulas,
            master_config,
            allow_report_fallback=allow_report_rep_fallback,
        )

        source_rows: list[DiscountSourceRow] = []
        sheet_counts: dict[str, int] = {}

        for sheet_name, fixed_brand in SOURCE_SHEETS:
            if sheet_name not in wb_formulas.sheetnames:
                raise ValueError(f"Expected sheet '{sheet_name}' not found in {input_path.name}")
            rows = parse_brand_sheet(
                ws_formulas=wb_formulas[sheet_name],
                ws_values=wb_values[sheet_name] if sheet_name in wb_values.sheetnames else None,
                fixed_brand=fixed_brand,
            )
            source_rows.extend(rows)
            sheet_counts[sheet_name] = len(rows)
    finally:
        wb_formulas.close()
        wb_values.close()

    if not source_rows:
        raise ValueError(f"No discount rows found in {input_path}")

    return month_label, rep_map, supplemented_reps, rep_hints, source_rows, sheet_counts


def append_sap_dtw_sheets_to_workbook(
    report_path: str | Path,
    posting_date: date | None = None,
    sheet_id: str | None = None,
    excel_master: Path | None = None,
    allow_report_rep_fallback: bool = False,
    reauth: bool = False,
    insert_after: str = "ADD DIS",
) -> dict[str, Any]:
    """Append visible Sheet, H, D tabs right after ``insert_after`` inside ``report_path``."""
    _load_env_file()
    target_path = Path(report_path).expanduser().resolve()
    effective_date = posting_date or date.today()
    master_config = _load_master_config(sheet_id=sheet_id, excel_master=excel_master, reauth=reauth)

    month_label, rep_map, supplemented_reps, rep_hints, source_rows, sheet_counts = _extract_report_inputs(
        target_path, master_config, allow_report_rep_fallback
    )
    records = build_dtw_records(
        source_rows=source_rows,
        month_label=month_label,
        posting_date=effective_date,
        master_config=master_config,
        rep_map=rep_map,
        rep_hints=rep_hints,
    )

    wb = openpyxl.load_workbook(target_path)
    try:
        _populate_dtw_sheets(wb, records, insert_after=insert_after)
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
    # Attribute each converted record's effective add_value back to its source sheet label
    source_sheet_by_brand = {
        "BI TVS": "BI TVS",
        "DANA": "3BS",
        "DANA SPICER": "3BS",
        "SVL": "3BS",
        "SVL CLUTCH": "3BS",
        "WABCO": "WABCO",
    }
    for rec in records:
        target_sheet = source_sheet_by_brand.get(rec.brand.upper())
        if target_sheet in sheet_totals:
            sheet_totals[target_sheet] += rec.add_value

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
        "has_settings_tab": master_config.has_settings_tab,
        "default_discount_pct": float(master_config.default_discount_rate),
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
    if summary.get("brand_discounts_from_sheet"):
        print(f"Discount % Col : Loaded live from Google Sheet BRAND_MASTER ({summary['brand_discounts_from_sheet']} brand/alias keys)")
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
        print(f"NOTE: Rep(s) fell back to Ekway Sales Details: {pairs}")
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
        description="Append SAP B1 DTW (Sheet, H, D) to Ekway Brandwise Discount Report (.xlsx) "
        "using live Google Sheets API master tables."
    )
    parser.add_argument(
        "--input", "-i",
        help="Path to EKWAY - BRANDWISE DISCOUNT REPORT - *.xlsx (auto-detects latest if omitted)",
    )
    parser.add_argument(
        "--sheet-id", "-s",
        help=f"Google Spreadsheet ID or URL (default: env SAP_MASTER_SHEET_ID or {DEFAULT_GOOGLE_SPREADSHEET_ID})",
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
        help="Fallback to Ekway Sales Details SPO Code if a Rep is missing from SPO_CODES",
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
        print(f"Discount % Keys  : {len(cfg.brand_discounts)}"
              + (" (none set yet — add 'Discount %' column to BRAND_MASTER)" if not cfg.brand_discounts else ""))
        print(f"EXCLUDED_CUSTS   : {'Loaded' if cfg.has_excluded_customers_tab else 'Fallback'} "
              f"({len(cfg.excluded_customers)} codes: {', '.join(cfg.excluded_customers) or '(none)'})")
        print(f"EXCLUDED_SPO     : {'Loaded' if cfg.has_excluded_spo_tab else 'Fallback'} "
              f"({len(cfg.excluded_reps)} codes: {', '.join(cfg.excluded_reps) or '(none)'})")
        print(f"SETTINGS Tab     : {'Loaded' if cfg.has_settings_tab else 'Not found (using defaults)'} "
              f"(Default={cfg.default_discount_rate * Decimal('100'):g}%, "
              f"MinThresh={cfg.min_sales_threshold:,.0f}, CashDisc={cfg.cash_discount_rates})")
        print(f"SAP_SETTINGS Tab : {'Loaded' if cfg.has_sap_settings_tab else 'Not found (using defaults)'} "
              f"(VATDiv={cfg.vat_divisor}, Series={cfg.sap_series}, Whs={cfg.warehouse_code}, "
              f"Tax={cfg.tax_code}, Tag='{cfg.num_at_card_tag}')")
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
