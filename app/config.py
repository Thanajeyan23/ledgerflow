"""Application constants, header maps, and default configuration."""

from typing import Dict, List

APP_TITLE = "LedgerFlow — GST GSTR-1 to Excel Automation"
APP_VERSION = "1.1.0"

# Canonical Excel Output Columns in exact required order
CANONICAL_COLUMNS: List[str] = [
    "GSTIN",
    "Legal name",
    "Financial year",
    "Tax period",
    "Description",
    "Value",
    "Integrated Tax",
    "Central Tax",
    "State/UT Tax",
]

# Legacy 6-column schema for backward-compatibility checking
LEGACY_CANONICAL_COLUMNS: List[str] = [
    "GSTIN",
    "Description",
    "Value",
    "Integrated Tax",
    "Central Tax",
    "State/UT Tax",
]

# Controlled Alias Map: mapped to lowercase, punctuation-cleaned tokens
# Strictly controlled to avoid accidentally mapping one tax field to another.
HEADER_ALIASES: Dict[str, List[str]] = {
    "GSTIN": [
        "gstin",
        "gstinnumber",
        "gstinno",
        "gstinid",
        "gstidentificationnumber",
        "taxpayergstin",
    ],
    "Legal name": [
        "legalname",
        "legalnameoftheregisteredperson",
        "legalnameofregisteredperson",
        "registeredpersonname",
        "taxpayername",
        "businessname",
        "entityname",
        "companyname",
        "partyname",
    ],
    "Financial year": [
        "financialyear",
        "finyear",
        "fy",
        "fyear",
        "accountingyear",
    ],
    "Tax period": [
        "taxperiod",
        "period",
        "returnperiod",
        "taxmonth",
        "quarter",
    ],
    "Description": [
        "description",
        "section",
        "table",
        "supplytype",
        "suppliescategory",
        "type",
    ],
    "Value": [
        "value",
        "valueinr",
        "valuers",
        "taxablevalue",
        "taxableamount",
        "totalvalue",
        "invoicevalue",
        "suppliesvalue",
    ],
    "Integrated Tax": [
        "integratedtax",
        "integratedtaxinr",
        "integratedtaxrs",
        "igst",
        "igstinr",
        "igstrs",
        "integratedtaxamount",
    ],
    "Central Tax": [
        "centraltax",
        "centraltaxinr",
        "centraltaxrs",
        "cgst",
        "cgstinr",
        "cgstrs",
        "centraltaxamount",
    ],
    "State/UT Tax": [
        "stateuttax",
        "stateuttaxinr",
        "stateuttaxrs",
        "statetax",
        "uttax",
        "sgst",
        "sgstinr",
        "sgstrs",
        "sgstuttax",
        "stateuttaxamount",
    ],
}
