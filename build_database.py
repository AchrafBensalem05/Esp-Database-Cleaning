"""
ESP Unified Inventory Database Builder
=======================================
Reads raw Excel files from Waha, Gialo, and Samah fields,
normalizes columns, cleans data, and produces a unified Excel workbook
with per-field sheets and a combined read-only view.

Usage:
    python build_database.py
"""

import os
import io
import sys
import warnings
from datetime import datetime, date

import pandas as pd
import numpy as np
import msoffcrypto
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.protection import SheetProtection
from openpyxl.worksheet.table import Table, TableStyleInfo

warnings.filterwarnings("ignore", category=UserWarning)

# â”€â”€â”€ PATHS â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RAW_DIR = os.path.join(BASE_DIR, "Data", "Raw")
OUT_DIR = os.path.join(BASE_DIR, "Data", "Cleaned")
os.makedirs(OUT_DIR, exist_ok=True)

WAHA_FILE = os.path.join(RAW_DIR, "Waha ESP Data-Base final 2026.xlsx")
GIALO_FILE = os.path.join(RAW_DIR, "GIALO NEW  EQUIPMENT DATA BASE)9-6-2026.xlsx")
SAMAH_FILE = os.path.join(RAW_DIR, "SAMAH ESP Data-Base 2026.xlsx")
SAMAH_PASSWORD = "1111"

OUTPUT_FILE = os.path.join(OUT_DIR, "ESP_Unified_Database.xlsx")

# â”€â”€â”€ UNIFIED COLUMN SCHEMA â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
UNIFIED_COLUMNS = [
    "Field",
    "Company",
    "Sort Order",
    "WOC SKID â„–",
    "Equip. Source",
    "Part â„–",
    "Serial â„–",
    "Equip. Status",
    "Equip. Type",
    "Info Check",
    "Description",
    "Series",
    "HP",
    "Volts",
    "Amps",
    "Stages",
    "Hsg",
    "Thrust",
    "With",
    "Field Control",
    "Date RIH",
    "Date POH",
    "ER â„–",
    "Box â„– for Repair",
    "Date Sent",
    "BL â„– Sent",
    "Date Received",
    "BL â„– Received",
    "T-Order or Ticket â„–",
    "Box â„– Instock",
    "Rack â„–",
    "Well â„–",
    "Remarks",
    "Old Serial â„–",
    "Last Updated Date",
    "Update Done By",
]

# â”€â”€â”€ WAHA CONFIGURATION â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
WAHA_SHEETS = {
    "SLB": "SLB",
    "ADCO & WSP": "WSP",
    "CTL": "CTL",
    "ESP Mena": "MENA",
    "LPC": "LPC",
    "Novoalfa ": "NOVOALFA",
    "MedoilService": "MEDOIL SERVICE",
    "Amatech": "AMATECH",
    "EL-MUSTAKILA": "EOS",
    "South Mooj": "SOUTH MOOJ",
    "Elteqani E.P.S": "E.P.S",
    "SPI": "SPI",
    "UNKNOWN SUPPLIER": "UNKNOWN",
}

WAHA_COL_MAP = {
    "Sort Order": "Sort Order",
    "Sort\nOrder": "Sort Order",
    "WOC SKID â„– ": "WOC SKID â„–",
    "WOC SKID â„–": "WOC SKID â„–",
    "Equip. Source": "Equip. Source",
    "Part â„–": "Part â„–",
    "Serial â„–": "Serial â„–",
    "Equip. Status": "Equip. Status",
    "Equip. type": "Equip. Type",
    "Info check": "Info Check",
    "Description": "Description",
    "Series": "Series",
    "HP": "HP",
    "Volts": "Volts",
    "Amps": "Amps",
    "Stages": "Stages",
    "Hsg": "Hsg",
    "Thrust": "Thrust",
    "With": "With",
    "WITH": "With",
    "Field Control": "Field Control",
    "FIELD CONTROL": "Field Control",
    "Date RIH": "Date RIH",
    "Date POH": "Date POH",
    "ER â„–": "ER â„–",
    "Box â„– for Repair": "Box â„– for Repair",
    "Date Sent from Waha ESP": "Date Sent",
    "BL â„– of\nSent Equip.": "BL â„– Sent",
    "Date Received at Waha ESP": "Date Received",
    "BL â„– of\nReceived Equip.": "BL â„– Received",
    "T-Order or Ticket â„–": "T-Order or Ticket â„–",
    "Box â„– Instock": "Box â„– Instock",
    "Box â„– INSTOCK": "Box â„– Instock",
    "Rack â„–": "Rack â„–",
    "Well â„–": "Well â„–",
    " WELL": "Well â„–",
    "Remarks": "Remarks",
    "Old Serial â„– ": "Old Serial â„–",
    "Old Serial â„–": "Old Serial â„–",
    "Last updated Date": "Last Updated Date",
    "Last Updated Date": "Last Updated Date",
    "Update Done By": "Update Done By",
}

# â”€â”€â”€ GIALO CONFIGURATION â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
GIALO_SHEETS = {
    "LPC": "LPC",
    "CTL": "CTL",
    "SLB": "SLB",
}

GIALO_COL_MAP = {
    **WAHA_COL_MAP,
    "Date Sent from Waha ESP": "Date Sent",
    "Date Received at GIALO ESP": "Date Received",
    "Date Received at Waha ESP": "Date Received",
}

# â”€â”€â”€ SAMAH CONFIGURATION â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
SAMAH_SHEETS = [
    ("SLB", "SLB", 3),
    ("WSP's", "WSP", 5),
    ("NOVOMET", "NOVOMET", 6),
    ("BORETS  LPC", "LPC (BORETS)", 5),
    ("centilift data base ", "CTL", 5),
    ("VASCO & FRANKLIN", "VASCO & FRANKLIN", 2),
]

SAMAH_MAIN_COL_MAP = {
    "Sort Order": "Sort Order",
    "WOC_#": "WOC SKID â„–",
    "WOC â„–": "WOC SKID â„–",
    "EQUIP SOURCE ": "Equip. Source",
    "EQUIP SOURCE": "Equip. Source",
    "SOURCE ": "Equip. Source",
    "SOURCE": "Equip. Source",
    "F NO.": "Part â„–",
    "PART NO": "Part â„–",
    "Part No.": "Part â„–",
    "Serial  No": "Serial â„–",
    "Serial  â„–": "Serial â„–",
    "Serial No": "Serial â„–",
    "Equip Status": "Equip. Status",
    "Equipment Status": "Equip. Status",
    "Equip type": "Equip. Type",
    "Equipment Type": "Equip. Type",
    "WITH": "With",
    "With": "With",
    "Info check": "Info Check",
    "InfoCheck": "Info Check",
    "Description": "Description",
    "Series": "Series",
    "HP": "HP",
    "H.P.": "HP",
    "Volts": "Volts",
    "Amps": "Amps",
    "Stages": "Stages",
    "Pump Type": "Stages",
    "HS": "Hsg",
    "Hsg": "Hsg",
    "Thrust/   WC": "Thrust",
    "Thrust/ WC": "Thrust",
    "Thrust": "Thrust",
    "FIELD CONTROL": "Field Control",
    "Field Control": "Field Control",
    "Date RIH": "Date RIH",
    "Date POH": "Date POH",
    "ER'S â„–": "ER â„–",
    "ER No": "ER â„–",
    "Box â„–": "Box â„– for Repair",
    "Box No.": "Box â„– for Repair",
    "BL â„–": "BL â„– Sent",
    "B/L to Tripoli": "BL â„– Sent",
    "Date to Tripoli": "Date Sent",
    "Date Rec. From Trip.": "Date Received",
    "Date Received": "Date Received",
    "B/L from Tripoli": "BL â„– Received",
    "T-Order â„–": "T-Order or Ticket â„–",
    "Delivery Ticket No": "T-Order or Ticket â„–",
    "Box â„–2": "Box â„– Instock",
    "Rack â„–": "Rack â„–",
    "Rack No": "Rack â„–",
    "Rack No,": "Rack â„–",
    "Well â„–": "Well â„–",
    "Well No": "Well â„–",
    "Remarks": "Remarks",
    "Old Serial â„–": "Old Serial â„–",
    "Old serial number ": "Old Serial â„–",
    "Old serial number": "Old Serial â„–",
    "Old Ser. No": "Old Serial â„–",
    "Old Ser No.": "Old Serial â„–",
    "New Serial No": "Old Serial â„–",
    "NEW SERIAL NUMPER": "Old Serial â„–",
    "NEW SER NO.": "Old Serial â„–",
    "EXCHANGE SERIAL NUMPER": "Old Serial â„–",
    "UPDATE DONE BY": "Update Done By",
    "Updated by": "Update Done By",
    "Done By": "Update Done By",
    "NOTE": "Remarks",
    "TYPE OF UNIT ": "Description",
    "TYPE OF UNIT": "Description",
    "Last check phsically in yard 21-7-2016 ": None,
    "Last check phsically in yard": None,
    "Column1": None,
    " ": None,
}

SAMAH_VASCO_COL_MAP = {
    "Item": "Sort Order",
    "Serial  No": "Serial â„–",
    "Equip Status": "Equip. Status",
    "Equip type": "Equip. Type",
    "Description": "Description",
    "HP": "HP",
    "Volts": "Volts",
    "AMPS": "Amps",
    "Stages": "Stages",
    "Date RIH": "Date RIH",
    "Date POH": "Date POH",
    "Well No": "Well â„–",
    "Done By": "Update Done By",
    "EXCHANGE SERIAL NUMPER": "Old Serial â„–",
}


# ============================================================
# CLEANING LOOKUP MAPS
# ============================================================

import re

# ---------- EQUIP. STATUS ----------
FIELD_STATUS_ALIASES = {
    'WAHA': 'WAHA',
    'GIALO': 'GIALO',
    'GAILO': 'GIALO',
    'GALO': 'GIALO',
    'SAMAH': 'SAMAH',
    'DAHRA': 'DAHRA',
}

EQUIP_STATUS_GROUPS = {
    'INWELL': [
        'INWELL', 'IN-WELL', 'IN WELL',
    ],
    'INSTOCK': [
        'INSTOCK', 'INSTOK', 'IN-STOCK', 'IN STOCK', 'IN YARD', 'IN-YARD',
        'STAND BY', 'STAND-BY', 'RESTOCK', 'RESTOCKED', 'UNUSED',
    ],
    'REPAIR': [
        'REPAIR', 'REPAIRED', 'SERVICE', 'SERVICED', 'UPGRADED', 'UPGRADE',
        'SENT TO CTL', 'SENT TO LPC', 'SENT TO NOVO', 'SENT TO SLB',
        'SENT TO TRIPOLI', 'EX TO SLB', 'RETURN TO SLB', 'RETURNED BACK',
        'TRANSFER TO W.CON', 'TO SLB 103', 'EXCHANGED WITH CTL',
        'EXCHANGED WITH NOVA', 'EXCHANGED WITH SLB',
    ],
    'EXCHANGE': [
        'EXCHANGE', 'EXCHANGED', 'EXCHANG', 'EXCAHNGED',
    ],
    'RERUN': [
        'RERUN', 'SELECTED',
    ],
    'TRIPOLI RACK': [
        'TRIPOLI RACK', 'TRIPOLY RACK', 'TROPILRACK', 'T.R',
    ],
    'LOST IN HOLE': [
        'LOST IN HOLE',
    ],
    'JUNK': ['JUNK'],
    'NOT FOUND': ['NOT FOUND'],
    'OBSOLETE': ['OBSOLETE'],
    'SURPLUS': ['SURPLUS'],
    'USED': ['USED'],
    'CONSTRUCTION': ['CONSTRUCTION'],
    'CONTINER': ['CONTINER'],
    'UNKNOWN': ['NAN'],
}

# Flattened lookup generated from the grouped corrections above.
EQUIP_STATUS_MAP = {
    raw: corrected
    for corrected, raw_terms in EQUIP_STATUS_GROUPS.items()
    for raw in raw_terms
}

FIELD_STATUS_MAP = {
    **{f'IN {raw}': corrected for raw, corrected in FIELD_STATUS_ALIASES.items()},
    **{f'IN{raw}': corrected for raw, corrected in FIELD_STATUS_ALIASES.items()},
    **{f'SENT TO {raw}': f'SENT TO {corrected}' for raw, corrected in FIELD_STATUS_ALIASES.items()},
    **{f'TRANSFER TO {raw}': f'TRANSFER TO {corrected}' for raw, corrected in FIELD_STATUS_ALIASES.items()},
    **{f'TRANSFERRED TO {raw}': f'TRANSFER TO {corrected}' for raw, corrected in FIELD_STATUS_ALIASES.items()},
}

# ---------- EQUIP. TYPE ----------
EQUIP_TYPE_MAP = {
    'MOTOR': 'MOTOR',
    'PUMP': 'PUMP',
    'GPU': "Gas Handler",
    'SEAL': 'SEAL SECTION',
    'SEALSECTION': 'SEAL SECTION',
    'PROTECTOR': 'SEAL SECTION',
    'GASSEPARATOR': 'GAS SEPARATOR',
    'GASSEP': 'GAS SEPARATOR',
    'GSEP': 'GAS SEPARATOR',
    'GSEPARATOR': 'GAS SEPARATOR',
    'GASSEPERATOR': 'GAS SEPARATOR',
    'GASHANDLER': 'GAS HANDLER',
    'GASHAN': 'GAS HANDLER',
    'GASHANLER': 'GAS HANDLER',
    'GHANDLER': 'GAS HANDLER',
    'GHAN': 'GAS HANDLER',
    'AGH': 'GAS HANDLER',
    'VAPRO': 'GAS HANDLER',
    'SENSOR': 'SENSOR',
    'TRANSFORMER': 'TRANSFORMER',
    'SDTRANS': 'TRANSFORMER',
    'SUTRANS': 'TRANSFORMER',
    'VSD': 'VSD',
    'CABLE': 'CABLE',
    'SURFACECABLE': 'CABLE',
    'MLE': 'MLE',
    'MLEGUARD': 'MLE',
    'CABLEGUARD': 'CABLE GUARD',
    'CABLEGUARDFLAT': 'CABLE GUARD',
    'SHROUD': 'SHROUD',
    'INTAKE': 'INTAKE',
    'SURFACEPANEL': 'SURFACE PANEL',
    'SURFACEPANNEL': 'SURFACE PANEL',
    'SWITCHBOARD': 'SURFACE PANEL',
    'SANDFILTER': 'SAND FILTER',
    'UPPERSANDTRAP': 'SAND FILTER',
    'PRESSURESUB': 'PRESSURE SUB',
    'DISCHARGEPRESSURESUB': 'PRESSURE SUB',
    'FILTER': 'FILTER',
    'BANDINGBUCKLES': 'ACCESSORY',
    'BANDINGREEL': 'ACCESSORY',
    'BOLTONHEAD': 'ACCESSORY',
    'CONTROLLINEREEL': 'ACCESSORY',
    'GPU': 'GPU',
    'VASCO': 'UNKNOWN',
    'BPBSL': 'UNKNOWN',
    'REPAIR': 'UNKNOWN',
}

# ---------- INFO CHECK ----------
INFO_CHECK_MAP = {
    'OK': 'OK',
    'F': "USED",
    'OKNEW': 'OK',
    'GOOD': 'OK',
    'WSPOK': 'OK',
    'NEW': 'NEW',
    'BRANDNEW': 'NEW',
    'NEWEXC': 'NEW',
    'NEWWSP': 'NEW',
    'WSPNEW': 'NEW',
    'EX': 'EXCHANGE',
    'EXCH': 'EXCHANGE',
    'EXCHANG': 'EXCHANGE',
    'EXCHANGE': 'EXCHANGE',
    'EXCHANGENEW': 'EXCHANGE',
    'EXCHANGE-NEW': 'EXCHANGE',
    'EXCHANGE_NEW': 'EXCHANGE',
    'EXCHANGED': 'EXCHANGE',
    'EXCHANGEDE': 'EXCHANGE',
    'EXCHNGE': 'EXCHANGE',
    'EXCHNGED': 'EXCHANGE',
    'EXHANGED': 'EXCHANGE',
    'EXTCHANG': 'EXCHANGE',
    'WSPEXC': 'EXCHANGE',
    'REP': 'REPAIR',
    'REPAIR': 'REPAIR',
    'REPAIRED': 'REPAIR',
    'PEPAIRED': 'REPAIR',
    'REBAIRD': 'REPAIR',
    'REBARD': 'REPAIR',
    'REPED': 'REPAIR',
    'REPERD': 'REPAIR',
    'REPIARD': 'REPAIR',
    'REPIARED': 'REPAIR',
    'REPIRED': 'REPAIR',
    'REPARED': 'REPAIR',
    'SLBREP': 'REPAIR',
    'SPIREP': 'REPAIR',
    'WESPREP': 'REPAIR',
    'WRPREP': 'REPAIR',
    'WSPREP': 'REPAIR',
    'WSPREPAIR': 'REPAIR',
    'ESPREP': 'REPAIR',
    'RERUN': 'RERUN',
    'RERUNN': 'RERUN',
    'REUN': 'RERUN',
    'WSPRERUN': 'RERUN',
    'RESTOCK': 'RESTOCK',
    'RST': 'RESTOCK',
    'R': 'RESTOCK',
    'RE': 'RESTOCK',
    'REWIND': 'REWIND',
    'SERVICED': 'SERVICED',
    'DRYOUT': 'DRYOUT',
    'DRYOUTUMB': 'DRYOUT',
    'UPGRADE': 'UPGRADE',
    'LOST': 'LOST IN HOLE',
    'LOSTIN': 'LOST IN HOLE',
    'LOSTINHOLE': 'LOST IN HOLE',
    'NOTFOUND': 'NOT FOUND',
    'NOTGOOD': 'NOT GOOD',
    'BAD': 'NOT GOOD',
    'OLD': 'USED',
    'UNUSED': 'UNUSED',
    'USED': 'USED',
    'FOC': 'FOC',
    'MONELESP': 'MONEL ESP',
    'FIELDTRANS': 'FIELD TRANSFER',
    'FROMDAHRA': 'FIELD TRANSFER',
    'FROMGAILO': 'FIELD TRANSFER',
    'FROMGIALO': 'FIELD TRANSFER',
    'FROMWAHA': 'FIELD TRANSFER',
    'ADDDAHRA': 'FIELD TRANSFER',
    'ADDGAILO': 'FIELD TRANSFER',
    'ADDGIALO': 'FIELD TRANSFER',
    'WSP': 'WSP',
    'WAHAOWNED': 'WSP',
    'SI': 'STUCK IN',
    'SHAFTSPLINE': 'STUCK IN',
    'NOTE': 'SEE NOTE',
    'SEENOTE': 'SEE NOTE',
    'INSTOCK': 'UNKNOWN',
}


# ============================================================
# PER-VALUE CLEANING FUNCTIONS
# ============================================================

def _clean_equip_status_value(val):
    """Standardize a single Equip. Status value."""
    if pd.isna(val):
        return 'UNKNOWN'

    s = str(val).strip().upper()

    # Remove numeric prefixes like "1-", "2-"
    s = re.sub(r'^\d+[\s\-_]+', '', s)

    # Remove dashes/underscores/spaces for map lookup
    s_lookup = s.replace('-', '').replace('_', '').replace(' ', '')

    # Direct grouped map lookup
    if s in FIELD_STATUS_MAP:
        return FIELD_STATUS_MAP[s]
    if s_lookup in FIELD_STATUS_MAP:
        return FIELD_STATUS_MAP[s_lookup]
    if s in EQUIP_STATUS_MAP:
        return EQUIP_STATUS_MAP[s]
    if s_lookup in EQUIP_STATUS_MAP:
        return EQUIP_STATUS_MAP[s_lookup]

    # Pattern: "EXCHANGE 13-10-2021"
    if re.match(r'^EXCHANGE\s+\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$', s):
        return 'EXCHANGE'

    sent_or_transfer = re.match(r'^(SENT TO|TRANSFER(?:RED)? TO|RETURN TO)\s+(.+)$', s)
    if sent_or_transfer:
        destination = sent_or_transfer.group(2).strip()
        destination_lookup = destination.replace('-', '').replace('_', '').replace(' ', '')
        if destination in FIELD_STATUS_ALIASES:
            corrected_destination = FIELD_STATUS_ALIASES[destination]
        elif destination_lookup in FIELD_STATUS_ALIASES:
            corrected_destination = FIELD_STATUS_ALIASES[destination_lookup]
        else:
            return 'REPAIR'

        action = sent_or_transfer.group(1)
        if action == 'SENT TO':
            return f'SENT TO {corrected_destination}'
        return f'TRANSFER TO {corrected_destination}'

    # Contains-based fallback
    if 'EXCHANGE' in s:
        return 'EXCHANGE'
    if 'RESTOCK' in s:
        return 'INSTOCK'
    if 'REPAIR' in s or 'SERVICE' in s or 'UPGRADE' in s:
        return 'REPAIR'
    if 'RERUN' in s or 'SELECTED' in s:
        return 'RERUN'
    if 'LOST' in s:
        return 'LOST IN HOLE'
    if 'JUNK' in s:
        return 'JUNK'
    if 'NOT FOUND' in s:
        return 'NOT FOUND'
    if 'OBSOLETE' in s:
        return 'OBSOLETE'
    if 'SURPLUS' in s:
        return 'SURPLUS'
    if 'USED' in s:
        return 'USED'
    if 'CONSTRUCTION' in s:
        return 'CONSTRUCTION'
    if 'CONTINER' in s:
        return 'CONTINER'
    if 'TRIPOLI' in s or 'RACK' in s:
        return 'TRIPOLI RACK'
    if 'INWELL' in s or 'IN WELL' in s or 'IN-WELL' in s:
        return 'INWELL'
    if 'INSTOCK' in s or 'INSTOK' in s or 'IN STOCK' in s or 'IN-STOCK' in s or 'YARD' in s:
        return 'INSTOCK'
    for raw_field, corrected_field in FIELD_STATUS_ALIASES.items():
        if raw_field in s:
            if 'SENT' in s:
                return f'SENT TO {corrected_field}'
            if 'TRANSFER' in s:
                return f'TRANSFER TO {corrected_field}'
            return corrected_field

    return s if s else 'UNKNOWN'


def _clean_equip_type_value(val):
    """Standardize a single Equip. Type value."""
    if pd.isna(val):
        return 'UNKNOWN'

    s = str(val).strip().upper()
    s_orig = s

    # Remove numeric prefixes and leading punctuation
    s = re.sub(r'^\d+[\s\-_]+', '', s)
    s = re.sub(r'^[\s\-_]+', '', s)

    # Normalize for map lookup: remove periods, spaces, dashes, underscores
    s_norm = s.replace('.', '').replace(' ', '').replace('-', '').replace('_', '')

    if s_norm in EQUIP_TYPE_MAP:
        return EQUIP_TYPE_MAP[s_norm]

    # Contains-based fallback (use s_orig so spacing variants are caught)
    if 'MOTOR' in s_orig:
        return 'MOTOR'
    if 'PUMP' in s_orig:
        return 'PUMP'
    if 'SEAL' in s_orig or 'PROTECTOR' in s_orig:
        return 'SEAL SECTION'
    if ('GAS SEP' in s_orig or 'GAS-SEP' in s_orig or 'G.SEP' in s_orig
            or 'GAS.SEP' in s_orig or 'G SEP' in s_orig
            or 'G-SEPARATOR' in s_orig or 'GASSEPARATOR' in s_orig):
        return 'GAS SEPARATOR'
    if s_norm == 'GS':
        return 'GAS SEPARATOR'
    if ('AGH' in s_orig or 'GAS HAND' in s_orig or 'GAS HAN' in s_orig
            or 'VAPRO' in s_orig or 'G.HANDLER' in s_orig
            or 'GAS HANDLER' in s_orig):
        return 'GAS HANDLER'
    if 'SENSOR' in s_orig:
        return 'SENSOR'
    if 'TRANSFORMER' in s_orig or 'S.D TRANS' in s_orig or 'S.U TRANS' in s_orig:
        return 'TRANSFORMER'
    if 'SWITCH BOARD' in s_orig:
        return 'SURFACE PANEL'
    if 'VSD' in s_orig:
        return 'VSD'
    if 'CABLE' in s_orig and 'GUARD' not in s_orig and 'MLE' not in s_orig:
        return 'CABLE'
    if 'MLE' in s_orig:
        return 'MLE'
    if 'CABLE GUARD' in s_orig:
        return 'CABLE GUARD'
    if 'SHROUD' in s_orig:
        return 'SHROUD'
    if 'INTAKE' in s_orig and 'GAS' not in s_orig:
        return 'INTAKE'
    if 'SURFACE PANEL' in s_orig or 'SURFACE PANNEL' in s_orig:
        return 'SURFACE PANEL'
    if 'SAND' in s_orig or ('FILTER' in s_orig and 'GAS' not in s_orig):
        return 'SAND FILTER'
    if 'PRESSURE SUB' in s_orig:
        return 'PRESSURE SUB'
    if 'BANDING' in s_orig or 'BOLT' in s_orig or 'CONTROL LINE' in s_orig:
        return 'ACCESSORY'
    if 'GPU' in s_orig:
        return 'GPU'

    return s if s else 'UNKNOWN'


def _clean_info_check_value(val):
    """Standardize a single Info Check value."""
    if pd.isna(val):
        return 'UNKNOWN'

    s = str(val).strip().upper()

    # Strip leading/trailing punctuation
    s = re.sub(r'^[\s\-_]+', '', s)
    s = re.sub(r'[\s\-_]+$', '', s)

    # Normalize for map lookup
    s_norm = s.replace('-', '').replace('_', '').replace(' ', '').replace('.', '')

    if s in INFO_CHECK_MAP:
        return INFO_CHECK_MAP[s]
    if s_norm in INFO_CHECK_MAP:
        return INFO_CHECK_MAP[s_norm]

    # Date-shaped entries
    if re.match(r'^EXCHANGE\s+\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$', s):
        return 'EXCHANGE'
    if re.match(r'^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$', s):
        return 'DATE_ENTRY'
    if re.match(r'^\d{4}-\d{2}-\d{2}', s):
        return 'DATE_ENTRY'

    # Contains-based fallback
    if 'EXCHANGE' in s and 'NEW' in s:
        return 'EXCHANGE'
    if 'EXCHANGE' in s:
        return 'EXCHANGE'
    if 'REPAIR' in s:
        return 'REPAIR'
    if 'RERUN' in s:
        return 'RERUN'
    if 'RESTOCK' in s:
        return 'RESTOCK'
    if 'REWIND' in s:
        return 'REWIND'
    if 'DRYOUT' in s or 'DRY OUT' in s:
        return 'DRYOUT'
    if 'SERVICED' in s or 'SERVICE' in s:
        return 'SERVICED'
    if 'UPGRADE' in s:
        return 'UPGRADE'
    if 'LOST' in s:
        return 'LOST IN HOLE'
    if 'NOT FOUND' in s:
        return 'NOT FOUND'
    if 'NOT GOOD' in s or 'BAD' in s:
        return 'NOT GOOD'
    if 'OK' in s:
        return 'OK'
    if 'NEW' in s:
        return 'NEW'
    if 'GOOD' in s:
        return 'OK'
    if 'UNUSED' in s:
        return 'UNUSED'
    if 'USED' in s or 'OLD' in s:
        return 'USED'
    if 'FOC' in s:
        return 'FOC'
    if 'MONEL' in s:
        return 'MONEL ESP'
    if 'FIELD-TRANS' in s or 'FROM ' in s:
        return 'FIELD TRANSFER'
    if 'WSP' in s:
        return 'WSP'
    if 'S.I' in s or 'STUCK' in s or 'SPLINE' in s:
        return 'STUCK IN'
    if 'NOTE' in s or 'SEE' in s:
        return 'SEE NOTE'
    if 'INSTOCK' in s:
        return 'UNKNOWN'

    return s if s else 'UNKNOWN'


# â”€â”€â”€ HELPER FUNCTIONS â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def log(msg):
    print(f"  {msg}")


def truncate_at_summary(df):
    """Detect and remove footer/summary tables below the main data."""
    sort_col = None
    serial_col = None

    for col in df.columns:
        col_str = str(col).strip().lower().replace("\n", " ")
        if col_str in ("sort order", "sort  order", "item no.", "item"):
            sort_col = col
            break

    for col in df.columns:
        col_str = str(col).strip().lower().replace("\n", " ")
        if "serial" in col_str:
            serial_col = col
            break

    if sort_col is None:
        return df

    summary_keywords = {
        "total", "equip type", "equip. type", "motors", "pumps",
        "prot.", "gas sep.", "agh",
    }

    for i in range(len(df)):
        val = str(df.iloc[i][sort_col]).strip().lower()
        if val in summary_keywords:
            return df.iloc[:i].copy()

    sort_numeric = pd.to_numeric(df[sort_col], errors="coerce")
    last_valid_sort = sort_numeric.last_valid_index()

    if last_valid_sort is not None:
        pos = df.index.get_loc(last_valid_sort)
        buffer_end = min(pos + 1, len(df))

        if serial_col is not None:
            for j in range(pos + 1, min(pos + 20, len(df))):
                serial_val = str(df.iloc[j][serial_col]).strip()
                if serial_val and serial_val != "nan":
                    buffer_end = j + 1
                else:
                    break

        return df.iloc[:buffer_end].copy()

    return df


def read_excel_sheet(filepath, sheet_name, header_row):
    df = pd.read_excel(filepath, sheet_name=sheet_name, header=header_row)
    df = df.dropna(how="all")
    df = truncate_at_summary(df)
    return df


def read_encrypted_excel(filepath, password, sheet_name, header_row):
    with open(filepath, "rb") as f:
        decrypted = io.BytesIO()
        ms = msoffcrypto.OfficeFile(f)
        ms.load_key(password=password)
        ms.decrypt(decrypted)
    df = pd.read_excel(decrypted, sheet_name=sheet_name, header=header_row)
    df = df.dropna(how="all")
    df = truncate_at_summary(df)
    return df


def map_columns(df, col_map, field, company):
    """Map source columns to unified schema."""
    n_rows = len(df)
    mapped = pd.DataFrame(index=range(n_rows))

    source_to_unified = {}
    for src_col in df.columns:
        src_col_str = str(src_col).strip() if pd.notna(src_col) else ""
        if src_col in col_map:
            unified_name = col_map[src_col]
            if unified_name is not None:
                source_to_unified[src_col] = unified_name
        elif src_col_str in col_map:
            unified_name = col_map[src_col_str]
            if unified_name is not None:
                source_to_unified[src_col] = unified_name

    for unified_col in UNIFIED_COLUMNS:
        if unified_col == "Field":
            mapped[unified_col] = field
        elif unified_col == "Company":
            mapped[unified_col] = company
        else:
            source_cols = [s for s, u in source_to_unified.items() if u == unified_col]
            if source_cols:
                for sc in source_cols:
                    if sc in df.columns:
                        vals = df[sc].reset_index(drop=True)
                        if unified_col not in mapped.columns or mapped[unified_col].isna().all():
                            mapped[unified_col] = vals.values
                        else:
                            mask = mapped[unified_col].isna()
                            if mask.any():
                                mapped.loc[mask, unified_col] = vals[mask].values
            else:
                mapped[unified_col] = np.nan

    return mapped


def safe_upper(val):
    if pd.isna(val):
        return val
    return str(val).upper()


# â”€â”€â”€ COLUMN-LEVEL CLEANING FUNCTIONS â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def clean_equip_source(df):
    """Clean the 'Equip. Source' column."""
    col = "Equip. Source"
    if col not in df.columns:
        return df

    s = df[col].copy().astype(str)

    replacements = [
        ("ADD DAHRA", "DAHRA"),
        ("ADD GAILO", "GIALO"),
        ("ADD GIALO", "GIALO"),
        ("BRAN NEW", "NEW"),
        ("BRAND NEW", "NEW"),
        ("dahra", "DAHRA"),
        ("FROM CONSTRUCTION", "CONSTRUCTION"),
    ]
    for old, new in replacements:
        s = s.str.replace(old, new, regex=False)

    s = s.str.upper()

    post_replacements = [
        ("PRAND NEW ", "NEW"),
        ("PRAND NEW", "NEW"),
        ("GAILO 19-12-2UNKNOWN17", "GIALO"),
        ("FIELD 1UNKNOWN3", "FIELD 103"),
        ("GALO", "GIALO"),
        ("GAILO", "GIALO"),
    ]
    for old, new in post_replacements:
        s = s.str.replace(old, new, regex=False)

    s = s.str.replace("FROM ", "", regex=False)
    s = s.str.replace("FROM", "", regex=False)
    s = s.str.replace("GIGIALOALO", "GIALO", regex=False)
    s = s.replace({"nan": "UNKNOWN", "0": "UNKNOWN", "`": "UNKNOWN", "": "UNKNOWN", "None": "UNKNOWN"})
    s = s.str.strip()
    s = s.replace({"": "UNKNOWN"})

    df[col] = s
    return df


def clean_equip_status(df):
    """Standardize 'Equip. Status' using full per-value logic."""
    col = "Equip. Status"
    if col not in df.columns:
        return df
    df[col] = df[col].apply(_clean_equip_status_value)
    return df


def clean_equip_type(df):
    """Standardize 'Equip. Type' using full per-value logic."""
    col = "Equip. Type"
    if col not in df.columns:
        return df
    df[col] = df[col].apply(_clean_equip_type_value)
    return df


def clean_info_check(df):
    """Standardize 'Info Check' using full per-value logic."""
    col = "Info Check"
    if col not in df.columns:
        return df
    df[col] = df[col].apply(_clean_info_check_value)
    return df


def clean_part_number(df):
    """Clean Part â„– column."""
    col = "Part â„–"
    if col not in df.columns:
        return df
    s = df[col].copy().astype(str)
    s = s.replace({"nan": "UNKNOWN", "None": "UNKNOWN", "": "UNKNOWN"})
    s = s.str.strip()
    s = s.replace({"": "UNKNOWN"})
    df[col] = s
    return df


def clean_dates(df):
    """Coerce date columns to datetime, fix known bad values."""
    date_cols = ["Date RIH", "Date POH", "Date Sent", "Date Received", "Last Updated Date"]

    bad_dates = {
        "21/11/2014": pd.Timestamp(2014, 11, 21),
        "25--9-25": pd.Timestamp(2025, 9, 25),
        "32-7-25": pd.Timestamp(2025, 7, 31),
        "30/11/2025": pd.Timestamp(2025, 11, 30),
        "22-1-2021": pd.Timestamp(2021, 1, 22),
        "17-4-13": pd.Timestamp(2013, 4, 17),
        "NA": pd.NaT,
        "N/A": pd.NaT,
        "SENT W/motor": pd.NaT,
        "1DL9G-68935": pd.NaT,
    }

    for col in date_cols:
        if col not in df.columns:
            continue
        for bad_val, good_val in bad_dates.items():
            mask = df[col].astype(str) == bad_val
            if mask.any():
                df.loc[mask, col] = good_val
        df[col] = pd.to_datetime(df[col], errors="coerce", dayfirst=True)

    return df


def filter_valid_rows(df):
    """Remove rows where Sort Order is not a valid number and Serial â„– is also empty."""
    if "Sort Order" not in df.columns:
        return df

    sort_numeric = pd.to_numeric(df["Sort Order"], errors="coerce")
    serial_valid = (
        df["Serial â„–"].notna()
        & (df["Serial â„–"].astype(str).str.strip() != "")
        & (df["Serial â„–"].astype(str) != "nan")
    )
    keep = sort_numeric.notna() | serial_valid
    return df[keep].copy()


def convert_serial_to_string(df):
    """Ensure Serial â„– is always a clean string."""
    col = "Serial â„–"
    if col not in df.columns:
        return df

    def to_str(v):
        if pd.isna(v):
            return np.nan
        s = str(v)
        if s.endswith(".0"):
            s = s[:-2]
        return s.strip()

    df[col] = df[col].apply(to_str)
    return df


# â”€â”€â”€ READING PHASE â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def read_waha():
    print("\nðŸ“‚ Reading WAHA field data...")
    all_dfs = []

    for sheet_name, company in WAHA_SHEETS.items():
        try:
            df = read_excel_sheet(WAHA_FILE, sheet_name, header_row=7)
            log(f"âœ“ {sheet_name} ({company}): {len(df)} rows")
            mapped = map_columns(df, WAHA_COL_MAP, "WAHA", company)
            all_dfs.append(mapped)
        except Exception as e:
            log(f"âœ— {sheet_name}: {e}")

    if all_dfs:
        result = pd.concat(all_dfs, ignore_index=True)
        print(f"  Total WAHA rows: {len(result)}")
        return result
    return pd.DataFrame(columns=UNIFIED_COLUMNS)


def read_gialo():
    print("\nðŸ“‚ Reading GIALO field data...")
    all_dfs = []

    for sheet_name, company in GIALO_SHEETS.items():
        try:
            df = read_excel_sheet(GIALO_FILE, sheet_name, header_row=7)
            log(f"âœ“ {sheet_name} ({company}): {len(df)} rows")
            mapped = map_columns(df, GIALO_COL_MAP, "GIALO", company)
            all_dfs.append(mapped)
        except Exception as e:
            log(f"âœ— {sheet_name}: {e}")

    if all_dfs:
        result = pd.concat(all_dfs, ignore_index=True)
        print(f"  Total GIALO rows: {len(result)}")
        return result
    return pd.DataFrame(columns=UNIFIED_COLUMNS)


def read_samah():
    print("\nðŸ“‚ Reading SAMAH field data...")
    all_dfs = []

    with open(SAMAH_FILE, "rb") as f:
        decrypted = io.BytesIO()
        ms = msoffcrypto.OfficeFile(f)
        ms.load_key(password=SAMAH_PASSWORD)
        ms.decrypt(decrypted)

    for sheet_name, company, header_row in SAMAH_SHEETS:
        try:
            df = pd.read_excel(decrypted, sheet_name=sheet_name, header=header_row)
            df = df.dropna(how="all")
            df = truncate_at_summary(df)
            log(f"âœ“ {sheet_name} ({company}): {len(df)} rows")

            if company == "VASCO & FRANKLIN":
                mapped = map_columns(df, SAMAH_VASCO_COL_MAP, "SAMAH", company)
            else:
                mapped = map_columns(df, SAMAH_MAIN_COL_MAP, "SAMAH", company)

            all_dfs.append(mapped)
        except Exception as e:
            log(f"âœ— {sheet_name}: {e}")

    if all_dfs:
        result = pd.concat(all_dfs, ignore_index=True)
        print(f"  Total SAMAH rows: {len(result)}")
        return result
    return pd.DataFrame(columns=UNIFIED_COLUMNS)


# â”€â”€â”€ CLEANING PHASE â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def clean_data(df):
    """Apply all cleaning operations."""
    print("\nðŸ§¹ Cleaning data...")

    log("Cleaning Equip. Source...")
    df = clean_equip_source(df)

    log("Standardizing Equip. Status...")
    df = clean_equip_status(df)

    log("Standardizing Equip. Type...")
    df = clean_equip_type(df)

    log("Standardizing Info Check...")
    df = clean_info_check(df)

    log("Cleaning Part â„–...")
    df = clean_part_number(df)

    log("Cleaning dates...")
    df = clean_dates(df)

    log("Converting Serial â„– to string...")
    df = convert_serial_to_string(df)

    log("Filtering valid rows...")
    df = filter_valid_rows(df)

    print(f"  Rows after cleaning: {len(df)}")
    return df


# â”€â”€â”€ OUTPUT PHASE â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def style_worksheet(ws, num_rows, num_cols, is_table=False):
    """Apply styling to the worksheet."""
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    data_font = Font(name="Calibri", size=10)
    data_alignment = Alignment(vertical="center", wrap_text=False)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    for col_idx in range(1, num_cols + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = thin_border

    even_fill = PatternFill(start_color="F2F7FB", end_color="F2F7FB", fill_type="solid")
    for row_idx in range(2, num_rows + 2):
        for col_idx in range(1, num_cols + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = data_font
            cell.alignment = data_alignment
            cell.border = thin_border
            if row_idx % 2 == 0:
                cell.fill = even_fill

    col_widths = {
        "Field": 10, "Company": 18, "Sort Order": 10, "WOC SKID â„–": 15,
        "Equip. Source": 18, "Part â„–": 16, "Serial â„–": 20,
        "Equip. Status": 16, "Equip. Type": 14, "Info Check": 12,
        "Description": 25, "Series": 10, "HP": 10, "Volts": 10,
        "Amps": 10, "Stages": 10, "Hsg": 8, "Thrust": 10, "With": 10,
        "Field Control": 16, "Date RIH": 14, "Date POH": 14, "ER â„–": 12,
        "Box â„– for Repair": 16, "Date Sent": 14, "BL â„– Sent": 16,
        "Date Received": 14, "BL â„– Received": 16, "T-Order or Ticket â„–": 20,
        "Box â„– Instock": 14, "Rack â„–": 12, "Well â„–": 12, "Remarks": 30,
        "Old Serial â„–": 18, "Last Updated Date": 16, "Update Done By": 14,
    }

    for col_idx in range(1, num_cols + 1):
        col_letter = get_column_letter(col_idx)
        col_name = ws.cell(row=1, column=col_idx).value
        width = col_widths.get(col_name, 15)
        ws.column_dimensions[col_letter].width = width

    date_col_names = ["Date RIH", "Date POH", "Date Sent", "Date Received", "Last Updated Date"]
    for col_idx in range(1, num_cols + 1):
        col_name = ws.cell(row=1, column=col_idx).value
        if col_name in date_col_names:
            for row_idx in range(2, num_rows + 2):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.number_format = "DD-MM-YYYY"

    ws.freeze_panes = "C2"

    if not is_table:
        ws.auto_filter.ref = f"A1:{get_column_letter(num_cols)}{num_rows + 1}"

    ws.row_dimensions[1].height = 30


def write_output(waha_df, gialo_df, samah_df, combined_df):
    """Write the unified database to Excel with formatting and protection."""
    print("\nðŸ“ Writing output file...")

    passwords = {
        "WAHA": "waha2026",
        "GIALO": "gialo2026",
        "SAMAH": "samah2026",
    }

    field_sheets = {
        "WAHA": waha_df,
        "GIALO": gialo_df,
        "SAMAH": samah_df,
    }

    if os.path.exists(OUTPUT_FILE):
        try:
            with open(OUTPUT_FILE, "a"):
                pass
        except PermissionError:
            print(f"\nâŒ ERROR: Cannot write to {OUTPUT_FILE}")
            print("   The file is open in another program (e.g., Excel).")
            print("   Please close it and re-run the script.")
            sys.exit(1)

    num_cols = len(UNIFIED_COLUMNS)
    table_names = {
        "WAHA": "WAHA_Data",
        "GIALO": "GIALO_Data",
        "SAMAH": "SAMAH_Data",
    }

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        for sheet_name, df in field_sheets.items():
            if len(df) == 0:
                log(f"âš  {sheet_name}: No data, creating empty sheet")
                empty_df = pd.DataFrame(columns=UNIFIED_COLUMNS)
                empty_df.to_excel(writer, sheet_name=sheet_name, index=False)
            else:
                df.to_excel(writer, sheet_name=sheet_name, index=False)
            log(f"âœ“ {sheet_name}: {len(df)} rows written")

        wb = writer.book
        for sheet_name in field_sheets:
            ws = wb[sheet_name]
            n_rows = ws.max_row
            last_col = get_column_letter(num_cols)
            table_ref = f"A1:{last_col}{n_rows}"
            tbl_name = table_names[sheet_name]

            tbl = Table(displayName=tbl_name, ref=table_ref)
            tbl.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium2",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False,
            )
            ws.add_table(tbl)
            log(f"âœ“ Created Excel Table '{tbl_name}' in {sheet_name}")

        for sheet_name in field_sheets:
            ws = wb[sheet_name]
            num_rows = ws.max_row - 1
            style_worksheet(ws, num_rows, num_cols, is_table=True)

            if sheet_name in passwords:
                ws.protection = SheetProtection(
                    sheet=True,
                    password=passwords[sheet_name],
                    autoFilter=False,
                    sort=False,
                )

    print(f"\nâœ… Output saved to: {OUTPUT_FILE}")
    print(f"   File size: {os.path.getsize(OUTPUT_FILE) / 1024 / 1024:.1f} MB")


# â”€â”€â”€ VERIFICATION â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def verify_output(waha_df, gialo_df, samah_df, combined_df):
    """Run verification checks on the output."""
    print("\nðŸ” Running verification checks...")

    total = len(waha_df) + len(gialo_df) + len(samah_df)
    assert len(combined_df) == total, f"Row count mismatch: {len(combined_df)} != {total}"
    log(f"âœ“ Row counts match: {total} total")

    fields = combined_df["Field"].unique()
    for f in ["WAHA", "GIALO", "SAMAH"]:
        if f in fields:
            log(f"âœ“ Field '{f}' present")
        else:
            log(f"âš  Field '{f}' missing from combined data")

    companies = combined_df["Company"].unique()
    log(f"âœ“ {len(companies)} companies found: {sorted(companies)}")

    if "Equip. Source" in combined_df.columns:
        bad_values = ["BRAN NEW", "BRAND NEW", "ADD DAHRA", "ADD GAILO"]
        for bv in bad_values:
            count = (combined_df["Equip. Source"] == bv).sum()
            if count > 0:
                log(f"âš  Found {count} rows with uncleaned '{bv}' in Equip. Source")
            else:
                log(f"âœ“ No '{bv}' in Equip. Source")

    if "Equip. Status" in combined_df.columns:
        null_count = combined_df["Equip. Status"].isna().sum()
        if null_count > 0:
            log(f"âš  {null_count} null values in Equip. Status")
        else:
            log(f"âœ“ No null Equip. Status")

    # Show value distribution for the three standardized columns
    for col in ["Equip. Status", "Equip. Type", "Info Check"]:
        if col in combined_df.columns:
            print(f"\nðŸ“Š {col} value counts:")
            for val, cnt in combined_df[col].value_counts().head(20).items():
                print(f"    {val}: {cnt}")

    print("\nðŸ“Š Summary by Field:")
    for field in ["WAHA", "GIALO", "SAMAH"]:
        field_df = combined_df[combined_df["Field"] == field]
        print(f"\n  {field}: {len(field_df)} rows")
        if len(field_df) > 0:
            for company, count in field_df["Company"].value_counts().items():
                print(f"    {company}: {count}")

    print("\n" + "=" * 60)
    print("ðŸŽ‰ Database build complete!")
    print(f"   Output: {OUTPUT_FILE}")
    print(f"   Total rows: {len(combined_df)}")
    print(f"   Fields: {len(fields)}")
    print(f"   Companies: {len(companies)}")
    print("=" * 60)

    print("\nðŸ”’ Sheet Protection:")
    print("   WAHA:       Password = waha2026")
    print("   GIALO:      Password = gialo2026")
    print("   SAMAH:      Password = samah2026")


# â”€â”€â”€ MAIN â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def main():
    print("=" * 60)
    print("  ESP Unified Inventory Database Builder")
    print(f"  {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 60)

    waha_df = read_waha()
    gialo_df = read_gialo()
    samah_df = read_samah()

    waha_df = clean_data(waha_df)
    gialo_df = clean_data(gialo_df)
    samah_df = clean_data(samah_df)

    combined_df = pd.concat([waha_df, gialo_df, samah_df], ignore_index=True)

    for col in UNIFIED_COLUMNS:
        if col not in combined_df.columns:
            combined_df[col] = np.nan
    combined_df = combined_df[UNIFIED_COLUMNS]
    waha_df = waha_df[UNIFIED_COLUMNS] if len(waha_df) > 0 else pd.DataFrame(columns=UNIFIED_COLUMNS)
    gialo_df = gialo_df[UNIFIED_COLUMNS] if len(gialo_df) > 0 else pd.DataFrame(columns=UNIFIED_COLUMNS)
    samah_df = samah_df[UNIFIED_COLUMNS] if len(samah_df) > 0 else pd.DataFrame(columns=UNIFIED_COLUMNS)

    write_output(waha_df, gialo_df, samah_df, combined_df)
    verify_output(waha_df, gialo_df, samah_df, combined_df)


if __name__ == "__main__":
    main()
