"""Fetch Schnell IoT project-wise SLC panel status from ThingsBoard API and export to Excel."""

import argparse
import html
import json
import os
import smtplib
import socket
import time
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

DEFAULT_BASE_URL = "https://schnelliot.in"
DEFAULT_OUTPUT = "Schnell_IoT_all_Project_Status.xlsx"
DEFAULT_EMAIL_HTML = "Schnell_IoT_Email_Dashboard.html"
ONLINE_THRESHOLD_SEC = 14400  # 4 hours, matching ThingsBoard Panel List & slc_test_chart_v1
IST_TZ = timezone(timedelta(hours=5, minutes=30))
CCMC_ALLOWED_ZONES = {"CJB-N", "CJB-S", "CJB-W"}
SMART_METER_CUSTOMERS = {"5B INNOVATIONS", "Bangalore (BBMP)"}

HEADERS = [
    "Customer",
    "O&M",
    "Project ",
    "Total SLC Panels",
    "Online",
    "Real Offline",
    "Offline (PF)",
    "Panel Not Received Even Once",
    "Mcb Trip",
    "Meter Communication Failure",
    ">7 Days offline",
    ">30 Days Offline",
    ">180 Days Offline",
    ">365 Days Offline",
    "SLA Percentage",
]

CONSOLIDATED_B2B_HEADERS = [
    "Customer",
    "Project Count",
    "Total SLC Panels",
    "Online",
    "Real Offline",
    "Offline (PF)",
    "Panel Not Received Even Once",
    "Mcb Trip",
    "Meter Communication Failure",
    ">7 Days offline",
    ">30 Days Offline",
    ">180 Days Offline",
    ">365 Days Offline",
    "SLA Percentage",
]

DEFAULT_OM_MAP = {
    ("5B INNOVATIONS", "BCCC"): "Schnell",
    ("5B INNOVATIONS", "BSCC"): "Schnell",
    ("5B INNOVATIONS", "BWCC"): "Schnell",
    ("AP Demo", "AP"): "Demo",
    ("Alcon", "Alcon-Goa"): "Demo",
    ("Apex", "Arani"): "Schnell",
    ("Apex", "Avadi"): "Schnell",
    ("Apex", "Nellikuppam"): "Schnell",
    ("Apex", "Ponneri"): "Schnell",
    ("Apex", "Sholinghur"): "Schnell",
    ("Apex", "Thirukovilur"): "Schnell",
    ("Apex", "Ulundurpettai"): "Schnell",
    ("Apex", "Vandavasi"): "Schnell",
    ("Bajaj Electricals Ltd", "Balangir"): "B2B",
    ("Bajaj Electricals Ltd", "Bhadrak"): "B2B",
    ("Bajaj Electricals Ltd", "Boudhgarh"): "B2B",
    ("Bajaj Electricals Ltd", "Kandhamal"): "B2B",
    ("Bajaj Electricals Ltd", "Nayagarh"): "B2B",
    ("Bajaj Electricals Ltd", "Nuapada"): "B2B",
    ("Bajaj Electricals Ltd", "Sonepur"): "B2B",
    ("Balajee Electricals", "Karur"): "B2B",
    ("Balaji Traders", "HosurBT"): "B2B",
    ("Bangalore (BBMP)", "Bommanahali"): "Schnell",
    ("Bangalore (BBMP)", "EAST"): "Schnell",
    ("CCMC", "CJB"): "Schnell",
    ("CSML", "KSC"): "Schnell",
    ("CSML", "KSCOthers"): "Schnell",
    ("Chitradurga Highways Pvt Ltd", "CHPL"): "B2B",
    ("DEMO", "Bajaj"): "Demo",
    ("DEMO", "DEMO"): "Demo",
    ("DEMO", "IPC3P"): "Demo",
    ("DEMO", "NHAI"): "Demo",
    ("DEMO", "NHAI-DEMO"): "Demo",
    ("DEMO", "NethajiSubashDock1"): "Demo",
    ("DEMO", "POC"): "Demo",
    ("DEMO", "smDemo"): "Demo",
    ("DR Traders", "Trichy"): "Demo",
    ("Delight Engineering", "Ambasamudram"): "B2B",
    ("Delight Engineering", "Colachal"): "B2B",
    ("Delight Engineering", "Kadayanallur"): "B2B",
    ("Delight Engineering", "Kollencode"): "B2B",
    ("Delight Engineering", "Kottakuppam"): "B2B",
    ("Delight Engineering", "Sengottai"): "B2B",
    ("Delight Engineering", "Sivakasi"): "B2B",
    ("Delight Engineering", "Thiruchendur"): "B2B",
    ("Delight Engineering", "Thirutanni"): "B2B",
    ("Demo-signify", "Demo"): "Demo",
    ("Demo-signify", "Signify-Chennai"): "Demo",
    ("ECMC", "ERO"): "Schnell",
    ("FMDA", "GMDA"): "Demo",
    ("FMDA", "Haryana"): "B2B",
    ("GED", "GOA"): "Schnell",
    ("GMDA", "Gurugram"): "B2B",
    ("Hariway Line (P) Ltd", "Arcot"): "B2B",
    ("Hariway Line (P) Ltd", "Chidambaram"): "B2B",
    ("Hariway Line (P) Ltd", "Chinnamanur"): "B2B",
    ("Hariway Line (P) Ltd", "Cumbum"): "B2B",
    ("Hariway Line (P) Ltd", "Edappadi"): "B2B",
    ("Hariway Line (P) Ltd", "Jolarpet"): "B2B",
    ("Hariway Line (P) Ltd", "Kallakurichi"): "B2B",
    ("Hariway Line (P) Ltd", "Krishnagiri"): "B2B",
    ("Hariway Line (P) Ltd", "Mettur"): "B2B",
    ("Hariway Line (P) Ltd", "Periyakulam"): "B2B",
    ("Hariway Line (P) Ltd", "Tirumangalam"): "B2B",
    ("Hariway Line (P) Ltd", "Tirupathur"): "B2B",
    ("Hariway Line (P) Ltd", "Tiruvannamalai"): "B2B",
    ("Hariway Line (P) Ltd", "Vaniyambadi"): "B2B",
    ("Havells Lighting", "Havellls"): "Demo",
    ("Havells Lighting", "Havells Lighting"): "Demo",
    ("Havells Lighting", "PWD"): "Demo",
    ("Hruday Infra Resource Solution", "Ambur"): "B2B",
    ("Hruday Infra Resource Solution", "Devakottai"): "B2B",
    ("Hruday Infra Resource Solution", "Gudiyatham"): "B2B",
    ("Hruday Infra Resource Solution", "Keelakarai"): "B2B",
    ("Hruday Infra Resource Solution", "Manamadurai"): "B2B",
    ("Hruday Infra Resource Solution", "Melvisharam"): "B2B",
    ("Hruday Infra Resource Solution", "Paramakudi"): "B2B",
    ("Hruday Infra Resource Solution", "Pernambut"): "B2B",
    ("IDCO", "Odisha"): "B2B",
    ("Kozzby Construction", "Nawada"): "B2B",
    ("Kumaran Industries", "Tiruchchirappalli"): "B2B",
    ("Lucknow Nagar Nigam", "Lucknow"): "Schnell",
    ("MAA", "MAA"): "Schnell",
    ("MMC", "MAD"): "B2B",
    ("Murugan Electrical", "Kalakad"): "B2B",
    ("NHAI", "Chengalpattu-PIU"): "B2B",
    ("NHAI", "Kancheepuram"): "B2B",
    ("Neri Lighting", "Ayodhya"): "Demo",
    ("Nexug Industries", "Nanchi"): "B2B",
    ("Orient Electric Limited", "ANN - Pack 1"): "B2B",
    ("Project dashboard validation", "STD4"): "Demo",
    ("Project dashboard validation", "STD5"): "Demo",
    ("Project dashboard validation", "STD6"): "Demo",
    ("R&B NH Wing - Telangana(MoRTH)", "MoRTH"): "Schnell",
    ("RCCL", "AOP"): "B2B",
    ("RN Electrical", "CCMC"): "Demo",
    ("RS Enterprises", "Ramanathapuram"): "B2B",
    ("RS Enterprises", "Sivagangai"): "B2B",
    ("SEMC", "SEMC-Demo1"): "Demo",
    ("SEMC", "Schnell-Demo"): "B2B",
    ("SEMC", "Spectrum-Demo"): "B2B",
    ("SH-Ulundurpet", "SIPCOT"): "Demo",
    ("SLM", "SLM"): "B2B",
    ("SMPK Kolkata", "NethajiSubashDock"): "Schnell",
    ("SR United Infra Developers", "Cuddalore"): "Schnell",
    ("SR United Infra Developers", "Madurantakam"): "Schnell",
    ("SR United Infra Developers", "Panruti"): "Schnell",
    ("SR United Infra Developers", "Tambaram"): "Schnell",
    ("SR United Infra Developers", "Thiruverkadu"): "Schnell",
    ("SR United Infra Developers", "Virudhachalam"): "Schnell",
    ("STP", "Coonoor"): "Demo",
    ("Sabhari Electricals", "Coimbatore"): "B2B",
    #("Salzer", "Tiruppur"): "Schnell",
    ("Sanity test Demo", "KCT"): "Demo",
    ("Sanity test Demo", "NSNPalayam"): "Demo",
    ("Sanity test Demo", "NSNpalayamQR"): "Demo",
    ("Sanity test Demo", "STD1"): "Demo",
    ("Sanity test Demo", "STD2"): "Demo",
    ("Schnell", "ATM"): "Schnell",
    ("Schnell", "Ayodhya Nagar Nigam"): "Schnell",
    ("Schnell", "Bhavani"): "Demo",
    ("Schnell", "Dharapuram"): "Schnell",
    ("Schnell", "Erode"): "Schnell",
    ("Schnell", "Gobichettipalayam"): "Demo",
    ("Schnell", "Gudalur"): "Demo",
    ("Schnell", "Hosur"): "Schnell",
    ("Schnell", "Kangayem"): "Demo",
    ("Schnell", "Kulithalai"): "Schnell",
    ("Schnell", "Madukkarai"): "Schnell",
    ("Schnell", "Madurai"): "Schnell",
    ("Schnell", "Mettupalayam"): "Schnell",
    ("Schnell", "NAR"): "Schnell",
    ("Schnell", "Nelliyalam"): "Schnell",
    ("Schnell", "Palladam"): "Demo",
    ("Schnell", "Pallapatti Municipality"): "Schnell",
    ("Schnell", "Pollachi"): "Schnell",
    ("Schnell", "Punjaipuliyampati"): "Schnell",
    ("Schnell", "Sankarankovil"): "Schnell",
    ("Schnell", "Sathyamangalam"): "Demo",
    ("Schnell", "THI"): "Schnell",
    ("Schnell", "Thiruvannamalai"): "Demo",
    ("Schnell", "Tiruppur1"): "Schnell",
    ("Schnell", "Vellakovil"): "Demo",
    ("Schnell", "Vellore"): "Schnell",
    ("Schnell", "Villupuram"): "Schnell",
    ("Signify", "TN"): "Demo",
    ("Sunrise Enterprises", "Chittorgarh"): "B2B",
    ("Suntastic", "Karamadai"): "B2B",
    ("Suntastic", "Karumathampatti"): "B2B",
    ("Surya Roshni", "Balasore"): "B2B",
    ("Surya Roshni", "Jajpur"): "B2B",
    ("Surya Roshni", "Keonjhar"): "B2B",
    ("Surya Roshni", "Mayurbhanj"): "B2B",
    ("Surya Roshni - GF", "Balasore-GF"): "Demo",
    ("Surya Roshni - GF", "Jajpur-GF"): "Demo",
    ("Surya Roshni - GF", "Keonjhar-GF"): "Demo",
    ("Surya Roshni - GF", "Mayurbhanj-GF"): "Demo",
    ("TCMC", "TUP"): "Schnell",
    ("TJV", "TJV"): "B2B",
    ("TRZ", "TRZ"): "Demo",
    ("TVL", "TVL"): "B2B",
    ("Test", "LoadTest"): "Demo",
    ("Test", "Test1"): "Demo",
    ("Test", "Test3"): "Demo",
    ("Transglobal", "Bangalore"): "Schnell",
    ("UMC", "UDU"): "Schnell",
    ("Udupi Tollway Private Limited", "UTPL"): "B2B",
    ("VCMC", "VLR"): "Schnell",
    ("crompton", "RNC"): "Demo",
    ("crompton", "Ranchi"): "B2B",
}


def api_request(base_url, path, method="GET", data=None, token=None, timeout=120):
    headers = {"Content-Type": "application/json"}
    if token:
        headers["X-Authorization"] = f"Bearer {token}"
    body = json.dumps(data).encode("utf-8") if data is not None else None
    req = urllib.request.Request(f"{base_url.rstrip('/')}{path}", data=body, headers=headers, method=method)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def login(base_url, username, password):
    res = api_request(base_url, "/api/auth/login", method="POST", data={"username": username, "password": password})
    return res["token"]


def to_epoch_sec(val):
    if val in (None, "", 0, "0"):
        return 0.0
    try:
        num = float(val)
    except (TypeError, ValueError):
        return 0.0
    if num <= 0:
        return 0.0
    if num > 1e12:
        num /= 1000.0
    return num


def fetch_regions(base_url, token):
    regions = []
    page = 0
    while True:
        query = {
            "entityFilter": {
                "type": "assetType",
                "resolveMultiple": True,
                "assetTypes": ["region"],
                "assetNameFilter": "",
            },
            "pageLink": {"pageSize": 500, "page": page},
            "entityFields": [
                {"type": "ENTITY_FIELD", "key": "name"},
                {"type": "ENTITY_FIELD", "key": "label"},
                {"type": "ENTITY_FIELD", "key": "ownerName"},
            ],
            "latestValues": [],
        }
        res = api_request(base_url, "/api/entitiesQuery/find", method="POST", data=query, token=token)
        regions.extend(res.get("data", []))
        if not res.get("hasNext"):
            break
        page += 1
    return regions


def fetch_panels_under_asset(base_url, token, root_asset_id):
    panels = []
    page = 0
    while True:
        query = {
            "entityFilter": {
                "type": "assetSearchQuery",
                "resolveMultiple": True,
                "rootEntity": {"entityType": "ASSET", "id": root_asset_id},
                "direction": "FROM",
                "maxLevel": 5,
                "fetchLastLevelOnly": False,
                "relationType": "Contains",
                "assetTypes": ["ccms", "smslc", "3ipgwslc"],
            },
            "pageLink": {"pageSize": 2000, "page": page},
            "entityFields": [
                {"type": "ENTITY_FIELD", "key": "name"},
                {"type": "ENTITY_FIELD", "key": "type"},
            ],
            "latestValues": [
                {"type": "ATTRIBUTE", "key": "state"},
                {"type": "ATTRIBUTE", "key": "activeAlerts"},
                {"type": "TIME_SERIES", "key": "systime"},
                {"type": "TIME_SERIES", "key": "pkt"},
                {"type": "TIME_SERIES", "key": "fault"},
            ],
        }
        res = api_request(base_url, "/api/entitiesQuery/find", method="POST", data=query, token=token)
        panels.extend(res.get("data", []))
        if not res.get("hasNext"):
            break
        page += 1
    return panels


def fetch_direct_child_assets(base_url, token, root_asset_id):
    children = []
    page = 0
    while True:
        query = {
            "entityFilter": {
                "type": "relationsQuery",
                "rootEntity": {"entityType": "ASSET", "id": root_asset_id},
                "direction": "FROM",
                "maxLevel": 1,
                "fetchLastLevelOnly": False,
                "filters": [{"relationType": "Contains", "entityTypes": ["ASSET"]}],
            },
            "pageLink": {"pageSize": 500, "page": page},
            "entityFields": [
                {"type": "ENTITY_FIELD", "key": "name"},
                {"type": "ENTITY_FIELD", "key": "type"},
            ],
            "latestValues": [],
        }
        res = api_request(base_url, "/api/entitiesQuery/find", method="POST", data=query, token=token)
        children.extend(res.get("data", []))
        if not res.get("hasNext"):
            break
        page += 1
    return children


def fetch_region_panels(base_url, token, region_item):
    region_id = region_item["entityId"]["id"]
    ef = {k: v.get("value", "") for k, v in region_item.get("latest", {}).get("ENTITY_FIELD", {}).items()}
    customer = (ef.get("ownerName") or "").strip()
    project = (ef.get("name") or "").strip()

    if customer == "CCMC" and project == "CJB":
        # Only include CJB-N, CJB-S, and CJB-W wards/zones for CCMC CJB
        children = fetch_direct_child_assets(base_url, token, region_id)
        seen_ids = set()
        panels = []
        matched_zones = set()
        for child in children:
            cef = {k: v.get("value", "") for k, v in child.get("latest", {}).get("ENTITY_FIELD", {}).items()}
            zone_name = (cef.get("name") or "").strip()
            if zone_name in CCMC_ALLOWED_ZONES:
                matched_zones.add(zone_name)
                for p in fetch_panels_under_asset(base_url, token, child["entityId"]["id"]):
                    pid = p["entityId"]["id"]
                    if pid not in seen_ids:
                        seen_ids.add(pid)
                        panels.append(p)
        missing = CCMC_ALLOWED_ZONES - matched_zones
        if missing:
            raise RuntimeError(f"Missing expected CCMC zones under CJB: {sorted(missing)}")
    else:
        panels = fetch_panels_under_asset(base_url, token, region_id)

    return {
        "customer": customer,
        "project": project,
        "panels": panels,
    }


def summarize_region(region_data, today_ist, om_map):
    panels = region_data["panels"]
    customer = region_data["customer"]
    project = region_data["project"]
    om = om_map.get((customer, project), "")

    total = len(panels)
    online = 0
    real_offline = 0
    offline_pf = 0
    not_received = 0
    mcb_trip = 0
    mtr_fail = 0
    gt_7 = 0
    gt_30 = 0
    gt_180 = 0
    gt_365 = 0

    for p in panels:
        at = p.get("latest", {}).get("ATTRIBUTE", {})
        ts = p.get("latest", {}).get("TIME_SERIES", {})

        sys_sec = to_epoch_sec(ts.get("systime", {}).get("value"))
        pkt_raw = ts.get("pkt", {}).get("value")
        try:
            pkt_val = int(float(pkt_raw)) if pkt_raw not in (None, "") else None
        except (TypeError, ValueError):
            pkt_val = None

        fault_raw = ts.get("fault", {}).get("value")
        try:
            fault_val = int(float(fault_raw)) if fault_raw not in (None, "") else 0
        except (TypeError, ValueError):
            fault_val = 0

        active_alerts = str(at.get("activeAlerts", {}).get("value") or "")

        if sys_sec <= 0:
            not_received += 1
        else:
            rec_date = datetime.fromtimestamp(sys_sec, IST_TZ).date()
            age_days = (today_ist - rec_date).days
            # pkt==8 is Power Fail -> Offline (PF); otherwise received today -> Online, older -> Real Offline
            if pkt_val == 8:
                offline_pf += 1
            elif age_days <= 0:
                online += 1
            else:
                real_offline += 1

            if pkt_val == 8 or age_days >= 1:
                if age_days > 365:
                    gt_365 += 1
                elif age_days > 180:
                    gt_180 += 1
                elif age_days > 30:
                    gt_30 += 1
                elif age_days > 7:
                    gt_7 += 1

        if (fault_val & (1 << 30)) or ("MCB" in active_alerts):
            mcb_trip += 1
        if (fault_val & (1 << 18)) or ("MTR" in active_alerts):
            mtr_fail += 1

    return (
        customer,
        om,
        project,
        total,
        online,
        real_offline,
        offline_pf,
        not_received,
        mcb_trip,
        mtr_fail,
        gt_7,
        gt_30,
        gt_180,
        gt_365,
    )


def _get_styles():
    thin_side = Side(style="thin", color="D9D9D9")
    return {
        "header_font": Font(name="Calibri", size=11, bold=True, color="FFFFFF"),
        "header_fill": PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid"),
        "data_font": Font(name="Calibri", size=11),
        "total_font": Font(name="Calibri", size=11, bold=True),
        "total_fill": PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid"),
        "border": Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side),
    }


def _reset_sheet(wb, title):
    if title in wb.sheetnames:
        ws = wb[title]
        if ws.max_row > 0:
            ws.delete_rows(1, ws.max_row)
    else:
        ws = wb.create_sheet(title=title)
    return ws


def _apply_header_and_autofit(ws, headers, first_num_col, total_row, styles, width_overrides=None):
    for c, title in enumerate(headers, start=1):
        cell = ws.cell(1, c, value=title)
        cell.font = styles["header_font"]
        cell.fill = styles["header_fill"]
        cell.alignment = Alignment(horizontal="center" if c >= first_num_col else "left", vertical="center", wrap_text=True)
        cell.border = styles["border"]
    ws.row_dimensions[1].height = 28

    last_col = len(headers)
    for c in range(1, last_col + 1):
        col_ltr = get_column_letter(c)
        max_len = len(str(ws.cell(1, c).value or ""))
        if width_overrides and c in width_overrides:
            max_len = max(max_len, width_overrides[c])
        else:
            for r_i in range(2, total_row):
                val = ws.cell(r_i, c).value
                if val is not None and not str(val).startswith("="):
                    s = f"{val:,}" if isinstance(val, int) else str(val)
                    if len(s) > max_len:
                        max_len = len(s)
        ws.column_dimensions[col_ltr].width = min(max(max_len + 4, 14), 40)

    ws.freeze_panes = "A2"
    last_col_ltr = get_column_letter(last_col)
    if total_row > 2:
        ws.auto_filter.ref = f"A1:{last_col_ltr}{total_row - 1}"


def write_project_sheet(wb, title, rows, styles):
    ws = _reset_sheet(wb, title)
    first_num_col = 4
    sla_col = len(HEADERS)  # 15 (O)
    total_col_ltr = "D"     # Total SLC Panels
    online_col_ltr = "E"    # Online

    for idx, row in enumerate(rows, start=2):
        for c, val in enumerate(row, start=1):
            cell = ws.cell(idx, c, value=val)
            cell.font = styles["data_font"]
            cell.border = styles["border"]
            if c >= first_num_col:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

        sla_cell = ws.cell(idx, sla_col, value=f"=IF({total_col_ltr}{idx}>0,{online_col_ltr}{idx}/{total_col_ltr}{idx},0)")
        sla_cell.font = styles["data_font"]
        sla_cell.border = styles["border"]
        sla_cell.number_format = "0.00%"
        sla_cell.alignment = Alignment(horizontal="center", vertical="center")

    total_row = len(rows) + 2
    ws.cell(total_row, 1, value="Total").font = styles["total_font"]
    for c in range(1, sla_col + 1):
        cell = ws.cell(total_row, c)
        cell.fill = styles["total_fill"]
        cell.border = styles["border"]
        if first_num_col <= c < sla_col:
            col_ltr = get_column_letter(c)
            if rows:
                cell.value = f"=SUM({col_ltr}2:{col_ltr}{total_row - 1})"
            else:
                cell.value = 0
            cell.font = styles["total_font"]
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="center", vertical="center")
        elif c == sla_col:
            cell.value = f"=IF({total_col_ltr}{total_row}>0,{online_col_ltr}{total_row}/{total_col_ltr}{total_row},0)"
            cell.font = styles["total_font"]
            cell.number_format = "0.00%"
            cell.alignment = Alignment(horizontal="center", vertical="center")

    _apply_header_and_autofit(ws, HEADERS, first_num_col, total_row, styles)
    return ws


def aggregate_b2b_customers(b2b_rows):
    metric_count = 11  # Total SLC Panels .. >365 Days Offline
    customer_groups = {}
    for row in b2b_rows:
        cust = row[0]
        if cust not in customer_groups:
            customer_groups[cust] = [0] * (1 + metric_count)
        customer_groups[cust][0] += 1
        for i in range(metric_count):
            customer_groups[cust][i + 1] += row[i + 3]
    customers = sorted(customer_groups.keys(), key=str.lower)
    return customers, customer_groups


def write_consolidated_b2b_sheet(wb, title, b2b_rows, styles):
    ws = _reset_sheet(wb, title)
    b2b_last_row = len(b2b_rows) + 1
    first_num_col = 2
    sla_col = len(CONSOLIDATED_B2B_HEADERS)  # 14 (N)
    metric_count = 11  # Total SLC Panels .. >365 Days Offline

    customers, customer_groups = aggregate_b2b_customers(b2b_rows)
    width_overrides = {c: len(h) for c, h in enumerate(CONSOLIDATED_B2B_HEADERS, start=1)}

    for idx, cust in enumerate(customers, start=2):
        counts = customer_groups[cust]
        width_overrides[1] = max(width_overrides[1], len(cust))
        for i, val in enumerate(counts):
            width_overrides[i + 2] = max(width_overrides[i + 2], len(f"{val:,}"))

        c_cell = ws.cell(idx, 1, value=cust)
        c_cell.font = styles["data_font"]
        c_cell.border = styles["border"]
        c_cell.alignment = Alignment(horizontal="left", vertical="center")

        cnt_cell = ws.cell(idx, 2, value=f"=COUNTIF('O&M B2B'!$A$2:$A${b2b_last_row},A{idx})")
        cnt_cell.font = styles["data_font"]
        cnt_cell.border = styles["border"]
        cnt_cell.number_format = "#,##0"
        cnt_cell.alignment = Alignment(horizontal="center", vertical="center")

        # Columns C..M (3..13) map to 'O&M B2B' columns D..N (4..14)
        for col_offset in range(metric_count):
            target_col = 3 + col_offset
            src_col_ltr = get_column_letter(4 + col_offset)
            formula = f"=SUMIF('O&M B2B'!$A$2:$A${b2b_last_row},A{idx},'O&M B2B'!{src_col_ltr}$2:{src_col_ltr}${b2b_last_row})"
            cell = ws.cell(idx, target_col, value=formula)
            cell.font = styles["data_font"]
            cell.border = styles["border"]
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="center", vertical="center")

        sla_cell = ws.cell(idx, sla_col, value=f"=IF(C{idx}>0,D{idx}/C{idx},0)")
        sla_cell.font = styles["data_font"]
        sla_cell.border = styles["border"]
        sla_cell.number_format = "0.00%"
        sla_cell.alignment = Alignment(horizontal="center", vertical="center")

    total_row = len(customers) + 2
    ws.cell(total_row, 1, value="Total").font = styles["total_font"]
    for c in range(1, sla_col + 1):
        cell = ws.cell(total_row, c)
        cell.fill = styles["total_fill"]
        cell.border = styles["border"]
        if first_num_col <= c < sla_col:
            col_ltr = get_column_letter(c)
            cell.value = f"=SUM({col_ltr}2:{col_ltr}{total_row - 1})" if customers else 0
            cell.font = styles["total_font"]
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="center", vertical="center")
        elif c == sla_col:
            cell.value = f"=IF(C{total_row}>0,D{total_row}/C{total_row},0)"
            cell.font = styles["total_font"]
            cell.number_format = "0.00%"
            cell.alignment = Alignment(horizontal="center", vertical="center")

    _apply_header_and_autofit(ws, CONSOLIDATED_B2B_HEADERS, first_num_col, total_row, styles, width_overrides)
    return ws


def split_schnell_rows(rows):
    smart_meter_rows = [r for r in rows if r[1] == "Schnell" and r[0] in SMART_METER_CUSTOMERS]
    gw_panel_rows = [r for r in rows if r[1] == "Schnell" and r[0] not in SMART_METER_CUSTOMERS]
    return smart_meter_rows, gw_panel_rows


def write_excel(rows, output_path):
    if os.path.exists(output_path):
        wb = openpyxl.load_workbook(output_path)
    else:
        wb = openpyxl.Workbook()
        wb.active.title = "All"

    styles = _get_styles()
    b2b_rows = [r for r in rows if r[1] == "B2B"]
    smart_meter_rows, gw_panel_rows = split_schnell_rows(rows)

    write_project_sheet(wb, "All", rows, styles)
    write_project_sheet(wb, "O&M B2B", b2b_rows, styles)
    write_project_sheet(wb, "Smart Meter Panels", smart_meter_rows, styles)
    write_project_sheet(wb, "GW Panels", gw_panel_rows, styles)
    write_consolidated_b2b_sheet(wb, "Consolidated B2B Customers", b2b_rows, styles)

    desired_order = ["All", "O&M B2B", "Smart Meter Panels", "GW Panels", "Consolidated B2B Customers"]
    for name in list(wb.sheetnames):
        if name not in desired_order:
            del wb[name]
    wb._sheets = [wb[name] for name in desired_order]

    try:
        wb.save(output_path)
    except PermissionError:
        raise SystemExit(f"Permission denied writing '{output_path}'. Please close it in Excel and run again.")


def load_rows_from_excel(excel_path):
    if not os.path.exists(excel_path):
        raise SystemExit(f"Excel file '{excel_path}' not found.")
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    if "All" not in wb.sheetnames:
        raise SystemExit(f"Sheet 'All' not found in '{excel_path}'.")
    ws = wb["All"]
    rows = []
    for r in range(2, ws.max_row + 1):
        cust = ws.cell(r, 1).value
        if cust is None or str(cust).strip() == "" or str(cust).strip() == "Total":
            continue
        om = str(ws.cell(r, 2).value or "").strip()
        proj = str(ws.cell(r, 3).value or "").strip()
        metrics = [int(ws.cell(r, c).value or 0) for c in range(4, 15)]
        rows.append((str(cust).strip(), om, proj, *metrics))
    return rows


def _sla_badge_style(sla_pct):
    if sla_pct >= 95.0:
        return "background-color:#E8F5E9;color:#1B5E20;font-weight:700;"
    if sla_pct >= 85.0:
        return "background-color:#FFF8E1;color:#8D6E00;font-weight:700;"
    return "background-color:#FFEBEE;color:#B71C1C;font-weight:700;"


def _build_scorecard_html(section_title, totals):
    total_panels, online, real_offline, offline_pf, not_received = totals[:5]
    sla_pct = (online / total_panels * 100.0) if total_panels > 0 else 0.0

    def pct_note(val):
        return f"{(val / total_panels * 100.0):.1f}% of total" if total_panels > 0 else "0.0% of total"

    cards = [
        ("Total SLC Panels", f"{total_panels:,}", "All monitored panels", "#1F4E78", "#F0F4F8", "#1F4E78"),
        ("Online", f"{online:,}", pct_note(online), "#166534", "#ECFDF5", "#16A34A"),
        ("Real Offline", f"{real_offline:,}", pct_note(real_offline), "#991B1B", "#FEF2F2", "#DC2626"),
        ("Offline (PF)", f"{offline_pf:,}", pct_note(offline_pf), "#92400E", "#FFFBEB", "#D97706"),
        ("Not Received Once", f"{not_received:,}", pct_note(not_received), "#334155", "#F8FAFC", "#64748B"),
        ("SLA Percentage", f"{sla_pct:.2f}%", "Online / Total", "#0F766E", "#F0FDFA", "#0D9488"),
    ]

    cells_html = []
    for i, (label, value, note, text_color, bg_color, border_color) in enumerate(cards):
        pad_right = "8px" if i < len(cards) - 1 else "0"
        cells_html.append(
            f'<td width="16.66%" valign="top" style="padding:0 {pad_right} 0 0;">'
            f'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" '
            f'style="background-color:{bg_color};border:1px solid #DCE3EC;border-top:4px solid {border_color};">'
            f'<tr><td align="center" style="padding:10px 10px 8px 10px;font-family:Calibri,Arial,sans-serif;text-align:center;">'
            f'<div style="font-size:11px;font-weight:700;color:#475569;text-transform:uppercase;letter-spacing:0.3px;">{html.escape(label)}</div>'
            f'<div style="font-size:20px;font-weight:700;color:{text_color};margin:4px 0 2px 0;">{html.escape(value)}</div>'
            f'<div style="font-size:11px;color:#64748B;">{html.escape(note)}</div>'
            f'</td></tr></table></td>'
        )

    return (
        f'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin:18px 0 10px 0;">'
        f'<tr><td style="font-family:Calibri,Arial,sans-serif;font-size:16px;font-weight:700;color:#1F4E78;'
        f'padding:0 0 8px 0;border-bottom:2px solid #1F4E78;">{html.escape(section_title)}</td></tr>'
        f'<tr><td style="padding-top:10px;">'
        f'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>'
        + "".join(cells_html)
        + '</tr></table></td></tr></table>'
    )


def _build_section_table_html(headers, table_rows, totals, text_col_count):
    th_cells = []
    for idx, h in enumerate(headers):
        align = "left" if idx < text_col_count else "center"
        th_cells.append(
            f'<th align="{align}" style="background-color:#1F4E78;color:#FFFFFF;font-family:Calibri,Arial,sans-serif;'
            f'font-size:11px;font-weight:700;padding:8px 8px;border:1px solid #163A59;white-space:nowrap;">'
            f'{html.escape(h)}</th>'
        )

    body_rows_html = []
    for r_idx, row in enumerate(table_rows):
        row_bg = "#FFFFFF" if r_idx % 2 == 0 else "#F8FAFC"
        total_val = row[text_col_count]
        online_val = row[text_col_count + 1]
        sla_pct = (online_val / total_val * 100.0) if total_val > 0 else 0.0

        tds = []
        for c_idx, val in enumerate(row):
            if c_idx < text_col_count:
                tds.append(
                    f'<td align="left" style="background-color:{row_bg};color:#1E293B;font-family:Calibri,Arial,sans-serif;'
                    f'font-size:12px;padding:6px 8px;border:1px solid #D9E1F2;">{html.escape(str(val))}</td>'
                )
            else:
                tds.append(
                    f'<td align="center" style="background-color:{row_bg};color:#1E293B;font-family:Calibri,Arial,sans-serif;'
                    f'font-size:12px;padding:6px 8px;border:1px solid #D9E1F2;">{val:,}</td>'
                )

        sla_style = _sla_badge_style(sla_pct)
        tds.append(
            f'<td align="center" style="{sla_style}font-family:Calibri,Arial,sans-serif;'
            f'font-size:12px;padding:6px 8px;border:1px solid #D9E1F2;">{sla_pct:.2f}%</td>'
        )
        body_rows_html.append("<tr>" + "".join(tds) + "</tr>")

    total_panels = totals[0]
    total_online = totals[1]
    total_sla_pct = (total_online / total_panels * 100.0) if total_panels > 0 else 0.0

    total_tds = [
        '<td align="left" style="background-color:#D9E1F2;color:#0F172A;font-family:Calibri,Arial,sans-serif;'
        'font-size:12px;font-weight:700;padding:7px 8px;border:1px solid #B4C6E7;">Total</td>'
    ]
    for _ in range(1, text_col_count):
        total_tds.append(
            '<td align="left" style="background-color:#D9E1F2;color:#0F172A;font-family:Calibri,Arial,sans-serif;'
            'font-size:12px;font-weight:700;padding:7px 8px;border:1px solid #B4C6E7;"></td>'
        )
    for val in totals:
        total_tds.append(
            f'<td align="center" style="background-color:#D9E1F2;color:#0F172A;font-family:Calibri,Arial,sans-serif;'
            f'font-size:12px;font-weight:700;padding:7px 8px;border:1px solid #B4C6E7;">{val:,}</td>'
        )
    total_tds.append(
        f'<td align="center" style="background-color:#D9E1F2;color:#0F172A;font-family:Calibri,Arial,sans-serif;'
        f'font-size:12px;font-weight:700;padding:7px 8px;border:1px solid #B4C6E7;">{total_sla_pct:.2f}%</td>'
    )

    return (
        '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" '
        'style="border-collapse:collapse;width:100%;margin-bottom:20px;">'
        '<thead><tr>' + "".join(th_cells) + '</tr></thead>'
        '<tbody>' + "".join(body_rows_html) + '</tbody>'
        '<tfoot><tr>' + "".join(total_tds) + '</tr></tfoot>'
        '</table>'
    )


def build_email_dashboard_html(rows, generated_at_ist):
    metric_headers = HEADERS[3:]  # Total SLC Panels .. SLA Percentage
    smart_meter_rows_raw, gw_panel_rows_raw = split_schnell_rows(rows)
    b2b_rows_raw = [r for r in rows if r[1] == "B2B"]

    project_headers = ["Customer", "Project"] + metric_headers

    # Smart Meter Panels table (5B INNOVATIONS & Bangalore (BBMP), no O&M, no Project Count)
    sm_table_rows = [(r[0], r[2], *r[3:]) for r in smart_meter_rows_raw]
    sm_totals = [sum(r[i] for r in smart_meter_rows_raw) for i in range(3, 14)]

    # GW Panels table (remaining Schnell projects, no O&M, no Project Count)
    gw_table_rows = [(r[0], r[2], *r[3:]) for r in gw_panel_rows_raw]
    gw_totals = [sum(r[i] for r in gw_panel_rows_raw) for i in range(3, 14)]

    # Consolidated B2B Customers table (no O&M, no Project Count)
    b2b_customers, b2b_groups = aggregate_b2b_customers(b2b_rows_raw)
    b2b_headers = ["Customer"] + metric_headers
    b2b_table_rows = [(cust, *b2b_groups[cust][1:]) for cust in b2b_customers]
    b2b_totals = [sum(b2b_groups[cust][i + 1] for cust in b2b_customers) for i in range(11)]

    timestamp_str = generated_at_ist.strftime("%d-%b-%Y %I:%M %p IST")

    return (
        '<!DOCTYPE html>'
        '<html lang="en"><head><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width,initial-scale=1.0">'
        '<title>Schnell IoT - Smart Meter Panels, GW Panels &amp; Consolidated B2B Dashboard</title></head>'
        '<body style="margin:0;padding:16px;background-color:#F1F5F9;font-family:Calibri,Arial,sans-serif;color:#1E293B;">'
        '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" '
        'style="max-width:1280px;margin:0 auto;background-color:#FFFFFF;border:1px solid #CBD5E1;">'
        '<tr><td style="background-color:#1F4E78;padding:16px 20px;color:#FFFFFF;font-family:Calibri,Arial,sans-serif;">'
        '<div style="font-size:20px;font-weight:700;margin:0;">Schnell IoT &ndash; SLC Panel Status Dashboard</div>'
        f'<div style="font-size:12px;color:#DCE6F1;margin-top:4px;">Smart Meter Panels, GW Panels &amp; Consolidated B2B Customers &bull; Report Date: {html.escape(timestamp_str)}</div>'
        '</td></tr>'
        '<tr><td style="padding:12px 20px 20px 20px;">'
        + _build_scorecard_html("1. Smart Meter Panels (SLC Panels Status)", sm_totals)
        + _build_section_table_html(project_headers, sm_table_rows, sm_totals, text_col_count=2)
        + _build_scorecard_html("2. GW Panels", gw_totals)
        + _build_section_table_html(project_headers, gw_table_rows, gw_totals, text_col_count=2)
        + _build_scorecard_html("3. Consolidated B2B Customers", b2b_totals)
        + _build_section_table_html(b2b_headers, b2b_table_rows, b2b_totals, text_col_count=1)
        + '<div style="font-size:11px;color:#64748B;margin-top:8px;">'
        'Note: SLA Percentage = Online / Total SLC Panels. CCMC includes CJB-N, CJB-S, and CJB-W wards.'
        '</div>'
        '</td></tr></table></body></html>'
    )


def write_email_dashboard(rows, html_path, generated_at_ist):
    html_content = build_email_dashboard_html(rows, generated_at_ist)
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html_content)
    return html_content


def send_email_dashboard(html_content, args):
    smtp_host = (args.smtp_host or "").strip().strip('"').strip("'")
    for prefix in ("https://", "http://", "smtp://"):
        if smtp_host.lower().startswith(prefix):
            smtp_host = smtp_host[len(prefix):]
    smtp_host = smtp_host.split("/")[0].split(":")[0].strip()
    smtp_user = (args.smtp_user or "").strip()
    email_from = (args.email_from or "").strip() or smtp_user
    email_to = (args.email_to or "").strip()
    email_cc = (args.email_cc or "").strip()

    missing = [
        flag
        for flag, val in (
            ("--smtp-host", smtp_host),
            ("--email-from", email_from),
            ("--email-to", email_to),
        )
        if not val
    ]
    if missing:
        raise SystemExit(f"Cannot send email; missing required options/env: {', '.join(missing)}")

    recipients = [addr.strip() for addr in email_to.split(",") if addr.strip()]
    cc_recipients = [addr.strip() for addr in email_cc.split(",") if addr.strip()]
    msg = EmailMessage()
    msg["Subject"] = args.email_subject
    msg["From"] = email_from
    msg["To"] = ", ".join(recipients)
    if cc_recipients:
        msg["Cc"] = ", ".join(cc_recipients)
    msg.set_content("Please view this report in an HTML-capable email client.")
    msg.add_alternative(html_content, subtype="html")

    if not args.no_attach_excel and os.path.exists(args.output):
        with open(args.output, "rb") as f:
            msg.add_attachment(
                f.read(),
                maintype="application",
                subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=os.path.basename(args.output),
            )

    try:
        if args.smtp_ssl or args.smtp_port == 465:
            with smtplib.SMTP_SSL(smtp_host, args.smtp_port, timeout=30) as server:
                if smtp_user and args.smtp_password:
                    server.login(smtp_user, args.smtp_password)
                server.send_message(msg)
        else:
            with smtplib.SMTP(smtp_host, args.smtp_port, timeout=30) as server:
                server.starttls()
                if smtp_user and args.smtp_password:
                    server.login(smtp_user, args.smtp_password)
                server.send_message(msg)
    except socket.gaierror as exc:
        raise SystemExit(
            f"DNS lookup failed for SMTP_HOST (port {args.smtp_port}): {exc}. "
            "Check your SMTP_HOST secret in GitHub for typos/spaces (for Gmail / Google Workspace use smtp.gmail.com)."
        )
    cc_info = f" (CC: {', '.join(cc_recipients)})" if cc_recipients else ""
    print(f"Email dashboard sent to: {', '.join(recipients)}{cc_info}")


def main():
    parser = argparse.ArgumentParser(description="Export ThingsBoard project-wise SLC panel status to Excel and HTML email dashboard.")
    parser.add_argument("--url", default=os.environ.get("THINGSBOARD_URL") or DEFAULT_BASE_URL)
    parser.add_argument("--username", default=os.environ.get("THINGSBOARD_USER") or "vinoth.joel@schnellenergy.com")
    parser.add_argument("--password", default=os.environ.get("THINGSBOARD_PASSWORD") or "vinoth555")
    parser.add_argument("--output", default=DEFAULT_OUTPUT)
    parser.add_argument("--email-html", default=DEFAULT_EMAIL_HTML)
    parser.add_argument("--from-excel", action="store_true", help="Generate HTML dashboard from existing Excel without fetching API.")
    parser.add_argument("--send-email", action="store_true", help="Send the HTML dashboard via SMTP.")
    parser.add_argument("--no-attach-excel", action="store_true", help="Do not attach the Excel workbook when sending email.")
    parser.add_argument("--smtp-host", default=os.environ.get("SMTP_HOST") or "smtp.gmail.com")
    parser.add_argument("--smtp-port", type=int, default=int(os.environ.get("SMTP_PORT") or "587"))
    parser.add_argument("--smtp-ssl", action="store_true", help="Use SMTP_SSL instead of STARTTLS.")
    parser.add_argument("--smtp-user", default=os.environ.get("SMTP_USER") or "")
    parser.add_argument("--smtp-password", default=os.environ.get("SMTP_PASSWORD") or "")
    parser.add_argument("--email-from", default=os.environ.get("EMAIL_FROM") or os.environ.get("SMTP_USER") or "")
    parser.add_argument("--email-to", default=os.environ.get("EMAIL_TO") or "", help="Comma-separated recipient email addresses.")
    parser.add_argument("--email-cc", default=os.environ.get("EMAIL_CC") or "", help="Comma-separated CC email addresses.")
    parser.add_argument(
        "--email-subject",
        default=f"Schnell IoT - Smart Meter Panels, GW Panels & Consolidated B2B Status ({datetime.now(IST_TZ).strftime('%d-%b-%Y')})",
    )
    parser.add_argument("--workers", type=int, default=10)
    args = parser.parse_args()

    t0 = time.time()
    if args.from_excel:
        rows = load_rows_from_excel(args.output)
        generated_at_ist = datetime.now(IST_TZ)
        html_content = write_email_dashboard(rows, args.email_html, generated_at_ist)
        print(f"Generated email dashboard {args.email_html} from {args.output} ({len(rows)} projects).")
    else:
        om_map = DEFAULT_OM_MAP
        token = login(args.url, args.username, args.password)
        regions = fetch_regions(args.url, token)
        print(f"Found {len(regions)} regions. Fetching panels...")

        region_results = []
        with ThreadPoolExecutor(max_workers=args.workers) as pool:
            futures = [pool.submit(fetch_region_panels, args.url, token, r) for r in regions]
            for fut in as_completed(futures):
                region_results.append(fut.result())

        now_sec = time.time()
        generated_at_ist = datetime.fromtimestamp(now_sec, IST_TZ)
        today_ist = generated_at_ist.date()
        rows = [summarize_region(r, today_ist, om_map) for r in region_results]
        rows.sort(key=lambda r: (r[0].lower(), r[2].lower()))

        write_excel(rows, args.output)
        html_content = write_email_dashboard(rows, args.email_html, generated_at_ist)

        totals = [sum(r[i] for r in rows) for i in range(3, 14)]
        sla_pct = (totals[1] / totals[0] * 100.0) if totals[0] > 0 else 0.0
        print(f"Completed in {time.time() - t0:.1f}s. Saved {len(rows)} projects to {args.output} and {args.email_html}")
        for h, val in zip(HEADERS[3:14], totals):
            print(f"  {h}: {val:,}")
        print(f"  SLA Percentage (Online / Total): {sla_pct:.2f}%")

    if args.send_email:
        send_email_dashboard(html_content, args)


if __name__ == "__main__":
    main()
