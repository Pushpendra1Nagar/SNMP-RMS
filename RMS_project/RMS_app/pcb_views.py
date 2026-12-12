import json
import logging
from datetime import datetime
from decimal import Decimal
from io import BytesIO

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from django.db import connections
from django.http import HttpResponse, JsonResponse
from django.shortcuts import render
from django.views.decorators.http import require_http_methods

from .middlewares import check_session, custom_login_required

logger = logging.getLogger(__name__)

PCB_LOCAL_IP = "192.168.100.15"

DEFAULT_PORT_LABELS = {
    "port_1": "Cover Open",
    "port_2": "Door Open",
    "port_3": None,
    "port_4": None,
    "port_5": None,
    "port_6": None,
    "port_aux": "48V supply fail",
}

PORT_BITS = (
    (1, "port_1", "port_1", 0),
    (2, "port_2", "port_2", 1),
    (3, "port_3", "port_3", 2),
    (4, "port_4", "port_4", 3),
    (5, "port_5", "port_5", 4),
    (6, "port_6", "port_6", 5),
    (7, "port_aux", "aux_state", 8),
)


def _dictfetchall(cursor):
    columns = [col[0] for col in cursor.description]
    return [dict(zip(columns, row)) for row in cursor.fetchall()]


def _parse_dt(val):
    if not val:
        return None
    if isinstance(val, datetime):
        return val
    s = str(val).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.strptime(s[:19] if len(s) >= 19 and "T" not in fmt else s, fmt)
        except ValueError:
            continue
    return None


def _fmt_dt(val):
    dt = _parse_dt(val)
    return dt.strftime("%Y-%m-%d %H:%M:%S") if dt else None


def _to_float(val):
    if val is None or val == "":
        return None
    try:
        if isinstance(val, Decimal):
            return float(val)
        return float(val)
    except (TypeError, ValueError):
        return None


def _to_int(val):
    if val is None or val == "":
        return None
    try:
        return int(val)
    except (TypeError, ValueError):
        return None


def _format_duration(seconds):
    if seconds is None:
        return "-"
    try:
        secs = max(0, int(seconds))
    except (TypeError, ValueError):
        return "-"
    days, rem = divmod(secs, 86400)
    hours, rem = divmod(rem, 3600)
    mins, sec = divmod(rem, 60)
    parts = []
    if days:
        parts.append(f"{days}d")
    if hours:
        parts.append(f"{hours}h")
    if mins or parts:
        parts.append(f"{mins}m")
    parts.append(f"{sec}s")
    return " ".join(parts)


def _clean_ip(ip_val):
    if not ip_val:
        return None
    s = str(ip_val).strip()
    if not s or s == PCB_LOCAL_IP or s == "10.0.00.100":
        return None
    return s


def _get_user_scope(request):
    user_data = request.session.get("user_data") or []
    user_aid = request.session.get("user_id")
    user_role = request.session.get("role")
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    ctmids_param = request.GET.get("ctmids")
    ctmids_list = [c.strip() for c in ctmids_param.split(",") if c.strip()] if ctmids_param else None
    return user_role, user_ctmid, user_aid, ctmids_list


def _extract_filters(request):
    keys = (
        "state_id",
        "district_id",
        "cluster_id",
        "site_id",
        "imei",
        "site_name",
        "global_id",
    )
    filters = {}
    for k in keys:
        val = (request.GET.get(k) or "").strip()
        if val:
            filters[k] = val
    return filters


def _fetch_tracker_metadata(user_role, user_ctmid, user_aid, ctmids_list):
    """
    Fetch site hierarchy and allowed IMEIs from third_db.tpms_tracker_master.
    WiFi PCB sites exist under ptye=6 and ptye=5, so we avoid restricting solely to ptye=6.
    """
    where = ["m.gsm_imei_no IS NOT NULL", "m.gsm_imei_no != ''"]
    params = []

    if user_role == "Superadmin":
        if ctmids_list:
            placeholders = ", ".join(["%s"] * len(ctmids_list))
            where.append(f"m.ctmid IN ({placeholders})")
            params.extend(ctmids_list)
    elif user_role == "NationalLevel":
        if not user_ctmid:
            return {}, set(), False
        where.append("m.ctmid = %s")
        params.append(user_ctmid)
    else:
        if not user_ctmid or not user_aid:
            return {}, set(), False
        where.append("m.ctmid = %s")
        params.append(user_ctmid)
        where.append("(%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))")
        params.append(user_aid)

    sql = f"""
        SELECT
            m.gsm_imei_no AS imei,
            m.site_id,
            m.site_name,
            m.globel_id AS global_id,
            m.state_id,
            m.dist_id AS district_id,
            m.cluster_id,
            m.ctmid,
            m.ptye,
            s.state_name,
            d.district_name AS district_name,
            c.cluster_name
        FROM tpms_tracker_master m
        LEFT JOIN tpms_state_master s ON s.state_id = m.state_id
        LEFT JOIN tpms_district_master d ON d.dist_id = m.dist_id
        LEFT JOIN tpms_cluster_master c ON c.cluster_id = m.cluster_id
        WHERE {' AND '.join(where)}
    """

    tracker_map = {}
    with connections["third_db"].cursor() as cur:
        cur.execute(sql, params)
        for row in _dictfetchall(cur):
            imei = str(row.get("imei") or "").strip()
            if imei and imei not in tracker_map:
                tracker_map[imei] = row

    restrict_to_allowed = user_role != "Superadmin" or bool(ctmids_list)
    return tracker_map, set(tracker_map.keys()), restrict_to_allowed


def _fetch_fifth_db_fallbacks():
    """
    Site metadata fallback chain:
    sn_master_data -> sn_master_inc_data -> sn_wifi_config_alarms -> sn_wifi_pcb_live_status -> sn_wifi_alarms / alarm_events
    """
    meta = {}
    with connections["fifth_db"].cursor() as cur:
        cur.execute("""
            SELECT imei, global_id AS site_id, site_name, source_ip, ip_address, make
            FROM sn_master_data
            WHERE imei IS NOT NULL AND imei != ''
        """)
        for r in _dictfetchall(cur):
            imei = str(r["imei"]).strip()
            meta[imei] = {
                "site_id": r.get("site_id"),
                "site_name": r.get("site_name"),
                "global_id": r.get("site_id"),
                "ip_address": _clean_ip(r.get("source_ip")) or _clean_ip(r.get("ip_address")),
                "make": r.get("make"),
            }

        cur.execute("""
            SELECT imei_number AS imei, Site_Global_ID AS site_id, Site_Name AS site_name, ip_address
            FROM sn_master_inc_data
            WHERE imei_number IS NOT NULL AND imei_number != ''
        """)
        for r in _dictfetchall(cur):
            imei = str(r["imei"]).strip()
            entry = meta.setdefault(imei, {})
            if not entry.get("site_id"):
                entry["site_id"] = r.get("site_id")
            if not entry.get("global_id"):
                entry["global_id"] = r.get("site_id")
            if not entry.get("site_name"):
                entry["site_name"] = r.get("site_name")
            if not entry.get("ip_address"):
                entry["ip_address"] = _clean_ip(r.get("ip_address"))

        for tbl_sql in (
            """
            SELECT imei, site_id, site_name, ip_address, dev_id
            FROM sn_wifi_config_alarms
            WHERE imei IS NOT NULL AND imei != ''
            """,
            """
            SELECT imei, site_id, site_name, ip_address, dev_id
            FROM sn_wifi_pcb_live_status
            WHERE imei IS NOT NULL AND imei != ''
            """,
            """
            SELECT imei, MAX(site_id) AS site_id, MAX(site_name) AS site_name,
                   MAX(ip_address) AS ip_address, MAX(dev_id) AS dev_id
            FROM sn_wifi_alarms
            WHERE imei IS NOT NULL AND imei != ''
            GROUP BY imei
            """,
            """
            SELECT imei, MAX(site_id) AS site_id, MAX(site_name) AS site_name,
                   MAX(ip_address) AS ip_address, NULL AS dev_id
            FROM alarm_events
            WHERE alarm_category = 'TPMS' AND imei IS NOT NULL AND imei != ''
            GROUP BY imei
            """,
        ):
            cur.execute(tbl_sql)
            for r in _dictfetchall(cur):
                imei = str(r["imei"]).strip()
                entry = meta.setdefault(imei, {})
                if not entry.get("site_id") and r.get("site_id"):
                    entry["site_id"] = r.get("site_id")
                if not entry.get("global_id") and r.get("site_id"):
                    entry["global_id"] = r.get("site_id")
                if not entry.get("site_name") and r.get("site_name"):
                    entry["site_name"] = r.get("site_name")
                if not entry.get("ip_address"):
                    entry["ip_address"] = _clean_ip(r.get("ip_address"))
                if r.get("dev_id") and not entry.get("dev_id"):
                    entry["dev_id"] = r.get("dev_id")

    return meta


def _fetch_last_com_map():
    with connections["fifth_db"].cursor() as cur:
        cur.execute("""
            SELECT id, ip_address, imei,
                   SMPS_Make, router_ip, router_LAST_COM,
                   wifi_pcb_LAST_COM, wg_status, gsm_rssi,
                   temp, hum, Remarks
            FROM sn_smps_amf_last_com
        """)
        rows = _dictfetchall(cur)
    return {str(r["imei"]).strip(): r for r in rows if r.get("imei")}


def _fetch_wifi_config_map():
    """Fetch single-row-per-IMEI port config from sn_wifi_config_alarms."""
    with connections["fifth_db"].cursor() as cur:
        cur.execute("""
            SELECT imei, dev_id, site_id, site_name, ip_address,
                   port_1, port_2, port_3, port_4, port_5, port_6, port_aux,
                   alarm_mask, hooter_mask
            FROM sn_wifi_config_alarms
        """)
        rows = _dictfetchall(cur)
    return {str(r["imei"]).strip(): r for r in rows if r.get("imei")}


def _fetch_live_status_map():
    """Fetch single-row-per-IMEI live status from sn_wifi_pcb_live_status."""
    with connections["fifth_db"].cursor() as cur:
        cur.execute("SELECT * FROM sn_wifi_pcb_live_status")
        rows = _dictfetchall(cur)
    return {str(r["imei"]).strip(): r for r in rows if r.get("imei")}


def _parse_topic_imei(full_topic):
    if not full_topic:
        return None, None
    parts = str(full_topic).split("/")
    if len(parts) >= 4 and parts[0] == "device" and parts[-2] == "tpms":
        return parts[-1], parts[-3]
    return None, None


def _fetch_sn_wifi_alarms(allowed_imeis=None, open_only=False, limit=1000):
    where = ["1=1"]
    params = []

    if allowed_imeis is not None:
        if not allowed_imeis:
            return []
        placeholders = ", ".join(["%s"] * len(allowed_imeis))
        where.append(f"imei IN ({placeholders})")
        params.extend(list(allowed_imeis))

    if open_only:
        where.append("status = 'OPEN' AND is_active = 1")

    sql = f"""
        SELECT
            id, imei, site_id, site_name, ip_address, dev_id,
            port_number, port_code, alarm_name, severity, status, is_active,
            start_time, end_time,
            CASE
                WHEN end_time IS NOT NULL THEN COALESCE(duration_seconds, TIMESTAMPDIFF(SECOND, start_time, end_time))
                ELSE TIMESTAMPDIFF(SECOND, start_time, NOW())
            END AS calc_duration_sec,
            raw_tpms_value, event_type,
            last_comm_at, last_rssi, router_status
        FROM sn_wifi_alarms
        WHERE {' AND '.join(where)}
        ORDER BY CASE WHEN status = 'OPEN' THEN 0 ELSE 1 END, start_time DESC
        LIMIT %s
    """
    params.append(limit)

    with connections["fifth_db"].cursor() as cur:
        cur.execute(sql, params)
        rows = _dictfetchall(cur)

    for r in rows:
        r["start_time"] = _fmt_dt(r.get("start_time"))
        r["end_time"] = _fmt_dt(r.get("end_time"))
        r["last_comm_at"] = _fmt_dt(r.get("last_comm_at"))
        r["duration_seconds"] = _to_int(r.get("calc_duration_sec"))
        r["duration_formatted"] = _format_duration(r["duration_seconds"])
        r["ip_address"] = _clean_ip(r.get("ip_address"))
        r["source_table"] = "sn_wifi_alarms"
    return rows


def _fetch_alarm_events(allowed_imeis=None, open_only=False, limit=1000):
    """Fetch WiFi/TPMS PCB alarms from alarm_events (alarm_category = 'TPMS')."""
    where = ["alarm_category = 'TPMS'"]
    params = []

    if allowed_imeis is not None:
        if not allowed_imeis:
            return []
        placeholders = ", ".join(["%s"] * len(allowed_imeis))
        where.append(f"imei IN ({placeholders})")
        params.extend(list(allowed_imeis))

    if open_only:
        where.append("is_active = 1")

    sql = f"""
        SELECT
            id, ip_address, site_id, site_name, imei,
            alarm_category, alarm_code, alarm_name,
            start_time, end_time, is_active,
            CASE
                WHEN end_time IS NOT NULL THEN TIMESTAMPDIFF(SECOND, start_time, end_time)
                ELSE TIMESTAMPDIFF(SECOND, start_time, NOW())
            END AS calc_duration_sec
        FROM alarm_events
        WHERE {' AND '.join(where)}
        ORDER BY CASE WHEN is_active = 1 THEN 0 ELSE 1 END, start_time DESC
        LIMIT %s
    """
    params.append(limit)

    with connections["fifth_db"].cursor() as cur:
        cur.execute(sql, params)
        rows = _dictfetchall(cur)

    for r in rows:
        r["port_code"] = r.get("alarm_code")
        r["status"] = "OPEN" if r.get("is_active") == 1 else "CLOSED"
        r["severity"] = "MAJOR"
        r["start_time"] = _fmt_dt(r.get("start_time"))
        r["end_time"] = _fmt_dt(r.get("end_time"))
        r["duration_seconds"] = _to_int(r.get("calc_duration_sec"))
        r["duration_formatted"] = _format_duration(r["duration_seconds"])
        r["ip_address"] = _clean_ip(r.get("ip_address"))
        r["source_table"] = "alarm_events"
    return rows


def _matches_site_filters(site_info, filters):
    if filters.get("state_id") and str(site_info.get("state_id") or "") != filters["state_id"]:
        return False
    if filters.get("district_id") and str(site_info.get("district_id") or "") != filters["district_id"]:
        return False
    if filters.get("cluster_id") and str(site_info.get("cluster_id") or "") != filters["cluster_id"]:
        return False
    if filters.get("imei") and filters["imei"].lower() not in str(site_info.get("imei") or "").lower():
        return False
    if filters.get("site_id") and filters["site_id"].lower() not in str(site_info.get("site_id") or "").lower():
        return False
    if filters.get("global_id") and filters["global_id"].lower() not in str(site_info.get("global_id") or "").lower():
        return False
    if filters.get("site_name") and filters["site_name"].lower() not in str(site_info.get("site_name") or "").lower():
        return False
    return True


def _build_pcb_dataset(request):
    user_role, user_ctmid, user_aid, ctmids_list = _get_user_scope(request)
    filters = _extract_filters(request)

    tracker_map, allowed_imeis, restrict_to_allowed = _fetch_tracker_metadata(
        user_role, user_ctmid, user_aid, ctmids_list
    )
    fallback_meta = _fetch_fifth_db_fallbacks()
    last_com_map = _fetch_last_com_map()
    wifi_cfg_map = _fetch_wifi_config_map()
    live_status_map = _fetch_live_status_map()

    scope_imeis = allowed_imeis if restrict_to_allowed else None
    open_wifi_alarms = _fetch_sn_wifi_alarms(allowed_imeis=scope_imeis, open_only=True, limit=1000)
    open_alarm_events = _fetch_alarm_events(allowed_imeis=scope_imeis, open_only=True, limit=1000)

    # Identify all IMEIs belonging to WiFi PCB monitoring
    pcb_imeis = set()
    for imei, lc in last_com_map.items():
        if lc.get("wifi_pcb_LAST_COM") or lc.get("temp") is not None or lc.get("hum") is not None:
            pcb_imeis.add(imei)
    pcb_imeis.update(wifi_cfg_map.keys())
    pcb_imeis.update(live_status_map.keys())
    for a in open_wifi_alarms:
        if a.get("imei"):
            pcb_imeis.add(str(a["imei"]).strip())
    for a in open_alarm_events:
        if a.get("imei"):
            pcb_imeis.add(str(a["imei"]).strip())

    if restrict_to_allowed:
        pcb_imeis = pcb_imeis & allowed_imeis

    # Group OPEN WiFi PCB alarms by IMEI from ONLY sn_wifi_alarms and alarm_events
    open_alarms_by_imei = {}
    latest_alarm_comm_by_imei = {}

    for a in open_wifi_alarms:
        imei = str(a.get("imei") or "").strip()
        if not imei:
            continue
        if a.get("last_comm_at"):
            prev_lc = latest_alarm_comm_by_imei.get(imei)
            if not prev_lc or a["last_comm_at"] > prev_lc:
                latest_alarm_comm_by_imei[imei] = a["last_comm_at"]
        open_alarms_by_imei.setdefault(imei, []).append({
            "id": a.get("id"),
            "alarm_name": a.get("alarm_name"),
            "port_code": a.get("port_code"),
            "severity": a.get("severity") or "MAJOR",
            "start_time": a.get("start_time"),
            "duration_formatted": a.get("duration_formatted"),
            "source_table": "sn_wifi_alarms",
        })

    for a in open_alarm_events:
        imei = str(a.get("imei") or "").strip()
        if not imei:
            continue
        open_alarms_by_imei.setdefault(imei, []).append({
            "id": a.get("id"),
            "alarm_name": a.get("alarm_name"),
            "port_code": a.get("alarm_code"),
            "severity": "MAJOR",
            "start_time": a.get("start_time"),
            "duration_formatted": a.get("duration_formatted"),
            "source_table": "alarm_events",
        })

    sites = []
    total_open_alarms = 0

    for imei in sorted(pcb_imeis):
        tr = tracker_map.get(imei, {})
        fb = fallback_meta.get(imei, {})
        lc = last_com_map.get(imei, {})
        ls = live_status_map.get(imei, {})
        cfg = wifi_cfg_map.get(imei, {})

        site_id = tr.get("site_id") or fb.get("site_id") or imei
        global_id = tr.get("global_id") or fb.get("global_id") or site_id
        site_name = tr.get("site_name") or fb.get("site_name") or site_id or "-"

        site_meta = {
            "imei": imei,
            "site_id": site_id,
            "global_id": global_id,
            "site_name": site_name,
            "state_id": tr.get("state_id"),
            "district_id": tr.get("district_id"),
            "cluster_id": tr.get("cluster_id"),
            "state_name": tr.get("state_name") or "-",
            "district_name": tr.get("district_name") or "-",
            "cluster_name": tr.get("cluster_name") or "-",
        }

        if not _matches_site_filters(site_meta, filters):
            continue

        # Prefer sn_smps_amf_last_com / sn_wifi_pcb_live_status (pick freshest or non-null)
        lc_pcb_dt = _parse_dt(lc.get("wifi_pcb_LAST_COM"))
        ls_pcb_dt = _parse_dt(ls.get("last_comm_at"))

        if ls_pcb_dt and (not lc_pcb_dt or ls_pcb_dt >= lc_pcb_dt):
            temp_val = _to_float(ls.get("temp")) if ls.get("temp") is not None else _to_float(lc.get("temp"))
            hum_val = _to_float(ls.get("hum")) if ls.get("hum") is not None else _to_float(lc.get("hum"))
            wifi_pcb_last_com = _fmt_dt(ls_pcb_dt)
        else:
            temp_val = _to_float(lc.get("temp")) if lc.get("temp") is not None else _to_float(ls.get("temp"))
            hum_val = _to_float(lc.get("hum")) if lc.get("hum") is not None else _to_float(ls.get("hum"))
            wifi_pcb_last_com = _fmt_dt(lc_pcb_dt) or _fmt_dt(ls_pcb_dt) or latest_alarm_comm_by_imei.get(imei)

        site_open_alarms = open_alarms_by_imei.get(imei, [])
        total_open_alarms += len(site_open_alarms)

        dev_id = ls.get("dev_id") or cfg.get("dev_id") or fb.get("dev_id")

        sites.append({
            **site_meta,
            "dev_id": dev_id or "-",
            "wifi_pcb_last_com": wifi_pcb_last_com,
            "temp": temp_val,
            "hum": hum_val,
            "open_alarms": site_open_alarms,
            "open_alarms_count": len(site_open_alarms),
        })

    # Sort sites: open alarms desc, then most recent wifi_pcb_last_com desc
    sites.sort(
        key=lambda s: (
            s["open_alarms_count"],
            s["wifi_pcb_last_com"] or "",
        ),
        reverse=True,
    )

    return {
        "status": "success",
        "kpis": {
            "total_pcb_sites": len(sites),
            "sites_with_pcb_last_com": sum(1 for s in sites if s["wifi_pcb_last_com"]),
            "open_wifi_alarms": total_open_alarms,
        },
        "sites": sites,
        "last_updated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


@custom_login_required
@check_session
def pcb_data_page(request):
    from .views import get_state_for_filter

    state_data = get_state_for_filter(request)
    if not isinstance(state_data, list):
        state_data = []
    return render(request, "home/pcb_data.html", {"state_data": state_data})


@custom_login_required
@check_session
@require_http_methods(["GET"])
def pcb_data_api(request):
    try:
        payload = _build_pcb_dataset(request)
        return JsonResponse(payload)
    except Exception as exc:
        logger.exception("Error in pcb_data_api: %s", exc)
        return JsonResponse({"status": "error", "message": str(exc)}, status=500)


@custom_login_required
@check_session
@require_http_methods(["GET"])
def pcb_device_detail_api(request, imei):
    try:
        imei = str(imei).strip()
        user_role, user_ctmid, user_aid, ctmids_list = _get_user_scope(request)
        tracker_map, allowed_imeis, restrict_to_allowed = _fetch_tracker_metadata(
            user_role, user_ctmid, user_aid, ctmids_list
        )
        if restrict_to_allowed and imei not in allowed_imeis:
            return JsonResponse({"status": "error", "message": "Access denied for this IMEI"}, status=403)

        fallback_meta = _fetch_fifth_db_fallbacks()
        last_com_map = _fetch_last_com_map()
        wifi_cfg_map = _fetch_wifi_config_map()
        live_status_map = _fetch_live_status_map()

        tr = tracker_map.get(imei, {})
        fb = fallback_meta.get(imei, {})
        lc = last_com_map.get(imei, {})
        ls = live_status_map.get(imei, {})
        cfg = wifi_cfg_map.get(imei, {})

        alarm_mask = _to_int(cfg.get("alarm_mask"))
        if alarm_mask is None:
            alarm_mask = _to_int(ls.get("alarm_mask"))
        hooter_mask = _to_int(cfg.get("hooter_mask"))
        if hooter_mask is None:
            hooter_mask = _to_int(ls.get("hooter_mask"))

        port_matrix = []
        for pnum, cfg_col, live_col, bit in PORT_BITS:
            configured_name = cfg.get(cfg_col) if cfg else DEFAULT_PORT_LABELS.get(cfg_col)
            alarm_name = configured_name or (f"Port {pnum}" if configured_name is None else configured_name)
            is_enabled = bool((alarm_mask >> bit) & 1) if alarm_mask is not None else None
            is_hooter = bool((hooter_mask >> bit) & 1) if hooter_mask is not None else None
            live_val = ls.get(live_col)
            port_matrix.append({
                "port_number": pnum,
                "port_code": cfg_col,
                "alarm_name": alarm_name,
                "severity": "MAJOR",
                "is_enabled": is_enabled,
                "is_hooter_trigger": is_hooter,
                "live_active": bool(live_val) if live_val is not None else None,
            })

        lc_pcb_dt = _parse_dt(lc.get("wifi_pcb_LAST_COM"))
        ls_pcb_dt = _parse_dt(ls.get("last_comm_at"))
        if ls_pcb_dt and (not lc_pcb_dt or ls_pcb_dt >= lc_pcb_dt):
            temp_val = _to_float(ls.get("temp")) if ls.get("temp") is not None else _to_float(lc.get("temp"))
            hum_val = _to_float(ls.get("hum")) if ls.get("hum") is not None else _to_float(lc.get("hum"))
            last_comm = _fmt_dt(ls_pcb_dt)
        else:
            temp_val = _to_float(lc.get("temp")) if lc.get("temp") is not None else _to_float(ls.get("temp"))
            hum_val = _to_float(lc.get("hum")) if lc.get("hum") is not None else _to_float(ls.get("hum"))
            last_comm = _fmt_dt(lc_pcb_dt) or _fmt_dt(ls_pcb_dt)

        site_id = tr.get("site_id") or fb.get("site_id") or imei
        site_name = tr.get("site_name") or fb.get("site_name") or site_id

        in_arr = [
            _to_int(ls.get("port_1")),
            _to_int(ls.get("port_2")),
            _to_int(ls.get("port_3")),
            _to_int(ls.get("port_4")),
            _to_int(ls.get("port_5")),
            _to_int(ls.get("port_6")),
        ] if ls else None

        return JsonResponse({
            "status": "success",
            "site": {
                "imei": imei,
                "site_id": site_id,
                "global_id": tr.get("global_id") or fb.get("global_id") or site_id,
                "site_name": site_name,
                "ip_address": _clean_ip(lc.get("ip_address")) or fb.get("ip_address") or "-",
                "router_ip": lc.get("router_ip") or "-",
                "wifi_pcb_last_com": last_comm,
                "router_last_com": _fmt_dt(lc.get("router_LAST_COM")),
                "wg_status": lc.get("wg_status") or "-",
                "gsm_rssi": _to_int(lc.get("gsm_rssi")),
                "temp": temp_val,
                "hum": hum_val,
            },
            "pcb_health": {
                "dev_id": ls.get("dev_id") or cfg.get("dev_id") or fb.get("dev_id") or "-",
                "fw": ls.get("fw") or "-",
                "mode": ls.get("mode") or "-",
                "ssid": ls.get("ssid") or "-",
                "ip": ls.get("pcb_ip") or "-",
                "mac": ls.get("mac") or "-",
                "uptime": _format_duration(ls.get("uptime_sec")) if ls.get("uptime_sec") is not None else "-",
                "wifi_rssi": _to_int(ls.get("wifi_rssi")),
                "rtt_ms": _to_float(ls.get("rtt_ms")),
                "ping": _to_int(ls.get("ping")),
                "heap": _to_int(ls.get("heap_free")),
                "heap_frag": _to_int(ls.get("heap_frag")),
                "reset": ls.get("reset_reason") or "-",
                "wifi_reconn": _to_int(ls.get("wifi_reconn")),
                "mqtt_reconn": _to_int(ls.get("mqtt_reconn")),
                "rep_ok": _to_int(ls.get("rep_ok")),
                "rep_fail": _to_int(ls.get("rep_fail")),
                "q_len": _to_int(ls.get("q_len")),
                "q_drop": _to_int(ls.get("q_drop")),
                "hooter_sec": _to_int(ls.get("hooter_sec")),
                "report_sec": _to_int(ls.get("report_sec")),
                "health_at": _fmt_dt(ls.get("updated_at")),
            },
            "pcb_state": {
                "seq": _to_int(ls.get("seq")),
                "evt": ls.get("evt") or "-",
                "tpms": _to_int(ls.get("tpms")),
                "in": in_arr,
                "aux": _to_int(ls.get("aux_state")),
                "hooter": _to_int(ls.get("hooter")),
                "hooter_left": _to_int(ls.get("hooter_left")),
                "hooter_mask": hooter_mask,
                "alarm_mask": alarm_mask,
                "state_at": _fmt_dt(ls.get("last_comm_at")),
            },
            "port_matrix": port_matrix,
        })
    except Exception as exc:
        logger.exception("Error in pcb_device_detail_api: %s", exc)
        return JsonResponse({"status": "error", "message": str(exc)}, status=500)


@custom_login_required
@check_session
@require_http_methods(["GET"])
def pcb_logs_api(request):
    """
    Returns WiFi PCB Alarm Logs from ONLY sn_wifi_alarms and alarm_events (TPMS),
    plus recent MQTT PCB Packet Logs from snmp_mqtt_messages (tpms/state & tpms/health).
    """
    try:
        user_role, user_ctmid, user_aid, ctmids_list = _get_user_scope(request)
        tracker_map, allowed_imeis, restrict_to_allowed = _fetch_tracker_metadata(
            user_role, user_ctmid, user_aid, ctmids_list
        )

        target_imei = (request.GET.get("imei") or "").strip()
        if target_imei and restrict_to_allowed and target_imei not in allowed_imeis:
            return JsonResponse({"status": "error", "message": "Access denied for this IMEI"}, status=403)

        if target_imei:
            query_imeis = {target_imei}
        elif restrict_to_allowed:
            query_imeis = allowed_imeis
        else:
            query_imeis = None

        wifi_logs = _fetch_sn_wifi_alarms(allowed_imeis=query_imeis, open_only=False, limit=300)
        alarm_event_logs = _fetch_alarm_events(allowed_imeis=query_imeis, open_only=False, limit=300)

        mqtt_logs = []
        with connections["fifth_db"].cursor() as cur:
            cur.execute("SELECT MAX(id) FROM snmp_mqtt_messages")
            max_row = cur.fetchone()
            max_id = max_row[0] if max_row and max_row[0] else 0
            scan_window = 120000 if target_imei else 40000
            min_id = max(0, int(max_id) - scan_window)

            topic_like = f"%/{target_imei}/tpms/%" if target_imei else "%/tpms/%"
            cur.execute(
                """
                SELECT id, full_topic, type, payload_data, created_at
                FROM snmp_mqtt_messages
                WHERE id >= %s
                  AND topic = 'device'
                  AND type IN ('health', 'state')
                  AND full_topic LIKE %s
                ORDER BY id DESC
                LIMIT 200
                """,
                [min_id, topic_like],
            )
            raw_msgs = _dictfetchall(cur)

        fallback_meta = _fetch_fifth_db_fallbacks()
        for msg in raw_msgs:
            kind, topic_imei = _parse_topic_imei(msg.get("full_topic"))
            try:
                payload = json.loads(msg.get("payload_data") or "{}")
            except (TypeError, ValueError):
                continue
            if not isinstance(payload, dict):
                continue
            imei = str(payload.get("rimei") or topic_imei or "").strip()
            if not imei:
                continue
            if query_imeis is not None and imei not in query_imeis:
                continue

            pcb = payload.get("pcb") if isinstance(payload.get("pcb"), dict) else {}
            tr = tracker_map.get(imei, {})
            fb = fallback_meta.get(imei, {})
            site_id = tr.get("site_id") or fb.get("site_id") or imei
            mqtt_logs.append({
                "id": msg["id"],
                "imei": imei,
                "site_id": site_id,
                "site_name": tr.get("site_name") or fb.get("site_name") or site_id,
                "packet_type": f"tpms/{kind}",
                "dev_id": pcb.get("dev") or payload.get("dev") or "-",
                "evt": payload.get("evt") or ("health" if kind == "health" else "-"),
                "tpms": payload.get("tpms"),
                "in_ports": payload.get("in"),
                "aux": payload.get("aux"),
                "hooter": payload.get("hooter"),
                "temp": _to_float(payload.get("temp") if payload.get("temp") is not None else pcb.get("temp")),
                "hum": _to_float(payload.get("hum") if payload.get("hum") is not None else pcb.get("hum")),
                "wifi_rssi": _to_int(pcb.get("rssi") if pcb.get("rssi") is not None else payload.get("wifi_rssi")),
                "rtt_ms": _to_float(payload.get("rtt_ms")),
                "uptime_sec": _to_int(pcb.get("uptime")),
                "created_at": _fmt_dt(msg.get("created_at")),
            })

        return JsonResponse({
            "status": "success",
            "imei": target_imei or None,
            "wifi_alarm_logs": wifi_logs,
            "alarm_event_logs": alarm_event_logs,
            "mqtt_logs": mqtt_logs,
        })
    except Exception as exc:
        logger.exception("Error in pcb_logs_api: %s", exc)
        return JsonResponse({"status": "error", "message": str(exc)}, status=500)


@custom_login_required
@check_session
@require_http_methods(["GET"])
def export_pcb_data_excel(request):
    try:
        data = _build_pcb_dataset(request)
        wb = openpyxl.Workbook()

        header_fill = PatternFill(start_color="01497C", end_color="01497C", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        thin_border = Border(
            left=Side(style="thin", color="D0D7DE"),
            right=Side(style="thin", color="D0D7DE"),
            top=Side(style="thin", color="D0D7DE"),
            bottom=Side(style="thin", color="D0D7DE"),
        )

        def style_sheet(ws, headers, rows):
            ws.append(headers)
            for col_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = thin_border
            for r in rows:
                ws.append(r)
            for row_cells in ws.iter_rows(min_row=2, max_row=ws.max_row):
                for cell in row_cells:
                    cell.border = thin_border
            for col in ws.columns:
                max_len = max((len(str(c.value or "")) for c in col), default=10)
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)

        ws1 = wb.active
        ws1.title = "PCB Data"
        style_sheet(
            ws1,
            [
                "Site ID", "IMEI", "Site Name", "Open Alarms",
                "WiFi PCB Last Comm", "Temperature (°C)", "Humidity (%)",
            ],
            [
                [
                    s["site_id"],
                    s["imei"],
                    s["site_name"],
                    ", ".join(f"{a['alarm_name']} ({a['source_table']})" for a in s["open_alarms"])
                    if s["open_alarms"]
                    else "None",
                    s["wifi_pcb_last_com"] or "-",
                    s["temp"] if s["temp"] is not None else "-",
                    s["hum"] if s["hum"] is not None else "-",
                ]
                for s in data["sites"]
            ],
        )

        buf = BytesIO()
        wb.save(buf)
        buf.seek(0)
        filename = f"pcb_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        response = HttpResponse(
            buf.getvalue(),
            content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        response["Content-Disposition"] = f'attachment; filename="{filename}"'
        return response
    except Exception as exc:
        logger.exception("Error exporting PCB data Excel: %s", exc)
        return JsonResponse({"status": "error", "message": str(exc)}, status=500)
