import logging
from datetime import datetime, timedelta
from django.db import connections

logger = logging.getLogger(__name__)


def dictfetchall(cursor):
    columns = [col[0] for col in cursor.description]
    return [dict(zip(columns, row)) for row in cursor.fetchall()]


def _compute_kpi(sites):
    total = len(sites)
    active = sum(1 for s in sites if s.get("s") == "Active")
    return {
        "total_sites":      total,
        "active_sites":     active,
        "non_active_sites": total - active,
    }


def _fetch_sites_for_user(user_role, user_ctmid, user_aid, site_id=None):
    """Fetch sites from DB based on user role — mirrors StatusAPIView._fetch_sites."""
    now = datetime.now()

    base_query = """
        SELECT m.site_id, m.site_name, m.gsm_imei_no AS imei, m.state_id
        FROM tpms_tracker_master AS m
        WHERE m.ptye = 6
    """
    filter_clauses = []
    params = []

    # ── Role-based filtering ──
    if user_role == "Superadmin":
        pass
    elif user_role == "NationalLevel":
        filter_clauses.append("m.ctmid = %s")
        params.append(user_ctmid)
    else:
        filter_clauses.append("m.ctmid = %s")
        params.append(user_ctmid)
        filter_clauses.append("(%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))")
        params.append(user_aid)

    if site_id:
        filter_clauses.append("m.site_id = %s")
        params.append(site_id)

    if filter_clauses:
        base_query += " AND " + " AND ".join(filter_clauses)

    with connections["third_db"].cursor() as cursor:
        cursor.execute(base_query, params)
        tracker_rows = dictfetchall(cursor)

    # ── Fetch live status from fifth_db ──
    imei_list = [r["imei"] for r in tracker_rows if r["imei"]]
    status_map = {}

    if imei_list:
        placeholders = ", ".join(["%s"] * len(imei_list))
        with connections["fifth_db"].cursor() as cursor:
            cursor.execute("""
                SELECT imei, updated_dt AS last_communication, btsBattVolt AS battery_v
                FROM sn_current_status WHERE imei IN ({})
            """.format(placeholders), imei_list)
            status_map = {r["imei"]: r for r in dictfetchall(cursor)}

    # ── Merge + compute status ──
    sites = []
    for row in tracker_rows:
        status = status_map.get(row["imei"], {})
        lc = status.get("last_communication")
        if not lc or lc < (now - timedelta(hours=24)):
            site_status = "Non Active"
        else:
            site_status = "Active"

        sites.append({
            "n":  row["site_name"],
            "s":  site_status,
            "b":  float(status["battery_v"]) if status.get("battery_v") else None,
            "lc": str(lc)[:16] if lc else None,
        })

    return sites


# ── Public functions called by gemini_service ─────────────────────────────────

def get_site_status(request, site_id=None):
    user_data  = request.session.get("user_data", [])
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_aid   = request.session.get("user_id")
    user_role  = request.session.get("role", "Superadmin")

    sites = _fetch_sites_for_user(user_role, user_ctmid, user_aid, site_id)
    return {"kpi": _compute_kpi(sites), "sites": sites}


def get_site_summary(request):
    user_data  = request.session.get("user_data", [])
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_aid   = request.session.get("user_id")
    user_role  = request.session.get("role", "Superadmin")

    sites = _fetch_sites_for_user(user_role, user_ctmid, user_aid)
    return _compute_kpi(sites)
    
    


"""alarms.py (or wherever live_alarms_snmp currently lives)"""
from django.db import connections
from django.http import JsonResponse
from django.views.decorators.http import require_http_methods
from django.db.models import Q
from RMS_app.models import TpmsTrackerMaster  # adjust import path as needed


def dictfetchall(cursor):
    columns = [col[0] for col in cursor.description]
    return [dict(zip(columns, row)) for row in cursor.fetchall()]


def fmt_dt(val):
    if val is None:
        return None
    if hasattr(val, 'isoformat'):
        return val.isoformat()
    return str(val)


# ── Public function callable by gemini_service ─────────────────────────────
# def get_live_alarms(request, state_id=None, dist_id=None, cluster_id=None,
#                      site_id=None, imei=None, site_name=None, global_id=None,
#                      site_category=None, site_sub_category=None, tenant_id=None,
#                      site_type=None, site_on=None, status=None):
#     """
#     Fetch live alarms for the logged-in user's sites.
#     Returns a plain dict (no JsonResponse) so it can be called directly
#     by gemini_service as a tool function, or wrapped by the HTTP view below.
#     """
#     user_data = request.session.get('user_data')
#     user_aid  = request.session.get('user_id')
#     if not user_data:
#         return {"error": "User not logged in"}

#     user_ctmid = user_data[5]

#     filters = {k: v for k, v in {
#         'state_id': state_id, 'dist_id': dist_id, 'cluster_id': cluster_id,
#         'site_id': site_id, 'imei': imei, 'site_name': site_name,
#         'global_id': global_id, 'site_category': site_category,
#         'site_sub_category': site_sub_category, 'tenant_id': tenant_id,
#         'site_type': site_type, 'site_on': site_on, 'status': status,
#     }.items() if v}

#     # ── Step 1: Get allowed IMEIs for this user from third_db ──────────────
#     trackers = list(
#         TpmsTrackerMaster.objects
#         .using('third_db')
#         .filter(ctmid=user_ctmid, ptye=6)
#         .filter(
#             Q(aid_l1=user_aid) | Q(aid_l2=user_aid) | Q(aid_l3=user_aid) |
#             Q(aid_l4=user_aid) | Q(aid_l5=user_aid)
#         )
#         .values('gsm_imei_no', 'site_id')
#     )

#     if not trackers:
#         return {"total": 0, "data": []}

#     imeis = [t['gsm_imei_no'] for t in trackers]

#     # ── Step 2: Fetch live_alarms from fifth_db ─────────────────────────────
#     alarm_query = """
#         SELECT
#             id, alarm_name, table_name, column_name, site_id, imei,
#             start_value, end_value, start_time, end_time, duration,
#             status, start_volt, end_volt
#         FROM sn_live_alarms
#         WHERE imei IN %s
#           AND (
#               status = 'OPEN'
#               OR (
#                   status = 'CLOSED'
#                   AND (DATE(start_time) = CURDATE() OR DATE(end_time) = CURDATE())
#               )
#           )
#     """
#     alarm_params = [tuple(imeis)]

#     if filters.get('site_id'):
#         alarm_query += " AND site_id = %s"; alarm_params.append(filters['site_id'])
#     if filters.get('imei'):
#         alarm_query += " AND imei = %s"; alarm_params.append(filters['imei'])
#     if filters.get('status'):
#         alarm_query += " AND status = %s"; alarm_params.append(filters['status'].upper())

#     alarm_query += """
#         ORDER BY
#             CASE WHEN status = 'OPEN' THEN 0 ELSE 1 END,
#             start_time DESC
#     """

#     with connections['fifth_db'].cursor() as cursor:
#         cursor.execute(alarm_query, alarm_params)
#         alarm_records = dictfetchall(cursor)

#     if not alarm_records:
#         return {"total": 0, "data": []}

#     # ── Step 3: Fetch site info from third_db ───────────────────────────────
#     alarm_imeis    = list({r['imei'] for r in alarm_records if r.get('imei')})
#     alarm_site_ids = list({r['site_id'] for r in alarm_records if r.get('site_id')})

#     tracker_query = """
#         SELECT
#             gsm_imei_no, site_id, globel_id AS global_id, site_name,
#             state_id, dist_id, cluster_id
#         FROM tpms_tracker_master
#         WHERE gsm_imei_no IN %s
#           AND site_id IN %s
#           AND ctmid = %s
#           AND ptye = 6
#     """
#     tracker_params = [tuple(alarm_imeis), tuple(alarm_site_ids), user_ctmid]

#     if filters.get('state_id'):
#         tracker_query += " AND state_id = %s"; tracker_params.append(filters['state_id'])
#     if filters.get('dist_id'):
#         tracker_query += " AND dist_id = %s"; tracker_params.append(filters['dist_id'])
#     if filters.get('cluster_id'):
#         tracker_query += " AND cluster_id = %s"; tracker_params.append(filters['cluster_id'])
#     if filters.get('site_name'):
#         tracker_query += " AND site_name LIKE %s"; tracker_params.append(f"%{filters['site_name']}%")
#     if filters.get('global_id'):
#         tracker_query += " AND globel_id = %s"; tracker_params.append(filters['global_id'])
#     if filters.get('site_category'):
#         tracker_query += " AND site_category = %s"; tracker_params.append(filters['site_category'])
#     if filters.get('site_sub_category'):
#         tracker_query += " AND site_sub_category = %s"; tracker_params.append(filters['site_sub_category'])
#     if filters.get('tenant_id'):
#         tracker_query += " AND tenant_id = %s"; tracker_params.append(filters['tenant_id'])
#     if filters.get('site_type'):
#         tracker_query += " AND site_type = %s"; tracker_params.append(filters['site_type'])
#     if filters.get('site_on'):
#         tracker_query += " AND site_on = %s"; tracker_params.append(filters['site_on'])

#     with connections['third_db'].cursor() as cursor:
#         cursor.execute(tracker_query, tracker_params)
#         tracker_records = dictfetchall(cursor)

#     tracker_map = {t['gsm_imei_no']: t for t in tracker_records}

#     # ── Step 4: Merge and build response ────────────────────────────────────
#     data = []
#     for r in alarm_records:
#         tracker = tracker_map.get(r.get('imei'), {})
#         if not tracker:
#             continue

#         is_open = (r.get('status', '').upper() == 'OPEN')

#         record = {
#             'id':          r.get('id'),
#             'global_id':   tracker.get('global_id'),
#             'site_id':     r.get('site_id'),
#             'site_name':   tracker.get('site_name'),
#             'imei':        r.get('imei'),
#             'alarm_name':  r.get('alarm_name'),
#             'table_name':  r.get('table_name'),
#             'column_name': r.get('column_name'),
#             'active_alarm': {
#                 'alarm_name':   r.get('alarm_name'),
#                 'status':       'active',
#                 'activated_at': fmt_dt(r.get('start_time')),
#             } if is_open else None,
#             'status':       'ACTIVE' if is_open else 'CLOSED',
#             'status_label': 'ACTIVE' if is_open else 'CLOSED',
#             'status_class': 'badge-danger' if is_open else 'badge-success',
#             'start_time':   fmt_dt(r.get('start_time')),
#             'end_time':     fmt_dt(r.get('end_time')),
#             'active_time':  r.get('duration'),
#             'start_volt':   r.get('start_volt'),
#             'end_volt':     r.get('end_volt'),
#             'start_volt_display': f"{r['start_volt']:.2f}V" if r.get('start_volt') is not None else 'N/A',
#             'end_volt_display':   f"{r['end_volt']:.2f}V"   if r.get('end_volt')   is not None else 'N/A',
#         }
#         data.append(record)

#     return {"total": len(data), "data": data}




def get_live_alarms(request, state_id=None, dist_id=None, cluster_id=None,
                     site_id=None, imei=None, site_name=None, global_id=None,
                     site_category=None, site_sub_category=None, tenant_id=None,
                     site_type=None, site_on=None, status=None):
    """
    Fetch live (OPEN) alarms for the logged-in user's sites.
    Returns a plain dict (no JsonResponse) so it can be called directly
    by gemini_service as a tool function, or wrapped by the HTTP view below.
    """
    user_data = request.session.get('user_data')
    user_aid  = request.session.get('user_id')
    if not user_data:
        return {"error": "User not logged in"}
    user_ctmid = user_data[5]

    filters = {k: v for k, v in {
        'state_id': state_id, 'dist_id': dist_id, 'cluster_id': cluster_id,
        'site_id': site_id, 'imei': imei, 'site_name': site_name,
        'global_id': global_id, 'site_category': site_category,
        'site_sub_category': site_sub_category, 'tenant_id': tenant_id,
        'site_type': site_type, 'site_on': site_on, 'status': status,
    }.items() if v}

    # ── Step 1: Get allowed IMEIs for this user from third_db ──────────────
    trackers = list(
        TpmsTrackerMaster.objects
        .using('third_db')
        .filter(ctmid=user_ctmid, ptye=6)
        .filter(
            Q(aid_l1=user_aid) | Q(aid_l2=user_aid) | Q(aid_l3=user_aid) |
            Q(aid_l4=user_aid) | Q(aid_l5=user_aid)
        )
        .values('gsm_imei_no', 'site_id')
    )
    if not trackers:
        return {"total": 0, "data": []}
    imeis = [t['gsm_imei_no'] for t in trackers]

    # ── Step 2: Fetch OPEN live_alarms from fifth_db ────────────────────────
    alarm_query = """
        SELECT
            id, alarm_name, table_name, column_name, site_id, imei,
            start_value, end_value, start_time, end_time, duration,
            status, start_volt, end_volt
        FROM sn_live_alarms
        WHERE imei IN %s
          AND status = 'OPEN'
    """
    alarm_params = [tuple(imeis)]

    if filters.get('site_id'):
        alarm_query += " AND site_id = %s"; alarm_params.append(filters['site_id'])
    if filters.get('imei'):
        alarm_query += " AND imei = %s"; alarm_params.append(filters['imei'])

    alarm_query += " ORDER BY start_time DESC"

    with connections['fifth_db'].cursor() as cursor:
        cursor.execute(alarm_query, alarm_params)
        alarm_records = dictfetchall(cursor)

    if not alarm_records:
        return {"total": 0, "data": []}

    # ── Step 3: Fetch site info from third_db ───────────────────────────────
    alarm_imeis    = list({r['imei'] for r in alarm_records if r.get('imei')})
    alarm_site_ids = list({r['site_id'] for r in alarm_records if r.get('site_id')})

    tracker_query = """
        SELECT
            gsm_imei_no, site_id, globel_id AS global_id, site_name,
            state_id, dist_id, cluster_id
        FROM tpms_tracker_master
        WHERE gsm_imei_no IN %s
          AND site_id IN %s
          AND ctmid = %s
          AND ptye = 6
    """
    tracker_params = [tuple(alarm_imeis), tuple(alarm_site_ids), user_ctmid]

    if filters.get('state_id'):
        tracker_query += " AND state_id = %s"; tracker_params.append(filters['state_id'])
    if filters.get('dist_id'):
        tracker_query += " AND dist_id = %s"; tracker_params.append(filters['dist_id'])
    if filters.get('cluster_id'):
        tracker_query += " AND cluster_id = %s"; tracker_params.append(filters['cluster_id'])
    if filters.get('site_name'):
        tracker_query += " AND site_name LIKE %s"; tracker_params.append(f"%{filters['site_name']}%")
    if filters.get('global_id'):
        tracker_query += " AND globel_id = %s"; tracker_params.append(filters['global_id'])
    if filters.get('site_category'):
        tracker_query += " AND site_category = %s"; tracker_params.append(filters['site_category'])
    if filters.get('site_sub_category'):
        tracker_query += " AND site_sub_category = %s"; tracker_params.append(filters['site_sub_category'])
    if filters.get('tenant_id'):
        tracker_query += " AND tenant_id = %s"; tracker_params.append(filters['tenant_id'])
    if filters.get('site_type'):
        tracker_query += " AND site_type = %s"; tracker_params.append(filters['site_type'])
    if filters.get('site_on'):
        tracker_query += " AND site_on = %s"; tracker_params.append(filters['site_on'])

    with connections['third_db'].cursor() as cursor:
        cursor.execute(tracker_query, tracker_params)
        tracker_records = dictfetchall(cursor)

    tracker_map = {t['gsm_imei_no']: t for t in tracker_records}

    # ── Step 4: Merge and build response ────────────────────────────────────
    data = []
    for r in alarm_records:
        tracker = tracker_map.get(r.get('imei'), {})
        if not tracker:
            continue

        record = {
            'id':          r.get('id'),
            'global_id':   tracker.get('global_id'),
            'site_id':     r.get('site_id'),
            'site_name':   tracker.get('site_name'),
            'imei':        r.get('imei'),
            'alarm_name':  r.get('alarm_name'),
            'table_name':  r.get('table_name'),
            'column_name': r.get('column_name'),
            'active_alarm': {
                'alarm_name':   r.get('alarm_name'),
                'status':       'active',
                'activated_at': fmt_dt(r.get('start_time')),
            },
            'status':       'ACTIVE',
            'status_label': 'ACTIVE',
            'status_class': 'badge-danger',
            'start_time':   fmt_dt(r.get('start_time')),
            'end_time':     fmt_dt(r.get('end_time')),
            'active_time':  r.get('duration'),
            'start_volt':   r.get('start_volt'),
            'end_volt':     r.get('end_volt'),
            'start_volt_display': f"{r['start_volt']:.2f}V" if r.get('start_volt') is not None else 'N/A',
            'end_volt_display':   f"{r['end_volt']:.2f}V"   if r.get('end_volt')   is not None else 'N/A',
        }
        data.append(record)

    return {"total": len(data), "data": data}







# ── HTTP view — used by your existing frontend, unchanged behavior ─────────
@require_http_methods(["GET"])
def live_alarms_snmp(request):
    result = get_live_alarms(
        request,
        state_id=request.GET.get('state_id'),
        dist_id=request.GET.get('district_id'),
        cluster_id=request.GET.get('cluster_id'),
        site_id=request.GET.get('site_id'),
        imei=request.GET.get('imei'),
        site_name=request.GET.get('site_name'),
        global_id=request.GET.get('global_id'),
        site_category=request.GET.get('site_category'),
        site_sub_category=request.GET.get('site_sub_category'),
        tenant_id=request.GET.get('tenant_id'),
        site_type=request.GET.get('site_type'),
        site_on=request.GET.get('site_on'),
        status=request.GET.get('status'),
    )
    if "error" in result:
        return JsonResponse({"status": "error", "message": result["error"]}, status=401)
    return JsonResponse({"status": "success", **result})