from functools import wraps
from django.http import HttpResponseForbidden, JsonResponse

# Block an entire client (all users under this ctmid)
BLOCKED_SNMP_CTMIDS = {'90'}

# Block individual users (by aid / session user_id)
BLOCKED_SNMP_AIDS = {'17685'}


def get_user_ctmid(request):
    user_data = request.session.get('user_data', [])
    if user_data and len(user_data) > 5 and user_data[5] is not None:
        return str(user_data[5]).strip()
    return ''


def get_user_aid(request):
    aid = request.session.get('user_id')
    return str(aid).strip() if aid is not None else ''


def is_snmp_blocked(request):
    ctmid = get_user_ctmid(request)
    aid = get_user_aid(request)
    blocked_ctmids = {str(c).strip() for c in BLOCKED_SNMP_CTMIDS}
    blocked_aids = {str(a).strip() for a in BLOCKED_SNMP_AIDS}
    return (ctmid in blocked_ctmids) and (aid in blocked_aids)


def snmp_access_required(view_func):
    @wraps(view_func)
    def _wrapped(request, *args, **kwargs):
        if is_snmp_blocked(request):
            if request.path.startswith('/snmp/api/'):
                return JsonResponse({'success': False, 'error': 'Access denied'}, status=403)
            return HttpResponseForbidden('Access denied')
        return view_func(request, *args, **kwargs)
    return _wrapped