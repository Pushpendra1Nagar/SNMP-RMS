from django.shortcuts import render
import json
import logging
import time
import traceback
from collections import defaultdict
from datetime import datetime, timedelta, date, time
from decimal import Decimal
from operator import itemgetter
from urllib.parse import unquote
import re
from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.core.cache import cache
from django.core.paginator import Paginator
from django.db import connections
from django.db.models import (
    Avg, Sum, Count, Q, F, Max, Min
)
from django.http import (
    HttpResponse, JsonResponse, FileResponse, StreamingHttpResponse
)
from django.shortcuts import render, redirect
from django.utils import timezone
from django.utils.decorators import method_decorator
from django.utils.timezone import localtime
from django.views import View
from django.views.decorators.cache import cache_page
from django.views.decorators.csrf import csrf_exempt
from django.views.decorators.http import require_http_methods
import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Border, Side, Alignment
)
from rest_framework.views import APIView
from rest_framework.response import Response
from .models import *


import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from django.http import HttpResponse
from django.db import connections
from datetime import datetime
from django.utils import timezone as tz
import logging
from RMS_app.middlewares import custom_login_required, check_session

logger = logging.getLogger(__name__)

from django.shortcuts import render
from django.db.models import Q
from .models import RmsSiteIncData
 
from django.shortcuts import render
from django.db.models import Q
from .models import RmsSiteIncData

# ============================================
# views.py - Complete Battery Health Assessment
# ============================================
from django.shortcuts import render
from django.http import JsonResponse
from django.db.models import Q
from django.db import connections
from .models import RmsSiteIncData
import re
from datetime import datetime, timedelta
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from django.http import HttpResponse
from datetime import datetime
import io
        

# ==================== HELPER FUNCTIONS FROM ASSET HEALTH ====================

def get_battery_sessions_data(imeis):

    if not imeis:
        return {}

    sixty_days_ago = (datetime.now() - timedelta(days=60)).date()

    sessions_map = {}

    try:
        with connections['fifth_db'].cursor() as cursor:
            placeholders = ','.join(['%s'] * len(imeis))
            cursor.execute(f"""
                SELECT imei, start_time, end_time
                FROM orion_energy_log
                WHERE imei IN ({placeholders})
                  AND source = 'SOBT'
                  AND DATE(start_time) >= %s
                  AND start_time IS NOT NULL
                  AND end_time IS NOT NULL
                ORDER BY imei, start_time DESC
            """, list(imeis) + [sixty_days_ago])

            rows = cursor.fetchall()

            for row in rows:
                imei      = row[0]
                seg_start = row[1]
                seg_end   = row[2]

                if imei not in sessions_map:
                    sessions_map[imei] = []

                # Strip tz if present
                if hasattr(seg_start, 'tzinfo') and seg_start.tzinfo:
                    seg_start = seg_start.replace(tzinfo=None)
                if hasattr(seg_end, 'tzinfo') and seg_end.tzinfo:
                    seg_end = seg_end.replace(tzinfo=None)

                # Split multi-day segments day-by-day (same logic as master report)
                current = seg_start
                while current.date() <= seg_end.date():
                    day_end = datetime.combine(current.date(), __import__('datetime').time(23, 59, 59))
                    chunk_end = min(seg_end, day_end)

                    duration_minutes = (chunk_end - current).total_seconds() / 60

                    if duration_minutes > 0:
                        sessions_map[imei].append({
                            'duration_minutes': int(duration_minutes),
                            'start_time': current.strftime('%H:%M:%S'),
                            'end_time':   chunk_end.strftime('%H:%M:%S'),
                            'date':       current.date(),
                        })

                    current = datetime.combine(
                        current.date() + __import__('datetime').timedelta(days=1),
                        __import__('datetime').time(0, 0, 0)
                    )
                    if current >= seg_end:
                        break

    except Exception as e:
        print(f"Error fetching battery sessions: {e}")

    return sessions_map    
    

def calculate_duration_minutes(start_time, end_time):
    """Calculate duration in minutes between two time strings (HH:MM:SS)"""
    try:
        fmt = '%H:%M:%S'
        start = datetime.strptime(start_time, fmt)
        end = datetime.strptime(end_time, fmt)
        
        if end < start:
            end = end.replace(day=start.day + 1)
        
        duration = (end - start).total_seconds() / 60
        return int(duration)
    except:
        return 0


def verify_battery_backup(declared_backup, actual_sessions):
    """
    Verify battery backup - now handles sites without declared backup
    """
    result = {
        'status': 'unknown',
        'message': 'No backup data available',
        'longest_session_minutes': 0,
        'longest_session_hours': 0,
        'avg_session_minutes': 0,
        'avg_session_hours': 0,
        'total_sessions': 0
    }
    
    declared_minutes = parse_backup_to_minutes(declared_backup)
    declared_hours = round(declared_minutes / 60, 2) if declared_minutes > 0 else 0
    
    if not actual_sessions or len(actual_sessions) == 0:
        if declared_minutes == 0:
            result['status'] = 'no_data'
            result['message'] = 'No backup data or battery sessions'
        else:
            result['status'] = 'no_sessions'
            result['message'] = f'Declared backup: {declared_hours} hrs, but no sessions recorded'
        return result
    
    # Process actual sessions
    session_durations = []
    for s in actual_sessions:
        if isinstance(s, dict):
            session_durations.append(s.get('duration_minutes', 0))
        else:
            session_durations.append(s)
    
    session_durations = [d for d in session_durations if d > 0]
    
    if not session_durations:
        result['status'] = 'no_sessions'
        result['message'] = 'No valid battery sessions recorded'
        return result
    
    longest_session = max(session_durations)
    avg_session = sum(session_durations) / len(session_durations)
    total_sessions = len(session_durations)
    
    result['longest_session_minutes'] = longest_session
    result['longest_session_hours'] = round(longest_session / 60, 2)
    result['avg_session_minutes'] = round(avg_session, 1)
    result['avg_session_hours'] = round(avg_session / 60, 2)
    result['total_sessions'] = total_sessions
    
    longest_hours = round(longest_session / 60, 2)
    avg_hours = round(avg_session / 60, 2)
    
    # NEW LOGIC: Different handling for sites with/without declared backup
    if declared_minutes == 0:
        result['status'] = 'measured_only'
        result['message'] = f'Measured backup: {longest_hours} hrs (longest), {avg_hours} hrs (avg) - No declared backup to compare'
        return result
    
    # Original logic for sites WITH declared backup
    sessions_over_80_percent = sum(1 for d in session_durations if d >= declared_minutes * 0.8)
    
    if longest_session >= declared_minutes * 1.2:
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'exceeds_specification'
        result['message'] = f'Exceeds expectations - {longest_hours} hrs ({percentage}% of {declared_hours} hrs declared)'
        
    elif longest_session >= declared_minutes:
        result['status'] = 'verified'
        result['message'] = f'Verified - {longest_hours} hrs (meets {declared_hours} hrs declared)'
        
    elif sessions_over_80_percent >= 2:
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'acceptable'
        result['message'] = f'Good performance - Longest: {longest_hours} hrs ({percentage}%). Sessions likely ended due to mains restoration'
        
    elif longest_session >= declared_minutes * 0.5:
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'monitor'
        result['message'] = f'Monitor - Longest: {longest_hours} hrs ({percentage}%). Consider full discharge test'
        
    else:
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'review'
        result['message'] = f'Review recommended - Longest: {longest_hours} hrs ({percentage}%). Investigation needed'
    
    return result
    
    
def parse_backup_to_minutes(backup_str):
    """
    Parse backup string to minutes
    Handles formats like: "30 mins", "1 hour", "1.5 hrs", "2:30", "1:30:00hr" etc.
    """
    if not backup_str or backup_str == '-':
        return 0
    
    backup_str = str(backup_str).lower().strip()
    
    try:
        if backup_str.count(':') >= 2:
            time_part = backup_str.split('hr')[0].split('hour')[0].strip()
            parts = time_part.split(':')
            hours = int(parts[0])
            minutes = int(parts[1])
            return hours * 60 + minutes
        
        if ':' in backup_str:
            parts = backup_str.split(':')
            hours = int(parts[0])
            minutes = int(parts[1].split()[0])
            return hours * 60 + minutes
        
        if 'min' in backup_str:
            minutes = int(''.join(filter(str.isdigit, backup_str)))
            return minutes
        
        if 'hour' in backup_str or 'hr' in backup_str:
            import re
            match = re.search(r'(\d+\.?\d*)', backup_str)
            if match:
                hours = float(match.group(1))
                return int(hours * 60)
        
        if backup_str.replace('.', '').isdigit():
            return int(float(backup_str))
        
    except:
        pass
    
    return 0        
    
        
def get_avg_eb_hours(imei, days=60):

    if not imei:
        return 0

    end_date   = datetime.now().date()
    start_date = end_date - timedelta(days=days)

    try:
        with connections['fifth_db'].cursor() as cursor:
            cursor.execute("""
                SELECT DATE(start_time) AS day,
                       SUM(
                           TIMESTAMPDIFF(SECOND,
                               GREATEST(start_time, CONCAT(DATE(start_time), ' 00:00:00')),
                               LEAST(end_time,      CONCAT(DATE(start_time), ' 23:59:59'))
                           )
                       ) AS soeb_seconds
                FROM orion_energy_log
                WHERE imei = %s
                  AND source = 'SOEB'
                  AND DATE(start_time) BETWEEN %s AND %s
                  AND start_time IS NOT NULL
                  AND end_time   IS NOT NULL
                GROUP BY DATE(start_time)
            """, [imei, start_date, end_date])

            rows = cursor.fetchall()

        if not rows:
            return 0

        total_hours = 0
        valid_days  = 0

        for row in rows:
            soeb_seconds = row[1]
            if soeb_seconds and soeb_seconds > 0:
                total_hours += float(soeb_seconds) / 3600.0
                valid_days  += 1

        return round(total_hours / valid_days, 2) if valid_days > 0 else 0

    except Exception as e:
        print(f"Error fetching EB hours: {e}")
        return 0
        
def get_longest_mains_fail_duration(imei, days=60):
    """
    Get the longest mains fail (EB outage) duration in the last 60 days.
    Logic: For each day, calculate EB hours. The day with LEAST EB hours
    gives us the longest mains fail = 24 - min_eb_hours_in_a_day
    """
    if not imei:
        return 0

    end_date   = datetime.now().date()
    start_date = end_date - timedelta(days=days)

    try:
        with connections['fifth_db'].cursor() as cursor:
            cursor.execute("""
                SELECT DATE(start_time) AS day,
                       SUM(
                           TIMESTAMPDIFF(SECOND,
                               GREATEST(start_time, CONCAT(DATE(start_time), ' 00:00:00')),
                               LEAST(end_time,      CONCAT(DATE(start_time), ' 23:59:59'))
                           )
                       ) AS soeb_seconds
                FROM orion_energy_log
                WHERE imei = %s
                  AND source = 'SOEB'
                  AND DATE(start_time) BETWEEN %s AND %s
                  AND start_time IS NOT NULL
                  AND end_time   IS NOT NULL
                GROUP BY DATE(start_time)
            """, [imei, start_date, end_date])

            rows = cursor.fetchall()

        if not rows:
            return 0

        # Find the day with minimum EB hours (= maximum mains fail day)
        min_eb_seconds = min(float(row[1]) for row in rows if row[1] and row[1] > 0)
        min_eb_hours = min_eb_seconds / 3600.0
        
        longest_mains_fail = 24.0 - min_eb_hours
        return round(longest_mains_fail, 2)

    except Exception as e:
        print(f"Error fetching longest mains fail: {e}")
        return 0
        
        
def assess_battery_health(site_data):
    """
    UPDATED: Battery health assessment with TWO replacement categories only:
    Categories:
    - Healthy & Sufficient Capacity
    - Insufficient Capacity  
    - Critically: To be Replaced (< 50% of requirement)
    - Poor: To be Replaced (50-100% of requirement OR age exceeded with poor performance)
    - Inefficient Operation
    - Insufficient Data
    """
    assessment = {
        'category': 'Insufficient Data',
        'category_code': 6,
        'color': '#6c757d',
        'icon': 'question',
        'details': [],
        'recommendations': [],
        'conditions_met': {
            'battery_type_identified': False,
            'capacity_adequate': False,
            'backup_adequate': False,
            'aging_acceptable': False,
            'configuration_efficient': False
        },
        'capacity_analysis': {},
        'backup_analysis': {},
        'aging_analysis': {},
        'data_available': {
            'capacity': False,
            'backup_hours': False,
            'aging': False,
            'eb_hours': False
        }
    }
    
    # Safe conversion helper
    def safe_float(value, default=0):
        try:
            if value is None or value == '' or str(value).upper() in ['NONE', 'N/A', 'NULL', '-']:
                return default
            val_str = str(value).strip()
            import re
            match = re.search(r'(\d+\.?\d*)', val_str)
            if match:
                return float(match.group(1))
            return default
        except (ValueError, TypeError):
            return default
    
    # ========================================================================
    # STEP 0: VALIDATE BATTERY TYPE
    # ========================================================================
    battery_type = site_data.get('battery_type', '') or ''
    if battery_type:
        battery_type = str(battery_type).strip()
    
    if not battery_type or battery_type.upper() in ['NONE', 'N/A', 'NULL', '']:
        assessment['details'].append('Battery type not specified')
        assessment['recommendations'].append('Add battery type information')
        return assessment
    
    is_vrla = 'vrla' in battery_type.lower()
    is_lithium = 'lithium' in battery_type.lower() or 'li' in battery_type.lower()
    
    assessment['conditions_met']['battery_type_identified'] = True
    
    # ========================================================================
    # STEP 1: GET SITE INFORMATION
    # ========================================================================
    tenant_count = int(safe_float(site_data.get('tenant_count', 1)) or 1)
    raw_site_type = site_data.get('site_type')
    if raw_site_type is None or str(raw_site_type).strip().upper() in ['', 'NONE', 'NULL', 'N/A', '-']:
        site_type = 'OD'
    else:
        site_type = str(raw_site_type).strip().upper()
    
    # Check DG presence
    dg_presence_value = str(site_data.get('dg_presence') or '').strip().lower()
    has_dg = dg_presence_value in ['yes', 'y', 'true', '1']
    
    # ========================================================================
    # STEP 2: CALCULATE TOTAL CAPACITY
    # ========================================================================
    total_ah = safe_float(site_data.get('calculated_total_ah')) or safe_float(site_data.get('total_ah'))
    
    if not total_ah or total_ah == 0:
        bank_capacities = [
            safe_float(site_data.get('battery_bank_capacity_in_ah')),
            safe_float(site_data.get('battery_bank_2_capacity_in_ah')),
            safe_float(site_data.get('battery_bank_3_capacity_in_ah')),
            safe_float(site_data.get('battery_bank_4_capacity_in_ah'))
        ]
        total_ah = sum([cap for cap in bank_capacities if cap > 0])
    
    if total_ah > 0:
        assessment['data_available']['capacity'] = True
    
    # ========================================================================
    # STEP 3: DYNAMIC CAPACITY REQUIREMENT
    # ========================================================================
    if is_lithium:
        required_ah = tenant_count * 200
        assessment['capacity_analysis']['required_ah_per_tenant'] = 200
    else:
        required_ah = tenant_count * 300
        assessment['capacity_analysis']['required_ah_per_tenant'] = 300
    
    assessment['capacity_analysis']['total_ah'] = total_ah
    assessment['capacity_analysis']['required_ah'] = required_ah
    assessment['capacity_analysis']['tenant_count'] = tenant_count
    
    if total_ah > 0:
        capacity_ratio = total_ah / required_ah if required_ah > 0 else 0
        assessment['capacity_analysis']['capacity_ratio'] = capacity_ratio
        assessment['capacity_analysis']['percentage'] = int(capacity_ratio * 100)
        
        assessment['details'].append(
            f'Installed capacity: {int(total_ah)} AH ({int(capacity_ratio*100)}% of requirement)'
        )
        
        if capacity_ratio >= 0.8:
            assessment['conditions_met']['capacity_adequate'] = True
        else:
            assessment['details'].append(f'Insufficient capacity: Only {int(capacity_ratio*100)}% of requirement')
            assessment['recommendations'].append(f'Increase capacity by {int(required_ah - total_ah)} AH')
    else:
        assessment['details'].append('Battery capacity data not available')
    
    # ========================================================================
    # STEP 4: PARSE BATTERY AGE
    # ========================================================================
    battery_age = site_data.get('battery_age', None)
    year_installed = site_data.get('year', None)
    
    if battery_age is None and year_installed:
        try:
            import re
            year_val = str(year_installed).strip().upper()
            
            if year_val and year_val not in ['NONE', 'N/A', 'NULL', '', '-']:
                age_matches = re.findall(r'(\d+)\s*(?:YR|YEAR|YEARS)?', year_val, re.IGNORECASE)
                if age_matches:
                    ages = [int(age) for age in age_matches]
                    battery_age = max(ages)
                elif year_val.isdigit():
                    year_int = int(year_val)
                    if 1900 <= year_int <= 2100:
                        battery_age = 2025 - year_int
        except Exception as e:
            print(f"Error parsing year: {e}")
            battery_age = None
    
    if battery_age is not None and 0 <= battery_age <= 50:
        assessment['data_available']['aging'] = True
        assessment['aging_analysis']['battery_age'] = battery_age
        assessment['aging_analysis']['year_installed'] = year_installed
    
    # ========================================================================
    # STEP 5: GET EB RUN HOURS
    # ========================================================================
    avg_eb_hours = safe_float(site_data.get('avg_eb_hours'))
    
    if avg_eb_hours > 0:
        assessment['data_available']['eb_hours'] = True
        assessment['backup_analysis']['avg_eb_hours'] = avg_eb_hours
    
    # ========================================================================
    # STEP 6: GET MEASURED BACKUP HOURS (longest_session_hours)
    # ========================================================================
    longest_session_hours = safe_float(site_data.get('longest_session_hours'))
    
    if longest_session_hours and longest_session_hours > 0:
        assessment['data_available']['backup_hours'] = True
        assessment['backup_analysis']['longest_session_hours'] = longest_session_hours
        assessment['backup_analysis']['source'] = 'measured'
    
    # ========================================================================
    # STEP 7: BACKUP REQUIREMENT BASED ON TABLE #3
    # ========================================================================
    backup_requirement = None
    backup_requirement_note = ""
    
    # 1. Indoor sites
    if site_type == 'ID' or 'indoor' in site_type.lower():
        backup_requirement = 0.5
        backup_requirement_note = "Indoor Site"
        
    # 2. Outdoor sites - based on EB hours
    elif 'outdoor' in site_type.lower() or 'od' in site_type.lower() or site_type == 'OD':
        if avg_eb_hours > 0:
            if avg_eb_hours > 20:
                backup_requirement = 1.0
                backup_requirement_note = f"Outdoor Site (EB: {avg_eb_hours:.1f}hrs > 20)"
            elif avg_eb_hours >= 16:
                backup_requirement = 1.5
                backup_requirement_note = f"Outdoor Site (EB: {avg_eb_hours:.1f}hrs 16-20)"
            else:
                backup_requirement = 2.0
                backup_requirement_note = f"Outdoor Site (EB: {avg_eb_hours:.1f}hrs < 16)"
        else:
            backup_requirement = 2.0
            backup_requirement_note = "Outdoor Site (no EB data - default 2hr)"
            
    # 3. Default for other/unknown site types
    else:
        backup_requirement = 2.0
        backup_requirement_note = f"Unknown Site Type '{site_type}' (default 2hr)"
    
    # Add DG/non-DG info to note
    if has_dg:
        backup_requirement_note = f"[DG] {backup_requirement_note}"
    else:
        backup_requirement_note = f"[Non-DG] {backup_requirement_note}"
    
    assessment['backup_analysis']['required_backup_hours'] = backup_requirement
    assessment['backup_analysis']['requirement_note'] = backup_requirement_note
    
    # ========================================================================
    # STEP 8: CHECK DATA SUFFICIENCY
    # ========================================================================
    if longest_session_hours is None or longest_session_hours == 0:
        assessment['category'] = 'Insufficient Data'
        assessment['category_code'] = 6
        assessment['color'] = '#6c757d'
        assessment['icon'] = 'question'
        assessment['details'].append('No battery session data available for verification')
        assessment['recommendations'].append('Monitor site to capture battery session data')
        return assessment
    
    missing_data = []
    if not assessment['data_available']['capacity']:
        missing_data.append('Battery Capacity')
    if not assessment['data_available']['aging']:
        missing_data.append('Battery Age')
    
    if len(missing_data) >= 2:
        assessment['category'] = 'Insufficient Data'
        assessment['category_code'] = 6
        assessment['color'] = '#6c757d'
        assessment['icon'] = 'question'
        assessment['details'].append(f'Missing: {", ".join(missing_data)}')
        assessment['recommendations'].append('Update site records with missing information')
        return assessment
    
    # ========================================================================
    # STEP 9: EVALUATE ALL CONDITIONS
    # ========================================================================
    backup_flag = 'unknown'
    aging_flag = 'unknown'
    capacity_flag = 'unknown'
    config_flag = 'efficient'
    
    # --- BACKUP EVALUATION USING TABLE #3 LOGIC ---
    if longest_session_hours is not None and backup_requirement is not None:
        assessment['details'].append(f'Longest backup session: {longest_session_hours:.1f} hrs')
        assessment['details'].append(f'Required backup: {backup_requirement:.1f} hrs ({backup_requirement_note})')
        
        requirement_percentage = (longest_session_hours / backup_requirement * 100) if backup_requirement > 0 else 0
        
        # UPDATED LOGIC: Two-tier categorization
        if longest_session_hours < (backup_requirement * 0.5):  # Less than 50% of requirement
            backup_flag = 'critically_poor'
            assessment['details'].append(f'CRITICALLY POOR: {longest_session_hours:.1f}hrs (only {requirement_percentage:.0f}% of {backup_requirement:.1f}hr requirement)')
            assessment['details'].append('Severely degraded - immediate replacement needed')
            
        elif longest_session_hours < backup_requirement:  # 50-100% of requirement
            backup_flag = 'poor'
            assessment['details'].append(f'POOR: {longest_session_hours:.1f}hrs ({requirement_percentage:.0f}% of {backup_requirement:.1f}hr requirement)')
            assessment['details'].append('Below acceptable performance threshold')
            
        else:  # Meets or exceeds requirement
            backup_flag = 'good'
            if longest_session_hours >= backup_requirement * 1.2:
                assessment['details'].append(f'EXCELLENT: {longest_session_hours:.1f}hrs exceeds {backup_requirement:.1f}hr requirement')
            else:
                assessment['details'].append(f'GOOD: {longest_session_hours:.1f}hrs meets {backup_requirement:.1f}hr requirement')
            assessment['conditions_met']['backup_adequate'] = True
    
    # --- AGING EVALUATION ---
    if battery_age is not None:
        assessment['details'].append(f'Battery age: {battery_age} years')
        age_limit = 4 if is_vrla else 8
        assessment['aging_analysis']['age_limit'] = age_limit
        battery_type_name = "VRLA" if is_vrla else "Lithium"
        
        if battery_age > age_limit:
            if backup_flag == 'good':
                aging_flag = 'concern_but_functional'
                assessment['details'].append(
                    f'{battery_type_name} battery exceeds {age_limit} yr limit but performing well'
                )
                assessment['conditions_met']['aging_acceptable'] = True
                assessment['recommendations'].append('Battery exceeds age limit but performing well - monitor closely')
                assessment['recommendations'].append('Plan replacement within next maintenance cycle')
            else:
                aging_flag = 'exceeded'
                assessment['details'].append(f'{battery_type_name} exceeds {age_limit} yr limit')
                assessment['details'].append('Battery has exceeded service life')
        elif battery_age > (age_limit - 1):
            aging_flag = 'concern'
            assessment['details'].append(f'{battery_type_name} approaching {age_limit} yr limit')
            assessment['recommendations'].append(f'Plan battery replacement soon')
            assessment['conditions_met']['aging_acceptable'] = True
        else:
            aging_flag = 'good'
            assessment['details'].append(f'Battery age within service life')
            assessment['conditions_met']['aging_acceptable'] = True
    
    # --- CAPACITY EVALUATION ---
    if total_ah > 0 and required_ah > 0:
        capacity_ratio = total_ah / required_ah
        
        if capacity_ratio < 0.8:
            capacity_flag = 'insufficient'
            assessment['details'].append(
                f'INSUFFICIENT: {int(total_ah)} AH vs {required_ah} AH required'
            )
            assessment['details'].append('Capacity below 80% of requirement')
            assessment['recommendations'].append(f'Add {int(required_ah - total_ah)} AH capacity')
        else:
            capacity_flag = 'adequate'
            assessment['conditions_met']['capacity_adequate'] = True
    
    # --- CONFIGURATION EVALUATION ---
    parallel = site_data.get('parallel', 'N')
    num_banks = safe_float(site_data.get('number_of_battery_banks', 0))
    
    if parallel in ['Y', 'Yes', 'yes', 'y'] and num_banks > 1:
        capacities = [
            safe_float(site_data.get('battery_bank_capacity_in_ah')),
            safe_float(site_data.get('battery_bank_2_capacity_in_ah')),
            safe_float(site_data.get('battery_bank_3_capacity_in_ah')),
            safe_float(site_data.get('battery_bank_4_capacity_in_ah'))
        ]
        capacities = [c for c in capacities if c and c > 0]
        unique_capacities = list(set(capacities))
        
        if len(unique_capacities) > 1:
            config_flag = 'inefficient'
            assessment['details'].append('INEFFICIENT: Mixed capacities in parallel')
            assessment['details'].append(f'Different bank capacities: {[int(c) for c in unique_capacities]} AH')
            assessment['recommendations'].append('Replace with uniform capacity batteries')
        else:
            assessment['conditions_met']['configuration_efficient'] = True
    else:
        assessment['conditions_met']['configuration_efficient'] = True
    
    # ========================================================================
    # STEP 10: FINAL CATEGORIZATION - UPDATED WITH TWO REPLACEMENT CATEGORIES
    # NEW PRIORITY ORDER:
    # 1. Critically: To be Replaced (< 50% backup requirement)
    # 2. Poor: To be Replaced (50-100% backup requirement OR age exceeded with poor performance)
    # 3. Insufficient Capacity
    # 4. Inefficient Operation
    # 5. Healthy (age may be exceeded but ALL performance criteria met)
    # ========================================================================
    
    # CRITICALLY: TO BE REPLACED - Backup < 50% of requirement
    if backup_flag == 'critically_poor':
        assessment['category'] = 'Critically: To be Replaced'
        assessment['category_code'] = 5
        assessment['color'] = '#dc3545'
        assessment['icon'] = 'x-circle'
        assessment['recommendations'].append('EMERGENCY: Replace battery immediately - severely degraded')
        return assessment
    
    # POOR: TO BE REPLACED - Backup 50-100% OR age exceeded with poor performance
    if backup_flag == 'poor':
        assessment['category'] = 'Poor: To be Replaced'
        assessment['category_code'] = 7
        assessment['color'] = '#fd7e14'
        assessment['icon'] = 'alert-circle'
        assessment['recommendations'].append('Replace battery soon - performance below acceptable threshold')
        assessment['recommendations'].append('Monitor site closely for potential outages')
        return assessment
    
    if aging_flag == 'exceeded' and backup_flag in ['poor', 'critically_poor']:
        assessment['category'] = 'Poor: To be Replaced'
        assessment['category_code'] = 7
        assessment['color'] = '#fd7e14'
        assessment['icon'] = 'alert-circle'
        assessment['recommendations'].append('Replace battery due to age and performance issues')
        return assessment
    
    # INSUFFICIENT CAPACITY
    if capacity_flag == 'insufficient':
        assessment['category'] = 'Insufficient Capacity'
        assessment['category_code'] = 2
        assessment['color'] = '#ffc107'
        assessment['icon'] = 'alert-triangle'
        return assessment
    
    # INEFFICIENT OPERATION
    if config_flag == 'inefficient':
        assessment['category'] = 'Inefficient Operation'
        assessment['category_code'] = 4
        assessment['color'] = '#ff9800'
        assessment['icon'] = 'alert'
        return assessment
    
    # HEALTHY - Age may be exceeded but ALL performance criteria met
    if aging_flag == 'concern_but_functional':
        assessment['category'] = 'Healthy & Sufficient Capacity'
        assessment['category_code'] = 1
        assessment['color'] = '#28a745'
        assessment['icon'] = 'check-circle'
        assessment['details'].append('Battery meets all performance criteria despite age')
        return assessment
    
    # POOR: TO BE REPLACED - Age exceeded with no performance data
    if aging_flag == 'exceeded':
        assessment['category'] = 'Poor: To be Replaced'
        assessment['category_code'] = 7
        assessment['color'] = '#fd7e14'
        assessment['icon'] = 'alert-circle'
        assessment['recommendations'].append('Schedule battery replacement due to age')
        return assessment
    
    # HEALTHY - All checks passed
    assessment['category'] = 'Healthy & Sufficient Capacity'
    assessment['category_code'] = 1
    assessment['color'] = '#28a745'
    assessment['icon'] = 'check-circle'
    assessment['details'].append('Battery meets all health criteria')
    assessment['recommendations'].append('Continue regular monitoring')
    assessment['recommendations'].append('Schedule periodic discharge test')
    
    return assessment    
    
    
def calculate_battery_charge_discharge_rates(imei, days=60):
    """
    Calculate battery charging and discharging rates based on actual battery events.
    Uses orion_energy_log (source = 'SOBT') to identify discharge periods.
    Matches session-detection logic used by get_battery_sessions_data().
    """
    from datetime import datetime, timedelta
    from django.db import connections

    if not imei:
        return {
            'discharge_rate_per_10min': 0,
            'charge_rate_per_10min': 0,
            'discharge_rate_per_hour': 0,
            'charge_rate_per_hour': 0,
            'max_voltage': 0,
            'min_voltage': 0,
            'longest_discharge_duration': 0,
            'charge_duration': 0,
            'has_data': False,
            'time_to_depletion_hours': 0,
            'discharge_efficiency': 'N/A'
        }

    end_date = datetime.now().date()
    start_date = end_date - timedelta(days=days)

    try:
        # Step 1: Get all SOBT (Site On Battery) events from orion_energy_log
        battery_alarms_query = """
            SELECT 
                start_time,
                end_time
            FROM orion_energy_log
            WHERE imei = %s
            AND source = 'SOBT'
            AND DATE(start_time) >= %s
            AND start_time IS NOT NULL
            AND end_time IS NOT NULL
            ORDER BY start_time ASC
        """

        battery_sessions = []

        with connections['fifth_db'].cursor() as cursor:
            cursor.execute(battery_alarms_query, [imei, start_date])
            rows = cursor.fetchall()

            for row in rows:
                start_time = row[0]
                end_time = row[1]

                # Strip tz if present (same as get_battery_sessions_data)
                if hasattr(start_time, 'tzinfo') and start_time.tzinfo:
                    start_time = start_time.replace(tzinfo=None)
                if hasattr(end_time, 'tzinfo') and end_time.tzinfo:
                    end_time = end_time.replace(tzinfo=None)

                duration_hours = (end_time - start_time).total_seconds() / 3600

                if duration_hours > 0:
                    battery_sessions.append({
                        'start': start_time,
                        'end': end_time,
                        'duration_hours': duration_hours
                    })

        if not battery_sessions:
            return {
                'discharge_rate_per_10min': 0,
                'charge_rate_per_10min': 0,
                'discharge_rate_per_hour': 0,
                'charge_rate_per_hour': 0,
                'max_voltage': 0,
                'min_voltage': 0,
                'longest_discharge_duration': 0,
                'charge_duration': 0,
                'has_data': False,
                'time_to_depletion_hours': 0,
                'discharge_efficiency': 'N/A',
                'message': 'No battery sessions found'
            }

        # Step 2: Get the longest battery session
        longest_session = max(battery_sessions, key=lambda x: x['duration_hours'])

        # Step 3: Get voltage data for this session
        analysis_start = longest_session['start'] - timedelta(hours=1)
        analysis_end = longest_session['end'] + timedelta(hours=24)

        voltage_query = """
            SELECT 
                updated_dt,
                btsBattVolt,
                mainsVoltR,
                mainsVoltY,
                mainsVoltB
            FROM orion_common_table
            WHERE imei = %s
            AND updated_dt BETWEEN %s AND %s
            AND btsBattVolt IS NOT NULL
            AND btsBattVolt > 0
            ORDER BY updated_dt ASC
        """

        voltage_data = []

        with connections['fifth_db'].cursor() as cursor:
            cursor.execute(voltage_query, [imei, analysis_start, analysis_end])
            rows = cursor.fetchall()

            for row in rows:
                voltage_data.append({
                    'timestamp': row[0],
                    'battery_volt': float(row[1]) if row[1] else 0,
                    'has_mains': any([float(row[2] or 0) > 50,
                                     float(row[3] or 0) > 50,
                                     float(row[4] or 0) > 50])
                })

        if not voltage_data:
            return {
                'discharge_rate_per_10min': 0,
                'charge_rate_per_10min': 0,
                'discharge_rate_per_hour': 0,
                'charge_rate_per_hour': 0,
                'max_voltage': 0,
                'min_voltage': 0,
                'longest_discharge_duration': round(longest_session['duration_hours'], 2),
                'charge_duration': 0,
                'has_data': False,
                'time_to_depletion_hours': 0,
                'discharge_efficiency': 'N/A',
                'message': 'No voltage data found for battery sessions'
            }

        # Step 4: Get voltage before battery session (when on mains)
        voltages_before_session = [
            v for v in voltage_data
            if v['timestamp'] < longest_session['start']
            and v['has_mains']
        ]

        if voltages_before_session:
            start_voltage_data = max(voltages_before_session, key=lambda x: x['timestamp'])
            discharge_start_volt = start_voltage_data['battery_volt']
            discharge_start_time = start_voltage_data['timestamp']
        else:
            discharge_voltages = [
                v for v in voltage_data
                if longest_session['start'] <= v['timestamp'] <= longest_session['end']
            ]
            if discharge_voltages:
                discharge_start_volt = discharge_voltages[0]['battery_volt']
                discharge_start_time = discharge_voltages[0]['timestamp']
            else:
                discharge_start_volt = 0
                discharge_start_time = longest_session['start']

        # Step 5: Get minimum voltage during battery session
        discharge_voltages = [
            v for v in voltage_data
            if longest_session['start'] <= v['timestamp'] <= longest_session['end']
        ]

        if not discharge_voltages:
            return {
                'discharge_rate_per_10min': 0,
                'charge_rate_per_10min': 0,
                'discharge_rate_per_hour': 0,
                'charge_rate_per_hour': 0,
                'max_voltage': 0,
                'min_voltage': 0,
                'longest_discharge_duration': round(longest_session['duration_hours'], 2),
                'charge_duration': 0,
                'has_data': False,
                'time_to_depletion_hours': 0,
                'discharge_efficiency': 'N/A',
                'message': 'No voltage data during discharge session'
            }

        min_discharge_data = min(discharge_voltages, key=lambda x: x['battery_volt'])
        discharge_end_volt = min_discharge_data['battery_volt']
        discharge_end_time = min_discharge_data['timestamp']

        # Calculate discharge rate
        discharge_duration_minutes = (discharge_end_time - discharge_start_time).total_seconds() / 60
        discharge_duration_hours = discharge_duration_minutes / 60

        if discharge_duration_hours > 0:
            discharge_rate_per_hour = (discharge_start_volt - discharge_end_volt) / discharge_duration_hours
            discharge_rate_per_10min = discharge_rate_per_hour / 6
        else:
            discharge_rate_per_hour = 0
            discharge_rate_per_10min = 0

        # Step 6: Calculate charge rate after battery session
        charge_voltages = [
            v for v in voltage_data
            if v['timestamp'] > longest_session['end']
            and v['has_mains']
        ]

        if not charge_voltages:
            charge_voltages = [
                v for v in voltage_data
                if v['timestamp'] > longest_session['end']
                and v['battery_volt'] > discharge_end_volt
            ]

        charge_rate_per_hour = 0
        charge_rate_per_10min = 0
        charge_duration_minutes = 0
        charge_duration_hours = 0
        charge_start_volt = discharge_end_volt
        charge_end_volt = 0
        charge_start_time = None
        charge_end_time = None

        if len(charge_voltages) >= 2:
            charge_start_data = charge_voltages[0]
            charge_start_time = charge_start_data['timestamp']
            charge_start_volt = charge_start_data['battery_volt']

            max_charge_data = max(charge_voltages, key=lambda x: x['battery_volt'])
            charge_end_volt = max_charge_data['battery_volt']
            charge_end_time = max_charge_data['timestamp']

            charge_duration_minutes = (charge_end_time - charge_start_time).total_seconds() / 60
            charge_duration_hours = charge_duration_minutes / 60

            if charge_duration_hours > 0:
                charge_rate_per_hour = (charge_end_volt - charge_start_volt) / charge_duration_hours
                charge_rate_per_10min = charge_rate_per_hour / 6

        # Step 7: Get overall voltage stats from last N days
        overall_voltage_query = """
            SELECT 
                btsBattVolt
            FROM orion_common_table
            WHERE imei = %s
            AND updated_dt >= %s
            AND btsBattVolt IS NOT NULL
            AND btsBattVolt > 0
            ORDER BY updated_dt DESC
            LIMIT 1000
        """

        with connections['fifth_db'].cursor() as cursor:
            cursor.execute(overall_voltage_query, [imei, start_date])
            rows = cursor.fetchall()

        all_voltages = [float(row[0]) for row in rows if row[0]]

        if all_voltages:
            max_voltage = max(all_voltages)
            min_voltage = min(all_voltages)
        else:
            session_voltages = [v['battery_volt'] for v in voltage_data]
            max_voltage = max(session_voltages) if session_voltages else 0
            min_voltage = min(session_voltages) if session_voltages else 0

        # Step 8: Get battery information from sn_master_inc_data (raw SQL)
        battery_capacity_ah = 0
        battery_type = ""

        try:
            site_info_query = """
                SELECT 
                    total_ah,
                    battery_bank_capacity_in_ah,
                    battery_bank_2_capacity_in_ah,
                    battery_bank_3_capacity_in_ah,
                    battery_bank_4_capacity_in_ah,
                    battery_type
                FROM sn_master_inc_data
                WHERE imei_number = %s
                LIMIT 1
            """

            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(site_info_query, [imei])
                site_info_row = cursor.fetchone()

            if site_info_row:
                total_ah = 0
                try:
                    total_ah = float(site_info_row[0]) if site_info_row[0] else 0
                except:
                    total_ah = 0

                if total_ah <= 0:
                    banks = [
                        float(site_info_row[1] or 0),
                        float(site_info_row[2] or 0),
                        float(site_info_row[3] or 0),
                        float(site_info_row[4] or 0)
                    ]
                    total_ah = sum([b for b in banks if b > 0])

                battery_capacity_ah = total_ah
                battery_type = str(site_info_row[5]).lower() if site_info_row[5] else ""
        except:
            battery_capacity_ah = 0
            battery_type = ""

        # ====================================================================
        # CALCULATE REALISTIC TIME-TO-DEPLETION
        # ====================================================================
        time_to_depletion_hours = 0
        discharge_efficiency = 'N/A'

        if discharge_duration_hours > 0 and discharge_start_volt > 0 and discharge_end_volt > 0:
            voltage_drop_per_hour = discharge_rate_per_hour

            if voltage_drop_per_hour > 0:
                if "lithium" in battery_type or "li-ion" in battery_type:
                    cutoff_voltage = 44.0
                else:
                    cutoff_voltage = 42.0

                voltage_to_drop = discharge_start_volt - cutoff_voltage

                if voltage_to_drop > 0:
                    correction_factor = 0.7
                    time_to_depletion_hours = (voltage_to_drop / voltage_drop_per_hour) * correction_factor
                    max_realistic_time = 12
                    time_to_depletion_hours = min(time_to_depletion_hours, max_realistic_time)

                    if discharge_duration_hours >= 0.5:
                        voltage_drop_percentage = ((discharge_start_volt - discharge_end_volt) / discharge_start_volt) * 100

                        if voltage_drop_percentage < 2:
                            discharge_efficiency = "Excellent"
                        elif voltage_drop_percentage < 5:
                            discharge_efficiency = "Good"
                        elif voltage_drop_percentage < 10:
                            discharge_efficiency = "Average"
                        else:
                            discharge_efficiency = "Poor"

        if time_to_depletion_hours <= 0 and battery_capacity_ah > 0:
            typical_load_amps = battery_capacity_ah * 0.1
            time_to_depletion_hours = battery_capacity_ah / typical_load_amps
            time_to_depletion_hours = time_to_depletion_hours * 0.8
            max_realistic_time = 8
            time_to_depletion_hours = min(time_to_depletion_hours, max_realistic_time)

        # Step 9: Get all battery sessions for stats
        total_battery_sessions = len(battery_sessions)
        avg_discharge_duration = sum(s['duration_hours'] for s in battery_sessions) / total_battery_sessions if total_battery_sessions > 0 else 0

        return {
            'discharge_rate_per_10min': round(abs(discharge_rate_per_10min), 4),
            'charge_rate_per_10min': round(abs(charge_rate_per_10min), 4),
            'discharge_rate_per_hour': round(abs(discharge_rate_per_hour), 3),
            'charge_rate_per_hour': round(abs(charge_rate_per_hour), 3),
            'max_voltage': round(max_voltage, 2),
            'min_voltage': round(min_voltage, 2),
            'discharge_start_volt': round(discharge_start_volt, 2),
            'discharge_end_volt': round(discharge_end_volt, 2),
            'charge_start_volt': round(charge_start_volt, 2) if charge_start_volt else 0,
            'charge_end_volt': round(charge_end_volt, 2) if charge_end_volt else 0,
            'longest_discharge_duration': round(longest_session['duration_hours'], 2),
            'charge_duration': round(charge_duration_hours, 2),
            'time_to_depletion_hours': round(time_to_depletion_hours, 1),
            'discharge_efficiency': discharge_efficiency,
            'discharge_session_start': longest_session['start'],
            'discharge_session_end': longest_session['end'],
            'charge_start_time': charge_start_time,
            'charge_end_time': charge_end_time,
            'total_battery_sessions': total_battery_sessions,
            'avg_discharge_duration': round(avg_discharge_duration, 2),
            'battery_capacity_ah': battery_capacity_ah,
            'has_data': True,
            'analysis_period_days': days,
            'analysis_details': {
                'discharge_duration_minutes': round(discharge_duration_minutes, 2),
                'discharge_duration_hours': round(discharge_duration_hours, 2),
                'charge_duration_minutes': round(charge_duration_minutes, 2),
                'charge_duration_hours': round(charge_duration_hours, 2),
                'voltage_drop': round(discharge_start_volt - discharge_end_volt, 2),
                'voltage_gain': round(charge_end_volt - charge_start_volt, 2) if charge_end_volt else 0
            }
        }

    except Exception as e:
        import traceback
        traceback.print_exc()
        return {
            'discharge_rate_per_10min': 0,
            'charge_rate_per_10min': 0,
            'discharge_rate_per_hour': 0,
            'charge_rate_per_hour': 0,
            'max_voltage': 0,
            'min_voltage': 0,
            'longest_discharge_duration': 0,
            'charge_duration': 0,
            'time_to_depletion_hours': 0,
            'discharge_efficiency': 'N/A',
            'has_data': False,
            'error': str(e)
        }
def validate_charge_discharge_data(charge_discharge_rates):
    """
    Validate and correct unrealistic charge/discharge data before sending to template
    """
    if not charge_discharge_rates or not charge_discharge_rates.get('has_data'):
        return charge_discharge_rates
    
    # Cap unrealistic time-to-depletion values
    if 'time_to_depletion_hours' in charge_discharge_rates:
        time_to_depletion = charge_discharge_rates['time_to_depletion_hours']
        if time_to_depletion > 12:  # More than 12 hours is unrealistic for telecom
            # Recalculate using conservative estimate
            capacity_ah = charge_discharge_rates.get('battery_capacity_ah', 0)
            if capacity_ah > 0:
                # Typical load: 15% of capacity per hour
                estimated_time = capacity_ah / (capacity_ah * 0.15)
                charge_discharge_rates['time_to_depletion_hours'] = min(estimated_time * 0.8, 8)  # Cap at 8hrs
            else:
                charge_discharge_rates['time_to_depletion_hours'] = 4  # Default conservative estimate
    
    # Validate discharge rate
    discharge_rate_10min = charge_discharge_rates.get('discharge_rate_per_10min', 0)
    if discharge_rate_10min < 0.001 and discharge_rate_10min > 0:  # Unrealistically small
        charge_discharge_rates['discharge_rate_per_10min'] = 0.1  # Set to typical value
    
    return charge_discharge_rates
    


def get_state_for_filter(request):
    # --- Check session for user data ---
    user_data = request.session.get('user_data', [])
    if not user_data:
        return redirect('login')

    user_aid = request.session.get("user_id")   # ✅ Fetch AID
    user_role = request.session.get("role")     # role name
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    ctmids_list = request.session.get("ctmids_list")  # ✅ for Superadmin scoping

    # --- Build WHERE clause based on role ---
    where = ["m.ptye = 6"]
    params = []

    if user_role == "Superadmin":
        if ctmids_list:
            placeholders = ", ".join(["%s"] * len(ctmids_list))
            where.append(f"m.ctmid IN ({placeholders})")
            params.extend(ctmids_list)
    elif user_role == "NationalLevel":
        where.append("m.ctmid = %s")
        params.append(user_ctmid)
    else:
        where.append("m.ctmid = %s")
        params.append(user_ctmid)
        where.append("(%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))")
        params.append(user_aid)

    # --- SQL Query ---
    state_sql = f"""
        SELECT DISTINCT s.state_id, s.state_name
        FROM tpms_tracker_master AS m
        INNER JOIN tpms_state_master AS s ON m.state_id = s.state_id
        WHERE {" AND ".join(where)}
        ORDER BY s.state_name;
    """

    # --- Execute Query ---
    with connections['third_db'].cursor() as cursor:
        cursor.execute(state_sql, params)
        state_data = [{'state_id': r[0], 'state_name': r[1]} for r in cursor.fetchall()]

    return state_data        
@custom_login_required
@check_session
def battery_health_comprehensive_report(request):
    """Renders the battery health report page (data loaded via API)."""
    return render(request, "Battery_health/comprehensive_report.html", {})
        
        


def battery_health_analytics_api(request):  
    """
    API endpoint for battery health analytics dashboard widget
    Returns category counts based on assess_battery_health function
    FIXED: Now counts UNIQUE operators/tenants only
    """
    try:
        # ============================================================================
        # GET USER DATA AND ACCESS CONTROL
        # ============================================================================
        user_data = request.session.get('user_data')
        user_aid  = request.session.get('user_id')
        user_role = request.session.get('role')
        
        if not user_data:
            return JsonResponse({"status": "error", "message": "User not logged in"}, status=401)
        
        user_ctmid = user_data[5]  # Customer ID
        
        print(f"[battery_health_analytics_api] DEBUG: user_role={user_role}, ctmid={user_ctmid}, aid={user_aid}")

        # ============================================================================
        # COMPREHENSIVE FILTER PARAMETERS
        # ============================================================================
        filters = {
            'battery_type':      request.GET.get("battery_type", "all"),
            'health_category':   request.GET.get("health_category", "all"),
            'site_type':         request.GET.get("site_type", "all"),
            'min_age':           request.GET.get("min_age", None),
            'max_age':           request.GET.get("max_age", None),
            'state_id':          request.GET.get('state_id'),
            'district_id':       request.GET.get('district_id'),
            'cluster_id':        request.GET.get('cluster_id'),
            'site_id':           request.GET.get('site_id'),
            'site_name':         request.GET.get('site_name'),
            'global_id':         request.GET.get('global_id'),
            'imei':              request.GET.get('imei'),
            'operator_id':       request.GET.get('operator_id'),
            'customer_id':       request.GET.get('customer_id'),
            'tenant_id':         request.GET.get('tenant_id'),
            'dg_presence':       request.GET.get('dg_presence'),
            'parallel_config':   request.GET.get('parallel_config'),
            'site_category':     request.GET.get('site_category'),
            'site_sub_category': request.GET.get('site_sub_category'),
            'min_capacity':      request.GET.get('min_capacity'),
            'max_capacity':      request.GET.get('max_capacity'),
            'min_backup_hours':  request.GET.get('min_backup_hours'),
            'max_backup_hours':  request.GET.get('max_backup_hours'),
        }
        
        
        ctmids_param = request.GET.get('ctmids')
        ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()] if ctmids_param else None

        # ============================================================================
        # GET USER'S ACCESSIBLE IMEIs (third_db → tpms_tracker_master — UNCHANGED)
        # ============================================================================
        user_trackers = TpmsTrackerMaster.objects.using('third_db').filter(ptye=6)

        if user_role == "Superadmin":
            print("[battery_health_analytics_api] Superadmin - no user filters")
        elif user_role == "NationalLevel" and user_ctmid:
            user_trackers = user_trackers.filter(ctmid=user_ctmid)
            print(f"[battery_health_analytics_api] NationalLevel - filtering by ctmid={user_ctmid}")
        elif user_ctmid and user_aid:
            user_trackers = user_trackers.filter(ctmid=user_ctmid).filter(
                Q(aid_l1=user_aid) | Q(aid_l2=user_aid) | Q(aid_l3=user_aid) |
                Q(aid_l4=user_aid) | Q(aid_l5=user_aid)
            )
            print(f"[battery_health_analytics_api] {user_role} - filtering by ctmid={user_ctmid} AND aid={user_aid}")
        else:
            user_trackers = user_trackers.filter(pk__isnull=True)
            print(f"[battery_health_analytics_api] WARNING: Invalid user data")
            
            
        if ctmids_list:
            user_trackers = user_trackers.filter(ctmid__in=ctmids_list)
            print(f"[battery_health_analytics_api] Applying ctmids filter: {ctmids_list}")

        # Apply location filters on trackers
        if filters.get('state_id'):
            user_trackers = user_trackers.filter(state_id=filters['state_id'])
        if filters.get('district_id'):
            user_trackers = user_trackers.filter(dist_id=filters['district_id'])
        if filters.get('cluster_id'):
            user_trackers = user_trackers.filter(cluster_id=filters['cluster_id'])
        if filters.get('site_id'):
            user_trackers = user_trackers.filter(site_id=filters['site_id'])
        if filters.get('global_id'):
            user_trackers = user_trackers.filter(globel_id=filters['global_id'])

        accessible_imeis = list(user_trackers.values_list('gsm_imei_no', flat=True))

        # ── Empty IMEI early return ───────────────────────────────────────────
        if not accessible_imeis:
            return JsonResponse({
                'status': 'success',
                'total_sites': 0,
                'categories': {
                    'healthy':            {'count': 0, 'percentage': 0, 'color': '#28a745'},
                    'critically_replace': {'count': 0, 'percentage': 0, 'color': '#dc3545'},
                    'poor_replace':       {'count': 0, 'percentage': 0, 'color': '#fd7e14'},
                    'insufficient':       {'count': 0, 'percentage': 0, 'color': '#ffc107'},
                    'inefficient':        {'count': 0, 'percentage': 0, 'color': '#ff9800'},
                    'no_data':            {'count': 0, 'percentage': 0, 'color': '#6c757d'},
                }
            })

        # ============================================================================
        # FETCH SITE DATA (fifth_db → sn_master_inc_data, raw SQL)
        # ============================================================================
        fifth_cursor = connections['fifth_db'].cursor()
        imei_ph      = ','.join(['%s'] * len(accessible_imeis))

        where_clauses = [f"imei_number IN ({imei_ph})"]
        params        = list(accessible_imeis)

        if filters.get('imei'):
            where_clauses.append("imei_number = %s")
            params.append(filters['imei'])

        if filters.get('site_name'):
            where_clauses.append("site_name LIKE %s")
            params.append(f"%{filters['site_name']}%")

        where_sql = " AND ".join(where_clauses)

        fifth_cursor.execute(f"""
            SELECT
                imei_number, site_name, site_type,
                battery_type, parallel, number_of_battery_banks,
                battery_bank_capacity_in_ah, battery_bank_2_capacity_in_ah,
                battery_bank_3_capacity_in_ah, battery_bank_4_capacity_in_ah,
                total_ah, year, backup, dg_presence, voltage_v,
                operator_1_name, operator_2_name,
                operator_3_name, operator_4_name
            FROM sn_master_inc_data
            WHERE {where_sql}
        """, params)

        columns = [col[0] for col in fifth_cursor.description]
        sites   = [dict(zip(columns, row)) for row in fifth_cursor.fetchall()]
        fifth_cursor.close()

        # ============================================================================
        # HELPERS
        # ============================================================================
        def safe_float(value, default=0):
            try:
                if value is None or value == '' or str(value).upper() in ['NONE', 'N/A', 'NULL', '-']:
                    return default
                import re
                val_str = str(value).strip()
                match = re.search(r'(\d+\.?\d*)', val_str)
                if match:
                    return float(match.group(1))
                return default
            except (ValueError, TypeError):
                return default

        # ============================================================================
        # PROCESS EACH SITE
        # ============================================================================
        category_stats = {
            'healthy': 0, 'critically_replace': 0, 'poor_replace': 0,
            'insufficient': 0, 'inefficient': 0, 'no_data': 0
        }
        total_sites = 0

        for item in sites:
            # ── Unique tenant count ───────────────────────────────────────────
            operators = [
                item.get('operator_1_name', ''),
                item.get('operator_2_name', ''),
                item.get('operator_3_name', ''),
                item.get('operator_4_name', ''),
            ]
            valid_operators = [
                op.strip().upper()
                for op in operators
                if op and op.strip() and op.strip().upper() not in ['NONE', 'N/A', 'NULL', '-', '']
            ]
            tenant_count = len(set(valid_operators)) if valid_operators else 1

            # ── Total AH ─────────────────────────────────────────────────────
            calculated_total_ah = safe_float(item.get('total_ah', 0))
            if not calculated_total_ah or calculated_total_ah == 0:
                bank_capacities = [
                    safe_float(item.get('battery_bank_capacity_in_ah', 0)),
                    safe_float(item.get('battery_bank_2_capacity_in_ah', 0)),
                    safe_float(item.get('battery_bank_3_capacity_in_ah', 0)),
                    safe_float(item.get('battery_bank_4_capacity_in_ah', 0)),
                ]
                calculated_total_ah = sum(cap for cap in bank_capacities if cap > 0)

            # ── Battery age ───────────────────────────────────────────────────
            battery_age    = None
            year_installed = item.get('year', None)
            if year_installed:
                try:
                    import re
                    year_val = str(year_installed).strip().lower()
                    if year_val and year_val not in ['none', 'n/a', 'null', '', '-']:
                        month_match = re.search(r'(\d+)\s*month', year_val, re.IGNORECASE)
                        if month_match:
                            battery_age = round(int(month_match.group(1)) / 12.0, 1)
                        else:
                            year_match = re.search(r'(\d+)\s*(?:yr|year)', year_val, re.IGNORECASE)
                            if year_match:
                                battery_age = int(year_match.group(1))
                            elif year_val.isdigit():
                                year_int    = int(year_val)
                                battery_age = 2025 - year_int if 1900 <= year_int <= 2100 else year_int
                except Exception:
                    battery_age = None

            # ── Backup hours ──────────────────────────────────────────────────
            avg_backup_hours = None
            backup_str       = item.get('backup', '')
            if backup_str and str(backup_str).upper() not in ['NONE', 'N/A', 'NULL', '-', '0', '']:
                try:
                    import re
                    backup_clean = str(backup_str).lower().strip()
                    if ':' in backup_clean:
                        time_part = re.search(r'(\d+):(\d+)', backup_clean)
                        if time_part:
                            avg_backup_hours = int(time_part.group(1)) + int(time_part.group(2)) / 60.0
                    elif 'min' in backup_clean:
                        avg_backup_hours = safe_float(backup_clean) / 60.0
                    else:
                        num_match = re.search(r'(\d+\.?\d*)', backup_clean)
                        if num_match:
                            avg_backup_hours = float(num_match.group(1))
                except Exception:
                    avg_backup_hours = None

            # ── EB hours & DG ─────────────────────────────────────────────────
            imei          = item.get('imei_number', None)
            avg_eb_hours  = get_avg_eb_hours(imei, days=60) if imei else 0

            dg_presence_value = item.get('dg_presence', '')
            if dg_presence_value:
                dg_presence_value = str(dg_presence_value).strip().lower()

            # ── Build site_data dict ──────────────────────────────────────────
            site_data = {
                'battery_type':                  item.get('battery_type', ''),
                'parallel':                      item.get('parallel', 'N'),
                'number_of_battery_banks':       item.get('number_of_battery_banks', 0),
                'battery_bank_capacity_in_ah':   item.get('battery_bank_capacity_in_ah', 0),
                'battery_bank_2_capacity_in_ah': item.get('battery_bank_2_capacity_in_ah', 0),
                'battery_bank_3_capacity_in_ah': item.get('battery_bank_3_capacity_in_ah', 0),
                'battery_bank_4_capacity_in_ah': item.get('battery_bank_4_capacity_in_ah', 0),
                'calculated_total_ah':           calculated_total_ah,
                'total_ah':                      calculated_total_ah,
                'tenant_count':                  tenant_count,
                'site_type':                     item.get('site_type') or 'OD',
                'battery_age':                   battery_age,
                'year':                          year_installed,
                'avg_backup_hours':              avg_backup_hours,
                'backup':                        backup_str,
                'avg_eb_hours':                  avg_eb_hours,
                'dg_presence':                   dg_presence_value,
                'max_voltage':                   item.get('voltage_v', None),
            }

            # ── Backup verification ───────────────────────────────────────────
            if imei:
                battery_sessions_map = get_battery_sessions_data([imei])
                backup_verification  = verify_battery_backup(
                    backup_str,
                    battery_sessions_map.get(imei, [])
                )
                site_data['longest_session_hours'] = backup_verification.get('longest_session_hours', 0)

            # ── Assess & categorise ───────────────────────────────────────────
            assessment    = assess_battery_health(site_data)
            category_name = assessment['category']

            if category_name == 'Healthy & Sufficient Capacity':
                category_stats['healthy'] += 1
            elif category_name == 'Critically: To be Replaced':
                category_stats['critically_replace'] += 1
            elif category_name == 'Poor: To be Replaced':
                category_stats['poor_replace'] += 1
            elif category_name == 'Insufficient Capacity':
                category_stats['insufficient'] += 1
            elif category_name == 'Inefficient Operation':
                category_stats['inefficient'] += 1
            elif category_name == 'Insufficient Data':
                category_stats['no_data'] += 1
            else:
                print(f"Warning: Unexpected category '{category_name}' for site {item.get('site_name', 'Unknown')}")
                category_stats['no_data'] += 1

            total_sites += 1

        # ============================================================================
        # BUILD RESPONSE
        # ============================================================================
        def pct(count):
            return round(count / total_sites * 100, 1) if total_sites > 0 else 0

        return JsonResponse({
            'status':      'success',
            'total_sites': total_sites,
            'categories': {
                'healthy':            {'count': category_stats['healthy'],            'percentage': pct(category_stats['healthy']),            'color': '#28a745'},
                'critically_replace': {'count': category_stats['critically_replace'], 'percentage': pct(category_stats['critically_replace']), 'color': '#dc3545'},
                'poor_replace':       {'count': category_stats['poor_replace'],       'percentage': pct(category_stats['poor_replace']),       'color': '#fd7e14'},
                'insufficient':       {'count': category_stats['insufficient'],       'percentage': pct(category_stats['insufficient']),       'color': '#ffc107'},
                'inefficient':        {'count': category_stats['inefficient'],        'percentage': pct(category_stats['inefficient']),        'color': '#ff9800'},
                'no_data':            {'count': category_stats['no_data'],            'percentage': pct(category_stats['no_data']),            'color': '#6c757d'},
            }
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({'error': str(e)}, status=500)

def export_battery_health_to_excel(request, data_list, category_stats, export_category='all'):
    """
    Export battery health data to a beautifully formatted Excel file
    """
    try:
        # Create a workbook and get active worksheet
        wb = Workbook()
        ws = wb.active
        
        # Set title based on export category
        if export_category == 'all':
            ws.title = "Battery Health Report"
            report_title = "🔋 BATTERY HEALTH COMPREHENSIVE ASSESSMENT REPORT"
        elif export_category == 'healthy':
            ws.title = "Healthy Batteries"
            report_title = "🔋 HEALTHY & SUFFICIENT CAPACITY BATTERIES"
        elif export_category == 'critically-replace':
            ws.title = "Critical Batteries"
            report_title = "🔋 CRITICALLY: TO BE REPLACED BATTERIES"
        elif export_category == 'poor-replace':
            ws.title = "Poor Batteries"
            report_title = "🔋 POOR: TO BE REPLACED BATTERIES"
        elif export_category == 'replace':
            ws.title = "Replace Batteries"
            report_title = "🔋 TO BE REPLACED BATTERIES"
        elif export_category == 'insufficient':
            ws.title = "Insufficient Capacity"
            report_title = "🔋 INSUFFICIENT CAPACITY BATTERIES"
        elif export_category == 'inefficient':
            ws.title = "Inefficient Batteries"
            report_title = "🔋 INEFFICIENT OPERATION BATTERIES"
        elif export_category == 'no-data':
            ws.title = "Insufficient Data"
            report_title = "🔋 INSUFFICIENT DATA BATTERIES"
        else:
            ws.title = "Battery Health Report"
            report_title = "🔋 BATTERY HEALTH COMPREHENSIVE ASSESSMENT REPORT"
        
        # Define styles
        header_font = Font(name='Calibri', size=12, bold=True, color='FFFFFF')
        header_fill = PatternFill(start_color='44546A', end_color='44546A', fill_type='solid')
        subheader_font = Font(name='Calibri', size=11, bold=True, color='44546A')
        subheader_fill = PatternFill(start_color='E7E6E6', end_color='E7E6E6', fill_type='solid')
        normal_font = Font(name='Calibri', size=10)
        center_alignment = Alignment(horizontal='center', vertical='center')
        left_alignment = Alignment(horizontal='left', vertical='center')
        right_alignment = Alignment(horizontal='right', vertical='center')
        
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Correct status colors
        status_colors = {
            'Healthy & Sufficient Capacity': '28a745',
            'Critically: To be Replaced': 'dc3545',
            'Poor: To be Replaced': 'fd7e14',  # Now includes old "To Be Replaced"
            'Insufficient Capacity': 'ffc107',
            'Inefficient Operation': 'ff9800',
            'Insufficient Data': '6c757d'
        }
        
        # ====================================================================
        # SECTION 1: REPORT HEADER
        # ====================================================================
        ws.merge_cells('A1:P1')
        header_cell = ws['A1']
        header_cell.value = report_title
        header_cell.font = Font(name='Calibri', size=16, bold=True, color='44546A')
        header_cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # ====================================================================
        # SECTION 2: SUMMARY STATISTICS
        # ====================================================================
        ws['A3'] = "SUMMARY STATISTICS"
        ws['A3'].font = Font(name='Calibri', size=12, bold=True, color='44546A')
        
        # Summary headers
        summary_headers = ['Category', 'Count', 'Percentage']
        for col, header in enumerate(summary_headers, 1):
            cell = ws.cell(row=4, column=col)
            cell.value = header
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_alignment
            cell.border = thin_border
            ws.column_dimensions[get_column_letter(col)].width = 22
        
        # Categories data
        categories_data = [
            ('Healthy & Sufficient Capacity', category_stats.get('healthy', 0)),
            ('Critically: To be Replaced', category_stats.get('critically_replace', 0)),
            ('Poor: To be Replaced', category_stats.get('poor_replace', 0)),  # Combined
            ('Insufficient Capacity', category_stats.get('insufficient', 0)),
            ('Inefficient Operation', category_stats.get('inefficient', 0)),
            ('Insufficient Data', category_stats.get('no_data', 0))
        ]
        
        total_sites = sum(category_stats.values())
        
        for i, (category, count) in enumerate(categories_data, 5):
            # Category
            cell = ws.cell(row=i, column=1)
            cell.value = category
            cell.font = normal_font
            cell.alignment = left_alignment
            cell.border = thin_border
            
            # Count
            cell = ws.cell(row=i, column=2)
            cell.value = count
            cell.font = Font(name='Calibri', size=10, bold=True)
            cell.alignment = center_alignment
            cell.border = thin_border
            
            # Percentage
            cell = ws.cell(row=i, column=3)
            percentage = (count / total_sites * 100) if total_sites > 0 else 0
            cell.value = f"{percentage:.1f}%"
            cell.font = normal_font
            cell.alignment = center_alignment
            cell.border = thin_border
            
            # Add color to category cell
            if category in status_colors:
                ws.cell(row=i, column=1).fill = PatternFill(
                    start_color=status_colors[category],
                    end_color=status_colors[category],
                    fill_type='solid'
                )
                ws.cell(row=i, column=1).font = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
        
        # Total row
        total_row = 5 + len(categories_data)
        ws.cell(row=total_row, column=1).value = "TOTAL SITES"
        ws.cell(row=total_row, column=1).font = Font(name='Calibri', size=10, bold=True)
        ws.cell(row=total_row, column=1).alignment = right_alignment
        
        ws.cell(row=total_row, column=2).value = total_sites
        ws.cell(row=total_row, column=2).font = Font(name='Calibri', size=10, bold=True)
        ws.cell(row=total_row, column=2).alignment = center_alignment
        
        ws.cell(row=total_row, column=3).value = "100%"
        ws.cell(row=total_row, column=3).font = Font(name='Calibri', size=10, bold=True)
        ws.cell(row=total_row, column=3).alignment = center_alignment
        
        # Apply borders to total row
        for col in range(1, 4):
            ws.cell(row=total_row, column=col).border = thin_border
        
        # ====================================================================
        # SECTION 3: DETAILED SITE DATA
        # ====================================================================
        start_row = total_row + 3
        
        # Section header
        ws.merge_cells(f'A{start_row}:P{start_row}')
        ws.cell(row=start_row, column=1).value = f"DETAILED SITE DATA ({len(data_list)} sites)"
        ws.cell(row=start_row, column=1).font = Font(name='Calibri', size=12, bold=True, color='44546A')
        ws.cell(row=start_row, column=1).alignment = Alignment(horizontal='center', vertical='center')
        
        start_row += 2
        
        # Define column headers with widths
        headers = [
            ('Site Name', 25),
            ('Site ID', 15),
            ('Battery Type', 15),
            ('Site Type', 12),
            ('Tenants', 8),
            ('DG', 6),
            ('Health Status', 25),
            ('Battery Age', 12),
            ('Installed AH', 12),
            ('Required AH', 12),
            ('Coverage %', 10),
            ('Req Backup (hrs)', 12),
            ('Longest Backup (hrs)', 12),
            ('Avg EB (hrs/day)', 12),
            ('Discharge Rate', 15),
            ('Charge Rate', 15)
        ]
        
        # Write headers
        for col, (header, width) in enumerate(headers, 1):
            cell = ws.cell(row=start_row, column=col)
            cell.value = header
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_alignment
            cell.border = thin_border
            ws.column_dimensions[get_column_letter(col)].width = width
        
        # Write data rows
        current_row = start_row + 1
        
        for site in data_list:
            assessment = site.get('assessment', {})
            capacity_analysis = assessment.get('capacity_analysis', {})
            backup_analysis = assessment.get('backup_analysis', {})
            charge_rates = site.get('charge_discharge_rates', {})
            
            # Get data from site
            site_name = site.get('site_name', '')
            site_id = site.get('site_global_id', '')
            battery_type = site.get('battery_type', '')
            site_type = site.get('site_type', '')
            tenants = site.get('tenant_count', 0)
            has_dg = 'Yes' if site.get('has_dg', False) else 'No'
            health_status = assessment.get('category', '')
            
            # Battery age
            battery_age = site.get('battery_age', 'N/A')
            if battery_age and isinstance(battery_age, (int, float)):
                battery_age_display = f"{battery_age} yrs"
            else:
                battery_age_display = site.get('year_display', 'N/A')
            
            # Capacity data
            installed_ah = site.get('total_ah', 0)
            required_ah = capacity_analysis.get('required_ah', 0)
            
            # Coverage percentage
            if required_ah > 0:
                coverage_pct = (installed_ah / required_ah * 100)
                coverage_display = f"{coverage_pct:.0f}%"
            else:
                coverage_display = "N/A"
            
            # Backup data
            required_backup = backup_analysis.get('required_backup_hours', 0)
            longest_backup = site.get('longest_session_hours', 0)
            avg_eb = site.get('avg_eb_hours', 0)
            
            # Charge/discharge rates
            discharge_rate = charge_rates.get('discharge_rate_per_10min', 0)
            charge_rate = charge_rates.get('charge_rate_per_hour', 0)
            
            # Prepare row data
            row_data = [
                site_name,
                site_id,
                battery_type,
                site_type,
                tenants,
                has_dg,
                health_status,
                battery_age_display,
                installed_ah,
                required_ah,
                coverage_display,
                required_backup,
                longest_backup,
                avg_eb,
                discharge_rate,
                charge_rate
            ]
            
            # Write row
            for col, value in enumerate(row_data, 1):
                cell = ws.cell(row=current_row, column=col)
                cell.value = value
                cell.font = normal_font
                cell.alignment = center_alignment
                cell.border = thin_border
                
                # Apply color to health status (column 7)
                if col == 7 and health_status in status_colors:
                    cell.fill = PatternFill(
                        start_color=status_colors[health_status],
                        end_color=status_colors[health_status],
                        fill_type='solid'
                    )
                    cell.font = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
                
                # Format numbers
                if col in [9, 10]:  # AH values
                    if isinstance(value, (int, float)):
                        cell.number_format = '#,##0'
                elif col == 11 and isinstance(value, str) and '%' in value:  # Percentage
                    try:
                        num_value = float(value.replace('%', ''))
                        cell.value = num_value / 100 if num_value > 1 else num_value
                        cell.number_format = '0%'
                    except:
                        pass
                elif col in [12, 13, 14, 15, 16]:  # Hours and rates
                    if isinstance(value, (int, float)):
                        if col in [12, 13, 14]:  # Hours
                            cell.number_format = '0.0'
                        else:  # Rates
                            cell.number_format = '0.0000'
            
            current_row += 1
        
        # ====================================================================
        # SECTION 4: FOOTER WITH TIMESTAMP
        # ====================================================================
        footer_row = current_row + 2
        
        # Final footer with timestamp
        ws.merge_cells(f'A{footer_row}:P{footer_row}')
        footer_cell = ws.cell(row=footer_row, column=1)
        
        if export_category == 'all':
            footer_text = f"Report Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | Total Sites Analyzed: {total_sites}"
        else:
            footer_text = f"Report Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | Filtered Category: {export_category.replace('-', ' ').title()} | Sites: {len(data_list)}"
        
        footer_cell.value = footer_text
        footer_cell.font = Font(name='Calibri', size=9, italic=True, color='808080')
        footer_cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # ====================================================================
        # CREATE RESPONSE
        # ====================================================================
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        # Create response
        response = HttpResponse(
            output.read(),
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
        if export_category == 'all':
            filename = f"Battery_Health_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        else:
            category_name = export_category.replace('-', '_')
            filename = f"Battery_Health_{category_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        
        return response
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        return HttpResponse(f"Error generating Excel: {str(e)}", status=500)        
        
        

import io
import re
from datetime import datetime

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from django.http import HttpResponse
from django.db.models import Q
from django.db import connections


def battery_health_analytics_export_excel(request):
    """
    Excel export for battery health analytics.
    Exports one sheet: summary block at top, then detail rows below.
    """
    try:
        # ── Auth ──────────────────────────────────────────────────────────────
        user_data = request.session.get('user_data')
        user_aid  = request.session.get('user_id')
        user_role = request.session.get('role')
        if not user_data:
            return HttpResponse("User not logged in", status=401)
        user_ctmid = user_data[5]

        # ── Filters ───────────────────────────────────────────────────────────
        filters = {
            'battery_type':      request.GET.get("battery_type", "all"),
            'health_category':   request.GET.get("health_category", "all"),
            'site_type':         request.GET.get("site_type", "all"),
            'min_age':           request.GET.get("min_age", None),
            'max_age':           request.GET.get("max_age", None),
            'state_id':          request.GET.get('state_id'),
            'district_id':       request.GET.get('district_id'),
            'cluster_id':        request.GET.get('cluster_id'),
            'site_id':           request.GET.get('site_id'),
            'site_name':         request.GET.get('site_name'),
            'global_id':         request.GET.get('global_id'),
            'imei':              request.GET.get('imei'),
            'operator_id':       request.GET.get('operator_id'),
            'customer_id':       request.GET.get('customer_id'),
            'tenant_id':         request.GET.get('tenant_id'),
            'dg_presence':       request.GET.get('dg_presence'),
            'parallel_config':   request.GET.get('parallel_config'),
            'site_category':     request.GET.get('site_category'),
            'site_sub_category': request.GET.get('site_sub_category'),
            'min_capacity':      request.GET.get('min_capacity'),
            'max_capacity':      request.GET.get('max_capacity'),
            'min_backup_hours':  request.GET.get('min_backup_hours'),
            'max_backup_hours':  request.GET.get('max_backup_hours'),
        }

        export_category     = request.GET.get('export_category', 'all')
        export_battery_type = filters.get('battery_type', 'all')
        
        ctmids_param = request.GET.get('ctmids')
        ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()] if ctmids_param else None

        CATEGORY_MAP = {
            'healthy':            'Healthy & Sufficient Capacity',
            'critically-replace': 'Critically: To be Replaced',
            'poor-replace':       'Poor: To be Replaced',
            'insufficient':       'Insufficient Capacity',
            'inefficient':        'Inefficient Operation',
            'no-data':            'Insufficient Data',
        }

        CATEGORY_COLOR = {
            'Healthy & Sufficient Capacity': '28a745',
            'Critically: To be Replaced':    'dc3545',
            'Poor: To be Replaced':          'fd7e14',
            'Insufficient Capacity':         'ffc107',
            'Inefficient Operation':         'ff9800',
            'Insufficient Data':             '6c757d',
        }

        # ── Accessible IMEIs ──────────────────────────────────────────────────
        user_trackers = TpmsTrackerMaster.objects.using('third_db').filter(ptye=6)
        if user_role == "Superadmin":
            pass
        elif user_role == "NationalLevel" and user_ctmid:
            user_trackers = user_trackers.filter(ctmid=user_ctmid)
        elif user_ctmid and user_aid:
            user_trackers = user_trackers.filter(ctmid=user_ctmid).filter(
                Q(aid_l1=user_aid) | Q(aid_l2=user_aid) | Q(aid_l3=user_aid) |
                Q(aid_l4=user_aid) | Q(aid_l5=user_aid)
            )
        else:
            user_trackers = user_trackers.filter(pk__isnull=True)
            
            
        
        if ctmids_list:
            user_trackers = user_trackers.filter(ctmid__in=ctmids_list)
        

        if filters.get('state_id'):
            user_trackers = user_trackers.filter(state_id=filters['state_id'])
        if filters.get('district_id'):
            user_trackers = user_trackers.filter(dist_id=filters['district_id'])
        if filters.get('cluster_id'):
            user_trackers = user_trackers.filter(cluster_id=filters['cluster_id'])
        if filters.get('site_id'):
            user_trackers = user_trackers.filter(site_id=filters['site_id'])
        if filters.get('global_id'):
            user_trackers = user_trackers.filter(globel_id=filters['global_id'])

        accessible_imeis = list(user_trackers.values_list('gsm_imei_no', flat=True))
        if not accessible_imeis:
            return HttpResponse("No data available for export.", status=200)

        # ── Fetch site data ───────────────────────────────────────────────────
        fifth_cursor = connections['fifth_db'].cursor()
        imei_ph      = ','.join(['%s'] * len(accessible_imeis))
        where_clauses = [f"imei_number IN ({imei_ph})"]
        params        = list(accessible_imeis)

        if filters.get('imei'):
            where_clauses.append("imei_number = %s")
            params.append(filters['imei'])
        if filters.get('site_name'):
            where_clauses.append("site_name LIKE %s")
            params.append(f"%{filters['site_name']}%")

        where_sql = " AND ".join(where_clauses)
        fifth_cursor.execute(f"""
            SELECT
                imei_number, site_name, site_type,
                battery_type, parallel, number_of_battery_banks,
                battery_bank_capacity_in_ah, battery_bank_2_capacity_in_ah,
                battery_bank_3_capacity_in_ah, battery_bank_4_capacity_in_ah,
                total_ah, year, backup, dg_presence, voltage_v,
                operator_1_name, operator_2_name,
                operator_3_name, operator_4_name
            FROM sn_master_inc_data
            WHERE {where_sql}
        """, params)
        columns = [col[0] for col in fifth_cursor.description]
        sites   = [dict(zip(columns, row)) for row in fifth_cursor.fetchall()]
        fifth_cursor.close()

        # ── Apply battery type filter ─────────────────────────────────────────
        if export_battery_type and export_battery_type != 'all':
            def bt_match(item):
                bt = (item.get('battery_type') or '').lower()
                if export_battery_type == 'vrla':    return 'vrla' in bt
                if export_battery_type == 'lithium': return 'lithium' in bt or 'li' in bt
                return True
            sites = [item for item in sites if bt_match(item)]

        # ── Helpers ───────────────────────────────────────────────────────────
        def safe_float(value, default=0):
            try:
                if value is None or value == '' or str(value).upper() in ['NONE', 'N/A', 'NULL', '-']:
                    return default
                val_str = str(value).strip()
                match   = re.search(r'(\d+\.?\d*)', val_str)
                return float(match.group(1)) if match else default
            except (ValueError, TypeError):
                return default

        # ── Phase 1: assess all sites, collect rows ───────────────────────────
        category_counts = {k: 0 for k in CATEGORY_COLOR}
        all_rows = []

        for item in sites:
            operators_raw   = [item.get(f'operator_{i}_name', '') for i in range(1, 5)]
            valid_operators = [
                op.strip().upper() for op in operators_raw
                if op and op.strip() and op.strip().upper() not in ['NONE', 'N/A', 'NULL', '-', '']
            ]
            tenant_count = len(set(valid_operators)) if valid_operators else 1

            calculated_total_ah = safe_float(item.get('total_ah', 0))
            if not calculated_total_ah:
                bank_caps = [safe_float(item.get(f'battery_bank{"" if i==1 else f"_{i}"}_capacity_in_ah', 0)) for i in range(1, 5)]
                calculated_total_ah = sum(c for c in bank_caps if c > 0)

            battery_age    = None
            year_installed = item.get('year', None)
            if year_installed:
                try:
                    year_val = str(year_installed).strip().lower()
                    if year_val and year_val not in ['none', 'n/a', 'null', '', '-']:
                        month_match = re.search(r'(\d+)\s*month', year_val, re.IGNORECASE)
                        if month_match:
                            battery_age = round(int(month_match.group(1)) / 12.0, 1)
                        else:
                            year_match = re.search(r'(\d+)\s*(?:yr|year)', year_val, re.IGNORECASE)
                            if year_match:
                                battery_age = int(year_match.group(1))
                            elif year_val.isdigit():
                                year_int    = int(year_val)
                                battery_age = 2025 - year_int if 1900 <= year_int <= 2100 else year_int
                except Exception:
                    battery_age = None

            avg_backup_hours = None
            backup_str       = item.get('backup', '')
            if backup_str and str(backup_str).upper() not in ['NONE', 'N/A', 'NULL', '-', '0', '']:
                try:
                    backup_clean = str(backup_str).lower().strip()
                    if ':' in backup_clean:
                        tp = re.search(r'(\d+):(\d+)', backup_clean)
                        if tp:
                            avg_backup_hours = int(tp.group(1)) + int(tp.group(2)) / 60.0
                    elif 'min' in backup_clean:
                        avg_backup_hours = safe_float(backup_clean) / 60.0
                    else:
                        nm = re.search(r'(\d+\.?\d*)', backup_clean)
                        if nm:
                            avg_backup_hours = float(nm.group(1))
                except Exception:
                    avg_backup_hours = None

            imei              = item.get('imei_number', None)
            avg_eb_hours      = get_avg_eb_hours(imei, days=60) if imei else 0
            dg_presence_value = str(item.get('dg_presence', '') or '').strip().lower()

            site_data = {
                'battery_type':                  item.get('battery_type', ''),
                'parallel':                      item.get('parallel', 'N'),
                'number_of_battery_banks':       item.get('number_of_battery_banks', 0),
                'battery_bank_capacity_in_ah':   item.get('battery_bank_capacity_in_ah', 0),
                'battery_bank_2_capacity_in_ah': item.get('battery_bank_2_capacity_in_ah', 0),
                'battery_bank_3_capacity_in_ah': item.get('battery_bank_3_capacity_in_ah', 0),
                'battery_bank_4_capacity_in_ah': item.get('battery_bank_4_capacity_in_ah', 0),
                'calculated_total_ah':           calculated_total_ah,
                'total_ah':                      calculated_total_ah,
                'tenant_count':                  tenant_count,
                'site_type':                     item.get('site_type') or 'OD',
                'battery_age':                   battery_age,
                'year':                          year_installed,
                'avg_backup_hours':              avg_backup_hours,
                'backup':                        backup_str,
                'avg_eb_hours':                  avg_eb_hours,
                'dg_presence':                   dg_presence_value,
                'max_voltage':                   item.get('voltage_v', None),
            }

            if imei:
                battery_sessions_map = get_battery_sessions_data([imei])
                backup_verification  = verify_battery_backup(backup_str, battery_sessions_map.get(imei, []))
                site_data['longest_session_hours'] = backup_verification.get('longest_session_hours', 0)

            assessment    = assess_battery_health(site_data)
            category_name = assessment.get('category', 'Insufficient Data')
            category_counts[category_name] = category_counts.get(category_name, 0) + 1

            row_values = [
                item.get('imei_number', ''),
                item.get('site_name', ''),
                item.get('site_type', ''),
                item.get('battery_type', ''),
                item.get('parallel', ''),
                item.get('number_of_battery_banks', ''),
                safe_float(item.get('battery_bank_capacity_in_ah', 0)) or '',
                safe_float(item.get('battery_bank_2_capacity_in_ah', 0)) or '',
                safe_float(item.get('battery_bank_3_capacity_in_ah', 0)) or '',
                safe_float(item.get('battery_bank_4_capacity_in_ah', 0)) or '',
                calculated_total_ah or '',
                battery_age if battery_age is not None else '',
                round(avg_backup_hours, 2) if avg_backup_hours is not None else '',
                round(avg_eb_hours, 2) if avg_eb_hours else '',
                dg_presence_value or '',
                tenant_count,
                item.get('operator_1_name', ''),
                item.get('operator_2_name', ''),
                item.get('operator_3_name', ''),
                item.get('operator_4_name', ''),
                category_name,
            ]
            all_rows.append((category_name, row_values))

        # ── Phase 2: apply category filter ───────────────────────────────────
        if export_category != 'all':
            target_category = CATEGORY_MAP.get(export_category)
            all_rows = [(cat, vals) for cat, vals in all_rows if cat == target_category]

        # ── Build workbook (single sheet) ─────────────────────────────────────
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Battery Health Analytics"

        # ── Style definitions ─────────────────────────────────────────────────
        thin_side    = Side(style='thin', color='D0D0D0')
        thin_border  = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
        center_align = Alignment(horizontal='center', vertical='center')
        cell_align   = Alignment(horizontal='left',   vertical='center')

        # ── Summary block: Title ──────────────────────────────────────────────
        TOTAL_COLS = 21  # must match len(HEADERS) below

        ws.merge_cells(f'A1:{get_column_letter(TOTAL_COLS)}1')
        title_cell           = ws['A1']
        title_cell.value     = "Battery Health Analytics — Export Summary"
        title_cell.font      = Font(name='Arial', bold=True, size=14, color='1F4E79')
        title_cell.alignment = center_align
        ws.row_dimensions[1].height = 28

        ws.merge_cells(f'A2:{get_column_letter(TOTAL_COLS)}2')
        ws['A2'].value     = f"Generated: {datetime.now().strftime('%d %b %Y  %H:%M')}"
        ws['A2'].font      = Font(name='Arial', size=9, color='888888')
        ws['A2'].alignment = center_align

        # Filter info
        filter_label = []
        if export_battery_type != 'all':
            filter_label.append(f"Battery Type: {export_battery_type.upper()}")
        if export_category != 'all':
            filter_label.append(f"Category: {CATEGORY_MAP.get(export_category, export_category)}")
        ws.merge_cells(f'A3:{get_column_letter(TOTAL_COLS)}3')
        ws['A3'].value     = "Filters: " + (" | ".join(filter_label) if filter_label else "None")
        ws['A3'].font      = Font(name='Arial', size=9, color='555555', italic=True)
        ws['A3'].alignment = center_align
        ws.row_dimensions[3].height = 16

        ws.row_dimensions[4].height = 6  # spacer row

        # ── Summary block: category table (rows 5–11) ─────────────────────────
        summary_header_row = 5
        sub_font = Font(name='Arial', bold=True, size=10, color='FFFFFF')
        for col, label in zip([1, 2, 3], ['Health Category', 'Count', 'Percentage']):
            c           = ws.cell(row=summary_header_row, column=col, value=label)
            c.font      = sub_font
            c.fill      = PatternFill('solid', start_color='1F4E79')
            c.alignment = center_align
            c.border    = thin_border
        ws.row_dimensions[summary_header_row].height = 20

        summary_rows = [
            ('Healthy & Sufficient Capacity', '28a745'),
            ('Critically: To be Replaced',    'dc3545'),
            ('Poor: To be Replaced',          'fd7e14'),
            ('Insufficient Capacity',         'ffc107'),
            ('Inefficient Operation',         'ff9800'),
            ('Insufficient Data',             '6c757d'),
        ]
        for s_idx, (cat, hex_col) in enumerate(summary_rows, start=summary_header_row + 1):
            count = category_counts.get(cat, 0)
            pct   = round(count / len(sites) * 100, 1) if sites else 0
            ca = ws.cell(row=s_idx, column=1, value=cat)
            cb = ws.cell(row=s_idx, column=2, value=count)
            cc = ws.cell(row=s_idx, column=3, value=f"{pct}%")
            for cell in (ca, cb, cc):
                cell.border    = thin_border
                cell.font      = Font(name='Arial', size=10, bold=(cell == ca),
                                      color='FFFFFF' if hex_col not in ('ffc107', 'ff9800') else '000000')
                cell.fill      = PatternFill('solid', start_color=hex_col)
                cell.alignment = Alignment(
                    horizontal='left' if cell == ca else 'center',
                    vertical='center'
                )
            ws.row_dimensions[s_idx].height = 20

        # Total row
        total_sites = len(all_rows)
        total_row   = summary_header_row + len(summary_rows) + 1
        for col_idx, val in enumerate([f"EXPORTED SITES: {total_sites}", total_sites, "—"], start=1):
            c           = ws.cell(row=total_row, column=col_idx, value=val)
            c.font      = Font(name='Arial', bold=True, size=10)
            c.fill      = PatternFill('solid', start_color='D9E1F2')
            c.border    = thin_border
            c.alignment = center_align
        ws.row_dimensions[total_row].height = 20

        # ── Spacer between summary and detail table ───────────────────────────
        spacer_row = total_row + 1
        ws.row_dimensions[spacer_row].height = 8

        # ── Detail table headers ──────────────────────────────────────────────
        HEADERS = [
            "IMEI Number", "Site Name", "Site Type", "Battery Type",
            "Parallel Config", "No. of Banks",
            "Bank 1 AH", "Bank 2 AH", "Bank 3 AH", "Bank 4 AH",
            "Total AH", "Battery Age (Yrs)", "Backup (hrs)",
            "Avg EB Hours (60d)", "DG Presence", "Tenant Count",
            "Operator 1", "Operator 2", "Operator 3", "Operator 4",
            "Health Category",
        ]
        COL_WIDTHS = [18, 28, 14, 18, 16, 12, 10, 10, 10, 10, 10, 16, 12, 18, 14, 13, 20, 20, 20, 20, 28]

        detail_header_row = spacer_row + 1
        ws.row_dimensions[detail_header_row].height = 36
        for col_idx, (header, width) in enumerate(zip(HEADERS, COL_WIDTHS), start=1):
            cell           = ws.cell(row=detail_header_row, column=col_idx, value=header)
            cell.font      = Font(name='Arial', bold=True, color='FFFFFF', size=10)
            cell.fill      = PatternFill('solid', start_color='1F4E79')
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border    = thin_border
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        # ── Detail rows ───────────────────────────────────────────────────────
        for row_offset, (category_name, row_values) in enumerate(all_rows):
            row_idx = detail_header_row + 1 + row_offset
            is_odd  = (row_offset % 2 == 0)
            row_bg  = 'F2F7FF' if is_odd else 'FFFFFF'
            for col_idx, value in enumerate(row_values, start=1):
                cell           = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.border    = thin_border
                cell.font      = Font(name='Arial', size=9)
                cell.alignment = center_align if col_idx in (1, 6, 12, 13, 14, 16) else cell_align
                if col_idx == len(HEADERS):
                    hex_color      = CATEGORY_COLOR.get(category_name, '6c757d')
                    cell.fill      = PatternFill('solid', start_color=hex_color)
                    cell.font      = Font(name='Arial', size=9, bold=True,
                                         color='FFFFFF' if hex_color not in ('ffc107', 'ff9800') else '000000')
                    cell.alignment = center_align
                else:
                    cell.fill = PatternFill('solid', start_color=row_bg)
            ws.row_dimensions[row_idx].height = 16

        # Auto-filter on detail table only
        last_data_row = detail_header_row + len(all_rows)
        ws.auto_filter.ref = (
            f"A{detail_header_row}:{get_column_letter(len(HEADERS))}{last_data_row}"
        )

        # Freeze panes below the detail header so summary stays visible on scroll
        ws.freeze_panes = f'A{detail_header_row + 1}'

        # ── HTTP response ─────────────────────────────────────────────────────
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename  = f"battery_health_{export_category}_{timestamp}.xlsx"

        buffer = io.BytesIO()
        wb.save(buffer)
        buffer.seek(0)

        response = HttpResponse(
            buffer.getvalue(),
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response

    except Exception as e:
        import traceback
        traceback.print_exc()
        return HttpResponse(f"Export failed: {str(e)}", status=500)
import json
from django.http import JsonResponse
from django.db import connections
from django.db.models import Q
from .models import RmsSiteIncData, TpmsTrackerMaster
from datetime import datetime, timedelta


import re

def safe_float(value, default=0):
    try:
        if value is None or value == '' or str(value).upper() in ['NONE', 'N/A', 'NULL', '-']:
            return default
        val_str = str(value).strip()
        match = re.search(r'(\d+\.?\d*)', val_str)
        return float(match.group(1)) if match else default
    except (ValueError, TypeError):
        return default


def get_latest_idc_sum(imei):
    """Fetch the latest sn_event row for this imei and return sum of idc1..idc4."""
    if not imei:
        return None
    try:
        cursor = connections['fifth_db'].cursor()
        cursor.execute("""
            SELECT idc1, idc2, idc3, idc4, created_dt
            FROM sn_event
            WHERE imei = %s
            ORDER BY created_dt DESC
            LIMIT 1
        """, [imei])
        row = cursor.fetchone()
        cursor.close()
        if not row:
            return None
        idc1, idc2, idc3, idc4, created_dt = row
        idc_sum = safe_float(idc1) + safe_float(idc2) + safe_float(idc3) + safe_float(idc4)
        return {
            'idc1': safe_float(idc1),
            'idc2': safe_float(idc2),
            'idc3': safe_float(idc3),
            'idc4': safe_float(idc4),
            'idc_sum': idc_sum,
            'last_updated': created_dt,
        }
    except Exception as e:
        print(f"get_latest_idc_sum error for imei {imei}: {e}")
        return None



def battery_health_report_api(request):
    """JSON API for battery health comprehensive report."""
    try:
        # ============================================================================
        # GET USER DATA AND ACCESS CONTROL
        # ============================================================================
        user_data = request.session.get('user_data')
        user_aid  = request.session.get('user_id')
        user_role = request.session.get('role')
        if not user_data:
            return JsonResponse({"status": "error", "message": "User not logged in"}, status=401)
        user_ctmid = user_data[5]

        # ============================================================================
        # COMPREHENSIVE FILTER PARAMETERS
        # ============================================================================
        filters = {
            'battery_type':      request.GET.get("battery_type", "all"),
            'health_category':   request.GET.get("health_category", "all"),
            'site_type':         request.GET.get("site_type", "all"),
            'min_age':           request.GET.get("min_age", None),
            'max_age':           request.GET.get("max_age", None),
            'state_id':          request.GET.get('state_id'),
            'district_id':       request.GET.get('district_id'),
            'cluster_id':        request.GET.get('cluster_id'),
            'site_id':           request.GET.get('site_id'),
            'site_name':         request.GET.get('site_name'),
            'global_id':         request.GET.get('global_id'),
            'imei':              request.GET.get('imei'),
            'operator_id':       request.GET.get('operator_id'),
            'customer_id':       request.GET.get('customer_id'),
            'tenant_id':         request.GET.get('tenant_id'),
            'dg_presence':       request.GET.get('dg_presence'),
            'parallel_config':   request.GET.get('parallel_config'),
            'site_category':     request.GET.get('site_category'),
            'site_sub_category': request.GET.get('site_sub_category'),
            'min_capacity':      request.GET.get('min_capacity'),
            'max_capacity':      request.GET.get('max_capacity'),
            'min_backup_hours':  request.GET.get('min_backup_hours'),
            'max_backup_hours':  request.GET.get('max_backup_hours'),
        }
        
        
        ctmids_param = request.GET.get('ctmids')
        ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()] if ctmids_param else None

        # ============================================================================
        # GET USER'S ACCESSIBLE IMEIs (third_db → tpms_tracker_master — UNCHANGED)
        # ============================================================================
        user_trackers = TpmsTrackerMaster.objects.using('third_db').filter(ptye=6)

        if user_role == "Superadmin":
            pass
        elif user_role == "NationalLevel" and user_ctmid:
            user_trackers = user_trackers.filter(ctmid=user_ctmid)
        elif user_ctmid and user_aid:
            user_trackers = user_trackers.filter(ctmid=user_ctmid).filter(
                Q(aid_l1=user_aid) | Q(aid_l2=user_aid) | Q(aid_l3=user_aid) |
                Q(aid_l4=user_aid) | Q(aid_l5=user_aid)
            )
        else:
            user_trackers = user_trackers.filter(pk__isnull=True)
            
            
        if ctmids_list:
            user_trackers = user_trackers.filter(ctmid__in=ctmids_list)
        
        

        # Apply location filters on trackers
        if filters.get('state_id'):
            user_trackers = user_trackers.filter(state_id=filters['state_id'])
        if filters.get('district_id'):
            user_trackers = user_trackers.filter(dist_id=filters['district_id'])
        if filters.get('cluster_id'):
            user_trackers = user_trackers.filter(cluster_id=filters['cluster_id'])
        if filters.get('site_id'):
            user_trackers = user_trackers.filter(site_id=filters['site_id'])
        if filters.get('global_id'):
            user_trackers = user_trackers.filter(globel_id=filters['global_id'])

        accessible_imeis = list(user_trackers.values_list('gsm_imei_no', flat=True))

        if not accessible_imeis:
            return JsonResponse({
                'sites': [],
                'stats': {
                    'healthy': 0, 'critically_replace': 0, 'poor_replace': 0,
                    'insufficient': 0, 'inefficient': 0, 'no_data': 0
                }
            })

        # ============================================================================
        # FETCH SITE DATA (fifth_db → sn_master_inc_data, raw SQL)
        # ============================================================================
        fifth_cursor = connections['fifth_db'].cursor()
        imei_ph      = ','.join(['%s'] * len(accessible_imeis))

        where_clauses = [f"imei_number IN ({imei_ph})"]
        params        = list(accessible_imeis)

        if filters.get('site_name'):
            where_clauses.append("site_name LIKE %s")
            params.append(f"%{filters['site_name']}%")

        if filters.get('imei'):
            where_clauses.append("imei_number = %s")
            params.append(filters['imei'])

        where_sql = " AND ".join(where_clauses)

        fifth_cursor.execute(f"""
            SELECT
                imei_number, site_name, site_type, site_global_id,
                battery_type, parallel, number_of_battery_banks,
                battery_bank_capacity_in_ah, battery_bank_2_capacity_in_ah,
                battery_bank_3_capacity_in_ah, battery_bank_4_capacity_in_ah,
                total_ah, year, backup, dg_presence, voltage_v,
                operator_1_name, operator_2_name,
                operator_3_name, operator_4_name,
                make_model_type, battery_serial_no
            FROM sn_master_inc_data
            WHERE {where_sql}
            ORDER BY site_name
        """, params)

        columns  = [col[0] for col in fifth_cursor.description]
        all_rows = [dict(zip(columns, row)) for row in fifth_cursor.fetchall()]
        fifth_cursor.close()

        # ============================================================================
        # HELPERS
        # ============================================================================
        

        # ============================================================================
        # PROCESS EACH SITE
        # ============================================================================
        data_list      = []
        category_stats = {
            'healthy': 0, 'critically_replace': 0, 'poor_replace': 0,
            'insufficient': 0, 'inefficient': 0, 'no_data': 0
        }

        for item in all_rows:

            # ── Battery type filter ───────────────────────────────────────────
            battery_type = str(item.get('battery_type', '') or '').strip()
            if filters['battery_type'] != "all" and filters['battery_type'].lower() not in battery_type.lower():
                continue

            # ── Site type filter ──────────────────────────────────────────────
            raw_st = item.get('site_type')
            site_type_val = 'OD' if (raw_st is None or str(raw_st).strip().upper() in ['', 'NONE', 'NULL', 'N/A', '-']) else str(raw_st).strip().upper()
            if filters['site_type'] != "all" and site_type_val != filters['site_type'].strip().upper():
                continue

            # ── DG presence filter ────────────────────────────────────────────
            if filters.get('dg_presence'):
                dg_val = str(item.get('dg_presence') or '').strip().lower()
                if filters['dg_presence'].lower() != dg_val:
                    continue

            # ── Parallel config filter ────────────────────────────────────────
            if filters.get('parallel_config'):
                parallel_val = str(item.get('parallel') or '').strip().upper()
                if filters['parallel_config'].upper() != parallel_val:
                    continue

            # ── Unique tenant count ───────────────────────────────────────────
            operators = [
                item.get('operator_1_name', ''),
                item.get('operator_2_name', ''),
                item.get('operator_3_name', ''),
                item.get('operator_4_name', ''),
            ]
            valid_ops = [
                op.strip().upper()
                for op in operators
                if op and op.strip() and op.strip().upper() not in ['NONE', 'N/A', 'NULL', '-', '']
            ]
            unique_operators = sorted(set(valid_ops)) if valid_ops else []
            tenant_count = len(unique_operators) if unique_operators else 1

            # ── Total AH ─────────────────────────────────────────────────────
            calculated_total_ah = safe_float(item.get('total_ah', 0))
            if not calculated_total_ah:
                bank_caps = [
                    safe_float(item.get('battery_bank_capacity_in_ah', 0)),
                    safe_float(item.get('battery_bank_2_capacity_in_ah', 0)),
                    safe_float(item.get('battery_bank_3_capacity_in_ah', 0)),
                    safe_float(item.get('battery_bank_4_capacity_in_ah', 0)),
                ]
                calculated_total_ah = sum(c for c in bank_caps if c > 0)

            # ── Capacity filters ──────────────────────────────────────────────
            if filters.get('min_capacity'):
                try:
                    if calculated_total_ah < float(filters['min_capacity']):
                        continue
                except Exception:
                    pass
            if filters.get('max_capacity'):
                try:
                    if calculated_total_ah > float(filters['max_capacity']):
                        continue
                except Exception:
                    pass

            # ── Battery age ───────────────────────────────────────────────────
            battery_age    = None
            year_installed = item.get('year', None)
            year_display   = year_installed
            if year_installed:
                import re
                year_val = str(year_installed).strip().lower()
                if year_val not in ['none', 'n/a', 'null', '', '-']:
                    month_match = re.search(r'(\d+)\s*month', year_val)
                    if month_match:
                        battery_age = round(int(month_match.group(1)) / 12.0, 1)
                    else:
                        year_match = re.search(r'(\d+)\s*(?:yr|year)', year_val)
                        if year_match:
                            battery_age = int(year_match.group(1))
                        elif year_val.isdigit():
                            year_int    = int(year_val)
                            battery_age = 2025 - year_int if 1900 <= year_int <= 2100 else year_int

            # ── Age filters ───────────────────────────────────────────────────
            if filters.get('min_age') and battery_age is not None:
                try:
                    if battery_age < int(filters['min_age']):
                        continue
                except Exception:
                    pass
            if filters.get('max_age') and battery_age is not None:
                try:
                    if battery_age > int(filters['max_age']):
                        continue
                except Exception:
                    pass

            # ── EB hours, mains fail, DG ──────────────────────────────────────
            imei               = item.get('imei_number', None)
            avg_eb_hours       = get_avg_eb_hours(imei, days=60) if imei else 0
            longest_mains_fail = get_longest_mains_fail_duration(imei, days=60) if imei else 0
            latest_idc_data    = get_latest_idc_sum(imei) if imei else None

            dg_val = str(item.get('dg_presence', '')).strip().lower()
            has_dg = dg_val in ['yes', 'y', 'true', '1']

            # ── Charge / discharge rates ──────────────────────────────────────
            charge_discharge_rates = calculate_battery_charge_discharge_rates(imei, days=60) if imei else {
                'has_data': False, 'discharge_rate_per_10min': 0, 'charge_rate_per_hour': 0,
                'max_voltage': 0, 'min_voltage': 0, 'time_to_depletion_hours': 0,
                'discharge_efficiency': 'N/A'
            }
            charge_discharge_rates = validate_charge_discharge_data(charge_discharge_rates)

            # ── Backup verification ───────────────────────────────────────────
            backup_str           = item.get('backup', '')
            battery_sessions_map = get_battery_sessions_data([imei]) if imei else {}
            backup_verification  = verify_battery_backup(
                backup_str,
                battery_sessions_map.get(imei, [])
            )
            longest_backup_hours = backup_verification.get('longest_session_hours', 0)

            # ── Backup hours filters ──────────────────────────────────────────
            if filters.get('min_backup_hours'):
                try:
                    if longest_backup_hours < float(filters['min_backup_hours']):
                        continue
                except Exception:
                    pass
            if filters.get('max_backup_hours'):
                try:
                    if longest_backup_hours > float(filters['max_backup_hours']):
                        continue
                except Exception:
                    pass

            # ── Build site_data for assessment ────────────────────────────────
            site_data_for_assessment = {
                'battery_type':                  battery_type,
                'parallel':                      item.get('parallel', 'N'),
                'number_of_battery_banks':       item.get('number_of_battery_banks', 0),
                'battery_bank_capacity_in_ah':   item.get('battery_bank_capacity_in_ah', 0),
                'battery_bank_2_capacity_in_ah': item.get('battery_bank_2_capacity_in_ah', 0),
                'battery_bank_3_capacity_in_ah': item.get('battery_bank_3_capacity_in_ah', 0),
                'battery_bank_4_capacity_in_ah': item.get('battery_bank_4_capacity_in_ah', 0),
                'calculated_total_ah':           calculated_total_ah,
                'total_ah':                      calculated_total_ah,
                'tenant_count':                  tenant_count,
                'site_type':                     site_type_val,
                'battery_age':                   battery_age,
                'year':                          year_installed,
                'avg_eb_hours':                  avg_eb_hours,
                'dg_presence':                   dg_val,
                'max_voltage':                   item.get('voltage_v', None),
                'longest_session_hours':         longest_backup_hours,
            }

            # ── Assessment ────────────────────────────────────────────────────
            assessment    = assess_battery_health(site_data_for_assessment)
            category_name = assessment['category']

            if 'Healthy' in category_name:
                site_category = 'healthy'
                category_stats['healthy'] += 1
            elif 'Critically' in category_name:
                site_category = 'critically-replace'
                category_stats['critically_replace'] += 1
            elif 'Poor: To be Replaced' in category_name:
                site_category = 'poor-replace'
                category_stats['poor_replace'] += 1
            elif 'Insufficient Capacity' in category_name:
                site_category = 'insufficient'
                category_stats['insufficient'] += 1
            elif 'Inefficient' in category_name:
                site_category = 'inefficient'
                category_stats['inefficient'] += 1
            else:
                site_category = 'no-data'
                category_stats['no_data'] += 1

            # ── Health category filter ────────────────────────────────────────
            if filters['health_category'] != 'all':
                filter_cat = filters['health_category'].lower()
                if filter_cat == 'healthy'      and site_category != 'healthy':            continue
                if filter_cat == 'critically'   and site_category != 'critically-replace': continue
                if filter_cat == 'poor'         and site_category != 'poor-replace':       continue
                if filter_cat == 'insufficient' and site_category != 'insufficient':       continue
                if filter_cat == 'inefficient'  and site_category != 'inefficient':        continue
                if filter_cat == 'no-data'      and site_category != 'no-data':            continue

            # ── Build final site dict ─────────────────────────────────────────
            site_dict = {
                'site_name':                   item.get('site_name', ''),
                'site_global_id':              item.get('site_global_id', ''),
                'imei_number':                 imei,
                'battery_type':                battery_type,
                'site_type':                   site_type_val,
                'tenant_count':                tenant_count,
                'unique_operators':            unique_operators,
                'required_ah':                 assessment['capacity_analysis'].get('required_ah', tenant_count * 300),
                'required_ah_per_tenant':      assessment['capacity_analysis'].get('required_ah_per_tenant', 300),
                'number_of_battery_banks':     site_data_for_assessment['number_of_battery_banks'],
                'total_ah':                    calculated_total_ah,
                'parallel':                    site_data_for_assessment['parallel'],
                'battery_age':                 battery_age,
                'year':                        year_installed,
                'year_display':                year_display,
                'avg_eb_hours':                avg_eb_hours,
                'longest_mains_fail_hours':    longest_mains_fail,
                'backup':                      backup_str,
                'has_dg':                      has_dg,
                'voltage_v':                   item.get('voltage_v', None),
                'make_model_type':             item.get('make_model_type', ''),
                'battery_serial_no':           item.get('battery_serial_no', ''),
                'assessment':                  assessment,
                'backup_verification_status':  backup_verification['status'],
                'backup_verification_message': backup_verification['message'],
                'longest_session_minutes':     backup_verification['longest_session_minutes'],
                'avg_session_minutes':         backup_verification['avg_session_minutes'],
                'total_sessions_analyzed':     backup_verification['total_sessions'],
                'longest_session_hours':       backup_verification['longest_session_hours'],
                'avg_session_hours':           backup_verification['avg_session_hours'],
                'charge_discharge_rates':      charge_discharge_rates,
                'site_category':               site_category,
                'latest_idc':                  latest_idc_data,
            }
            data_list.append(site_dict)

        # ============================================================================
        # BUILD RESPONSE
        # ============================================================================
        return JsonResponse({
            'sites':       data_list,
            'stats':       category_stats,
            'total_sites': len(data_list),
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({'error': str(e)}, status=500)
        
"""
robotic_call_api.py
-------------------
REST API views for Robotic Call Status.

CHANGES IN THIS VERSION:
    - sn_voice_communication now queried via connections['fifth_db']
    - tpms_tracker_master remains on connections['third_db']
    - Added VOICE_DB constant so future DB moves require one-line change
    - All three views updated: get_robotic_call_data,
      export_robotic_calls_excel, export_debug_view
"""

import io
from datetime import datetime

from django.shortcuts import render
from django.db import connections
from django.http import HttpResponse, HttpResponseServerError

from rest_framework.decorators import api_view, permission_classes
from rest_framework.permissions import AllowAny
from rest_framework.response import Response
from rest_framework import status

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ── Database routing constants ────────────────────────────────────────────────
TRACKER_DB  = 'third_db'   # tpms_tracker_master lives here
VOICE_DB    = 'fifth_db'   # sn_voice_communication lives here
VOICE_TABLE = 'sn_voice_communication'


# ─────────────────────────────────────────────────────────────────────────────
# PAGE VIEW
# ─────────────────────────────────────────────────────────────────────────────

def robotic_calls_page(request):
    return render(request, 'home/robotic_call_status.html')


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _safe_int(value, default):
    try:
        result = int(value)
        return result if result > 0 else default
    except (ValueError, TypeError):
        return default


def _is_valid_date(date_str):
    if not date_str:
        return False
    try:
        datetime.strptime(date_str, '%Y-%m-%d')
        return True
    except ValueError:
        return False


def normalize_call_status(raw_status, call_try=None):
    """
    Normalize call_result to display-friendly format.

    Numeric call_status codes:
        0 → Initiated  | 1 → Attempting | 2 → Processing
        3 → Completed  | 4 → Blocked
    """
    if raw_status is None or str(raw_status).strip() == '':
        return 'Pending'

    status_str = str(raw_status).strip()

    if status_str.isdigit():
        code_map = {
            0: 'Initiated', 1: 'Attempting', 2: 'Processing',
            3: 'Completed', 4: 'Blocked',
        }
        return code_map.get(int(status_str), f'Status {status_str}')

    text_map = {
        'ANSWER': 'Answered',       'ANSWERED': 'Answered',
        'NOANSWER': 'Not Answered', 'NO ANSWER': 'Not Answered',
        'NO-ANSWER': 'Not Answered','BUSY': 'Busy',
        'CHANUNAVAIL': 'Unavailable','CONGESTION': 'Congestion',
        'CANCEL': 'Cancelled',      'FAILED': 'Failed',
        'BLOCKED': 'Blocked',       'BLOCKLISTED': 'Blocked',
    }
    return text_map.get(status_str.upper(), raw_status)


def get_call_status_class(status_val):
    classes = {
        'Initiated': 'status-initiated',   'Attempting': 'status-attempting',
        'Processing': 'status-processing', 'Completed': 'status-completed',
        'Blocked': 'status-blocked',       'Answered': 'status-success',
        'Not Answered': 'status-unanswered','Busy': 'status-busy',
        'Unavailable': 'status-na',        'Congestion': 'status-na',
        'Cancelled': 'status-na',          'Failed': 'status-na',
        'Pending': 'status-pending',
    }
    return classes.get(status_val, 'status-unknown')


def get_detailed_call_status(call_result, call_status_code=None, call_try=0):
    """Returns (display_status, css_class, description)."""
    if call_status_code == 4 or (
        call_result and 'BLOCK' in str(call_result).upper()
    ):
        return ('Blocked', 'status-blocked', 'Number is in block list')

    if call_status_code is not None:
        code = int(call_status_code)
        if code == 0:
            return ('Initiated', 'status-initiated', 'Call has been initiated')
        elif code == 1:
            return ('Attempting', 'status-attempting', f'Calling... (Try {call_try})')
        elif code in (2, 3):
            # Prefer call_result outcome when present
            if call_result:
                r = str(call_result).upper().strip()
                if r in ('ANSWER', 'ANSWERED'):
                    return ('Answered', 'status-success', 'Call was answered')
                elif r in ('NOANSWER', 'NO ANSWER', 'NO-ANSWER'):
                    return ('Not Answered', 'status-warning', 'No one answered')
                elif r == 'BUSY':
                    return ('Busy', 'status-busy', 'Line was busy')
                elif r in ('CHANUNAVAIL', 'CONGESTION', 'CANCEL', 'FAILED'):
                    return ('Failed', 'status-danger', 'Call could not complete')
            label = 'Processing' if code == 2 else 'Completed'
            cls   = 'status-processing' if code == 2 else 'status-completed'
            return (label, cls, 'Call result received')

    if call_result:
        s = normalize_call_status(call_result, call_try)
        return (s, get_call_status_class(s), '')

    return ('Pending', 'status-pending', 'Waiting for call to be placed')


# ─────────────────────────────────────────────────────────────────────────────
# TRACKER FILTER HELPER  — always uses TRACKER_DB (third_db)
# ─────────────────────────────────────────────────────────────────────────────

def _get_filtered_trackers(user_ctmid, user_aid, user_role, filters, ctmids_list=None):
    ctmids_list = ctmids_list or []
    """
    Fetch tracker IMEIs from TRACKER_DB and apply geographic / identifier
    filters.  Returns (tracker_data dict keyed by imei, all_tracker_data list).
    """
    with connections[TRACKER_DB].cursor() as cursor:
        filter_clauses = ["ptye = 6"]
        params = []

        if user_role == "Superadmin":
            if ctmids_list:
                placeholders = ", ".join(["%s"] * len(ctmids_list))
                filter_clauses.append(f"ctmid IN ({placeholders})")
                params.extend(ctmids_list)
            # else: no ctmid restriction — Superadmin sees all customers
        elif user_role == "NationalLevel":
            filter_clauses.append("ctmid = %s")
            params.append(user_ctmid)
        else:
            filter_clauses.append("ctmid = %s")
            params.append(user_ctmid)
            filter_clauses.append("(%s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5))")
            params.append(user_aid)

        where_clause = " AND ".join(filter_clauses)
        q = f"""
            SELECT gsm_imei_no, site_id, site_name,
                   state_id, dist_id, cluster_id, globel_id
            FROM   tpms_tracker_master
            WHERE  {where_clause}
        """
        cursor.execute(q, params)

        all_tracker_data = []
        for row in cursor.fetchall():
            imei = row[0]
            if imei:
                all_tracker_data.append({
                    'imei':       str(imei),
                    'site_id':    row[1],
                    'site_name':  row[2],
                    'state_id':   row[3],
                    'dist_id':    row[4],
                    'cluster_id': row[5],
                    'globel_id':  row[6],
                })

    # ── Apply in-Python geographic/identifier filters ─────────────────────
    state_id         = filters.get('state_id', '')
    district_id      = filters.get('district_id', '')
    cluster_id       = filters.get('cluster_id', '')
    imei_filter      = filters.get('imei', '')
    site_name_filter = filters.get('site_name', '')
    site_filter      = filters.get('site_id', '')
    global_id_filter = filters.get('global_id', '')

    if state_id:
        all_tracker_data = [
            t for t in all_tracker_data
            if str(t.get('state_id', '')) == state_id
        ]
    if district_id:
        all_tracker_data = [
            t for t in all_tracker_data
            if str(t.get('dist_id', '')) == district_id
        ]
    if cluster_id:
        all_tracker_data = [
            t for t in all_tracker_data
            if str(t.get('cluster_id', '')) == cluster_id
        ]
    if global_id_filter:
        all_tracker_data = [
            t for t in all_tracker_data
            if t.get('globel_id') and
               global_id_filter.lower() in str(t['globel_id']).lower()
        ]
    if imei_filter:
        all_tracker_data = [
            t for t in all_tracker_data
            if imei_filter.lower() in t['imei'].lower()
        ]
    if site_name_filter:
        all_tracker_data = [
            t for t in all_tracker_data
            if t.get('site_name') and
               site_name_filter.lower() in t['site_name'].lower()
        ]
    if site_filter:
        all_tracker_data = [
            t for t in all_tracker_data
            if t.get('site_id') and
               site_filter.lower() in str(t['site_id']).lower()
        ]

    tracker_data = {t['imei']: t for t in all_tracker_data}
    return tracker_data, all_tracker_data


# ─────────────────────────────────────────────────────────────────────────────
# SHARED SQL HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _build_date_condition(date_from, date_to, apply_today_default=True):
    """
    Returns (date_condition_sql_fragment, date_params_list).

    If neither date given and apply_today_default=True  → CURDATE() filter.
    If apply_today_default=False (full export)          → no date filter.
    """
    parts, params = [], []
    if date_from and _is_valid_date(date_from):
        parts.append('DATE(create_dt) >= %s')
        params.append(date_from)
    if date_to and _is_valid_date(date_to):
        parts.append('DATE(create_dt) <= %s')
        params.append(date_to)

    if parts:
        return 'AND ' + ' AND '.join(parts), params
    if apply_today_default:
        return 'AND DATE(create_dt) = CURDATE()', []
    return '', []


STATUS_SQL_CLAUSES = {
    'answered':   " AND UPPER(IFNULL(call_result,'')) IN ('ANSWER','ANSWERED')",
    'unanswered': " AND UPPER(IFNULL(call_result,'')) IN ('NOANSWER','NO ANSWER','NO-ANSWER')",
    'busy':       " AND UPPER(IFNULL(call_result,'')) = 'BUSY'",
    'na':         " AND UPPER(IFNULL(call_result,'')) IN ('CHANUNAVAIL','CONGESTION','CANCEL','FAILED')",
    'pending':    " AND (call_result IS NULL OR TRIM(call_result) = '')",
}


# ─────────────────────────────────────────────────────────────────────────────
# VIEW 1 — get_robotic_call_data   (reads from VOICE_DB = fifth_db)
# ─────────────────────────────────────────────────────────────────────────────

@api_view(['GET'])
@permission_classes([AllowAny])
def get_robotic_call_data(request):
    """
    GET /api/robotic-calls/

    Fetch paginated Robotic Call Data from sn_voice_communication (fifth_db).

    Query params:
        search, status, site_id, date_from, date_to,
        state_id, district_id, cluster_id, imei, site_name,
        alarm_type, global_id, page, limit
    """
    # ── Auth ─────────────────────────────────────────────────────────────────
    user_data  = request.session.get('user_data')
    user_aid   = request.session.get('user_id')
    user_ctmid = user_data[5] if user_data and len(user_data) > 5 else None
    user_role  = request.session.get('role')

    if not user_aid:
        return Response(
            {'status': 'error', 'message': 'User not logged in'},
            status=status.HTTP_401_UNAUTHORIZED,
        )
    if user_role != "Superadmin" and not user_ctmid:
        return Response(
            {'status': 'error', 'message': 'Customer ID not found in session'},
            status=status.HTTP_400_BAD_REQUEST,
        )

    # ── Read query params ─────────────────────────────────────────────────────
    search_query      = request.GET.get('search', '').strip()
    status_filter     = request.GET.get('status', 'all').strip()
    site_filter       = request.GET.get('site_id', '').strip()
    date_from         = request.GET.get('date_from', '').strip()
    date_to           = request.GET.get('date_to', '').strip()
    state_id          = request.GET.get('state_id', '').strip()
    district_id       = request.GET.get('district_id', '').strip()
    cluster_id        = request.GET.get('cluster_id', '').strip()
    imei_filter       = request.GET.get('imei', '').strip()
    site_name_filter  = request.GET.get('site_name', '').strip()
    alarm_type_filter = request.GET.get('alarm_type', '').strip()
    global_id_filter  = request.GET.get('global_id', '').strip()

    page   = _safe_int(request.GET.get('page', 1), 1)
    limit  = min(_safe_int(request.GET.get('limit', 50), 50), 200)
    offset = (page - 1) * limit

    geo_filters = {
        'state_id': state_id,   'district_id': district_id,
        'cluster_id': cluster_id, 'imei': imei_filter,
        'site_name': site_name_filter, 'site_id': site_filter,
        'global_id': global_id_filter,
    }

    # ── Empty-result payload builder ──────────────────────────────────────────
    def _empty_response():
        return Response({
            'status': 'success',
            'data': {
                'calls': [],
                'summary': {
                    'total': 0, 'answered': 0, 'unanswered': 0,
                    'busy': 0,  'na': 0,       'pending': 0,
                },
                'pagination': {
                    'page': 1, 'limit': limit, 'total_records': 0,
                    'total_pages': 0, 'has_next': False, 'has_previous': False,
                    'start_record': 0, 'end_record': 0,
                },
                'filters': {**geo_filters,
                    'search': search_query, 'status': status_filter,
                    'date_from': date_from, 'date_to': date_to,
                    'alarm_type': alarm_type_filter,
                },
            },
        })

    try:
        # ── Step 1: get tracker IMEIs from third_db ───────────────────────────
        ctmids_raw  = request.GET.get('ctmids', '').strip()
        ctmids_list = [c.strip() for c in ctmids_raw.split(',') if c.strip()] if ctmids_raw else []

        tracker_data, _ = _get_filtered_trackers(
            user_ctmid, user_aid, user_role, geo_filters,
            ctmids_list=ctmids_list,
        )
        imeis = list(tracker_data.keys())
        if not imeis:
            return _empty_response()

        placeholders = ','.join(['%s'] * len(imeis))

        # ── Step 2: build date condition ──────────────────────────────────────
        date_condition, date_params = _build_date_condition(
            date_from, date_to, apply_today_default=True
        )

        # ── Step 3: queries against VOICE_DB (fifth_db) ───────────────────────
        summary_q = f"""
            SELECT
                COUNT(*) AS total,
                SUM(CASE WHEN UPPER(IFNULL(call_result,''))
                         IN ('ANSWER','ANSWERED')                      THEN 1 ELSE 0 END),
                SUM(CASE WHEN UPPER(IFNULL(call_result,''))
                         IN ('NOANSWER','NO ANSWER','NO-ANSWER')       THEN 1 ELSE 0 END),
                SUM(CASE WHEN UPPER(IFNULL(call_result,'')) = 'BUSY'   THEN 1 ELSE 0 END),
                SUM(CASE WHEN UPPER(IFNULL(call_result,''))
                         IN ('CHANUNAVAIL','CONGESTION','CANCEL','FAILED') THEN 1 ELSE 0 END),
                SUM(CASE WHEN call_result IS NULL OR TRIM(call_result) = ''
                                                                       THEN 1 ELSE 0 END)
            FROM {VOICE_TABLE}
            WHERE imei IN ({placeholders}) {date_condition}
        """

        base_q = f"""
            SELECT id, imei, number, site_id, msg, create_dt,
                   call_time, call_result, call_try, level, voltage, temp
            FROM   {VOICE_TABLE}
            WHERE  imei IN ({placeholders}) {date_condition}
        """

        count_q = f"""
            SELECT COUNT(*)
            FROM   {VOICE_TABLE}
            WHERE  imei IN ({placeholders}) {date_condition}
        """

        base_params  = list(imeis) + date_params
        count_params = list(imeis) + date_params

        # ── Status filter ─────────────────────────────────────────────────────
        if status_filter not in ('all', *STATUS_SQL_CLAUSES):
            status_filter = 'all'
        if status_filter != 'all':
            clause = STATUS_SQL_CLAUSES[status_filter]
            base_q  += clause
            count_q += clause

        # ── Alarm type filter ─────────────────────────────────────────────────
        if alarm_type_filter and alarm_type_filter != 'all':
            base_q  += ' AND msg LIKE %s'
            count_q += ' AND msg LIKE %s'
            base_params.append(f'%{alarm_type_filter}%')
            count_params.append(f'%{alarm_type_filter}%')

        # ── Full-text search ──────────────────────────────────────────────────
        if search_query and len(search_query) >= 2:
            sc = ' AND (imei LIKE %s OR number LIKE %s OR site_id LIKE %s OR msg LIKE %s)'
            base_q  += sc
            count_q += sc
            sp = f'%{search_query}%'
            base_params.extend([sp] * 4)
            count_params.extend([sp] * 4)

        base_q += ' ORDER BY create_dt DESC, id DESC LIMIT %s OFFSET %s'
        base_params.extend([limit, offset])

        # ── Execute on VOICE_DB ───────────────────────────────────────────────
        with connections[VOICE_DB].cursor() as cursor:          # ← fifth_db
            cursor.execute(summary_q, list(imeis) + date_params)
            sr = cursor.fetchone()
            summary = {
                'total':      int(sr[0] or 0),
                'answered':   int(sr[1] or 0),
                'unanswered': int(sr[2] or 0),
                'busy':       int(sr[3] or 0),
                'na':         int(sr[4] or 0),
                'pending':    int(sr[5] or 0),
            }

            cursor.execute(count_q, count_params)
            total_records = int(cursor.fetchone()[0] or 0)

            cursor.execute(base_q, base_params)
            columns = [col[0].lower() for col in cursor.description]
            rows    = cursor.fetchall()

        # ── Format results ────────────────────────────────────────────────────
        calls = []
        for row in rows:
            record      = dict(zip(columns, row))
            imei        = str(record.get('imei', ''))
            tracker_info= tracker_data.get(imei, {})
            norm_status = normalize_call_status(record.get('call_result'))
            create_dt   = record.get('create_dt')
            call_time   = record.get('call_time')

            calls.append({
                'id':          record.get('id'),
                'imei_no':     imei or 'N/A',
                'call_number': record.get('number') or 'N/A',
                'site_id':     record.get('site_id') or tracker_info.get('site_id') or 'N/A',
                'site_name':   tracker_info.get('site_name') or 'N/A',
                'alarm_name':  record.get('msg') or 'No Alarm',
                'create_dt':   create_dt.strftime('%d-%m-%Y %H:%M:%S') if create_dt else '-',
                'call_time':   call_time.strftime('%d-%m-%Y %H:%M:%S') if call_time else '-',
                'call_result': norm_status,
                'status_class':get_call_status_class(norm_status),
                'call_try':    record.get('call_try') or 0,
                'level':       record.get('level'),
                'voltage':     float(record.get('voltage') or 0),
                'temp':        float(record.get('temp') or 0),
            })

        # ── Pagination ────────────────────────────────────────────────────────
        total_pages = max(1, (total_records + limit - 1) // limit)
        page        = max(1, min(page, total_pages))

        return Response({
            'status': 'success',
            'data': {
                'calls': calls,
                'summary': summary,
                'pagination': {
                    'page': page, 'limit': limit,
                    'total_records': total_records,
                    'total_pages':   total_pages,
                    'has_next':      page < total_pages,
                    'has_previous':  page > 1,
                    'start_record':  offset + 1 if total_records > 0 else 0,
                    'end_record':    min(offset + limit, total_records),
                },
                'filters': {**geo_filters,
                    'search': search_query, 'status': status_filter,
                    'date_from': date_from, 'date_to': date_to,
                    'alarm_type': alarm_type_filter,
                },
            },
            'timestamp': datetime.now().isoformat(),
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return Response(
            {'status': 'error', 'message': str(e)},
            status=status.HTTP_500_INTERNAL_SERVER_ERROR,
        )

# ─────────────────────────────────────────────────────────────────────────────
# EXCEL STYLES  (unchanged)
# ─────────────────────────────────────────────────────────────────────────────

HEADER_FILL = PatternFill('solid', fgColor='667EEA')
SUBHDR_FILL = PatternFill('solid', fgColor='EEF2FF')
ALT_FILL    = PatternFill('solid', fgColor='F8FAFF')
WHITE_FILL  = PatternFill('solid', fgColor='FFFFFF')

STATUS_FILLS = {
    'Answered':     PatternFill('solid', fgColor='D4EDDA'),
    'Not Answered': PatternFill('solid', fgColor='FFF3CD'),
    'Busy':         PatternFill('solid', fgColor='E2E3E5'),
    'Unavailable':  PatternFill('solid', fgColor='F8D7DA'),
    'Congestion':   PatternFill('solid', fgColor='F8D7DA'),
    'Cancelled':    PatternFill('solid', fgColor='F8D7DA'),
    'Failed':       PatternFill('solid', fgColor='F8D7DA'),
    'Pending':      PatternFill('solid', fgColor='CCE5FF'),
    'Blocked':      PatternFill('solid', fgColor='F3E8FF'),
    'Initiated':    PatternFill('solid', fgColor='E0F2FE'),
    'Attempting':   PatternFill('solid', fgColor='FEF9C3'),
    'Processing':   PatternFill('solid', fgColor='FEF3C7'),
    'Completed':    PatternFill('solid', fgColor='DCFCE7'),
}
STATUS_FONTS = {
    'Answered':     Font(color='155724', bold=True, size=10),
    'Not Answered': Font(color='856404', bold=True, size=10),
    'Busy':         Font(color='383D41', bold=True, size=10),
    'Unavailable':  Font(color='721C24', bold=True, size=10),
    'Congestion':   Font(color='721C24', bold=True, size=10),
    'Cancelled':    Font(color='721C24', bold=True, size=10),
    'Failed':       Font(color='721C24', bold=True, size=10),
    'Pending':      Font(color='004085', bold=True, size=10),
    'Blocked':      Font(color='6B21A8', bold=True, size=10),
    'Initiated':    Font(color='0369A1', bold=True, size=10),
    'Attempting':   Font(color='854D0E', bold=True, size=10),
    'Processing':   Font(color='92400E', bold=True, size=10),
    'Completed':    Font(color='166534', bold=True, size=10),
}
THIN_BORDER = Border(
    left=Side(style='thin',   color='D0D5E8'),
    right=Side(style='thin',  color='D0D5E8'),
    top=Side(style='thin',    color='D0D5E8'),
    bottom=Side(style='thin', color='D0D5E8'),
)
HEADER_BORDER = Border(
    left=Side(style='medium',   color='4A5568'),
    right=Side(style='medium',  color='4A5568'),
    top=Side(style='medium',    color='4A5568'),
    bottom=Side(style='medium', color='4A5568'),
)


def _header_cell(cell, value, size=11):
    cell.value     = value
    cell.font      = Font(bold=True, color='FFFFFF', size=size, name='Arial')
    cell.fill      = HEADER_FILL
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border    = HEADER_BORDER


def _build_workbook(calls, summary, filter_meta, export_type):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Call Records'
    ws.sheet_view.showGridLines = False

    # ── Title row ─────────────────────────────────────────────────────────────
    ws.merge_cells('A1:I1')
    tc       = ws['A1']
    tc.value = 'Robotic Call Status Report'
    tc.font  = Font(bold=True, size=16, color='FFFFFF', name='Arial')
    tc.fill  = PatternFill('solid', fgColor='4C1D95')
    tc.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 36

    # ── Subtitle ──────────────────────────────────────────────────────────────
    ws.merge_cells('A2:I2')
    meta       = ws['A2']
    now_str    = datetime.now().strftime('%d %b %Y, %H:%M')
    label      = 'Filtered Export' if export_type == 'filtered' else 'Full Export (All Data)'
    meta.value = f"Generated: {now_str}  |  {label}  |  Total Records: {summary['total']}"
    meta.font  = Font(italic=True, size=10, color='6B7280', name='Arial')
    meta.fill  = PatternFill('solid', fgColor='EDE9FE')
    meta.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[2].height = 20

    data_start_row = 4
    if export_type == 'filtered' and filter_meta:
        ws.merge_cells('A3:I3')
        flt    = ws['A3']
        mapping = {
            'status': 'Status',     'state_id': 'State',
            'district_id': 'District', 'cluster_id': 'Cluster',
            'site_id': 'Site ID',   'imei': 'IMEI',
            'site_name': 'Site Name','global_id': 'Global ID',
            'alarm_type': 'Alarm',  'date_from': 'From',
            'date_to': 'To',        'search': 'Search',
        }
        parts = [
            f"{lbl}: {filter_meta[k]}"
            for k, lbl in mapping.items()
            if filter_meta.get(k) and filter_meta[k] not in ('all', '')
        ]
        flt.value     = ('Filters — ' + '  |  '.join(parts)) if parts else 'No filters applied'
        flt.font      = Font(size=9, color='1E40AF', name='Arial')
        flt.fill      = PatternFill('solid', fgColor='DBEAFE')
        flt.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        ws.row_dimensions[3].height = 18
        data_start_row = 5

    # ── Column headers ────────────────────────────────────────────────────────
    headers    = ['#', 'IMEI', 'Phone Number', 'Site ID', 'Alarm / Message',
                  'Created Date', 'Call Time', 'Status', 'Level', 'Attempts']
    col_widths = [5,   18,     16,             14,        35,
                  20,           20,          20,       8,       10]

    for ci, (hdr, width) in enumerate(zip(headers, col_widths), 1):
        _header_cell(ws.cell(row=data_start_row, column=ci), hdr)
        ws.column_dimensions[get_column_letter(ci)].width = width
    ws.row_dimensions[data_start_row].height = 28
    ws.freeze_panes = ws.cell(row=data_start_row + 1, column=1)

    # ── Data rows ─────────────────────────────────────────────────────────────
    for ri, call in enumerate(calls, 1):
        r          = data_start_row + ri
        row_fill   = ALT_FILL if ri % 2 == 0 else WHITE_FILL
        status_val = call.get('call_result', 'Pending')
        level      = call.get('level')

        values = [
            ri,
            call.get('imei_no', 'N/A'),
            call.get('call_number', 'N/A'),
            call.get('site_id', 'N/A'),
            call.get('alarm_name', 'No Alarm'),
            call.get('create_dt', '-'),
            call.get('call_time', '-'),
            status_val,
            f"L{level}" if level else '-',
            call.get('call_try', 0),
        ]
        for ci, val in enumerate(values, 1):
            cell        = ws.cell(row=r, column=ci, value=val)
            cell.border = THIN_BORDER
            cell.font   = Font(size=10, name='Arial')
            cell.alignment = Alignment(vertical='center', wrap_text=(ci == 5))

            if ci == 8:                                  # Status column
                cell.fill      = STATUS_FILLS.get(status_val, row_fill)
                cell.font      = STATUS_FONTS.get(status_val, Font(size=10, name='Arial'))
                cell.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (1, 6, 7, 9, 10):                # Centred columns
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.fill      = row_fill
            else:
                cell.fill = row_fill
        ws.row_dimensions[r].height = 18

    # ── Summary sheet ─────────────────────────────────────────────────────────
    ws2 = wb.create_sheet('Summary')
    ws2.sheet_view.showGridLines = False
    ws2.column_dimensions['A'].width = 30
    ws2.column_dimensions['B'].width = 18
    ws2.column_dimensions['C'].width = 18

    ws2.merge_cells('A1:C1')
    t       = ws2['A1']
    t.value = 'Call Summary'
    t.font  = Font(bold=True, size=14, color='FFFFFF', name='Arial')
    t.fill  = PatternFill('solid', fgColor='4C1D95')
    t.alignment = Alignment(horizontal='center', vertical='center')
    ws2.row_dimensions[1].height = 30

    for ci, lbl in enumerate(['Category', 'Count', 'Percentage'], 1):
        _header_cell(ws2.cell(row=2, column=ci), lbl)
    ws2.row_dimensions[2].height = 22

    total     = summary.get('total', 0) or 1
    rows_data = [
        ('Total Calls',          summary.get('total', 0),      '100%'),
        ('Answered',             summary.get('answered', 0),   f"{summary['answered']/total*100:.1f}%"),
        ('Not Answered',         summary.get('unanswered', 0), f"{summary['unanswered']/total*100:.1f}%"),
        ('Busy',                 summary.get('busy', 0),       f"{summary['busy']/total*100:.1f}%"),
        ('Unavailable/Failed',   summary.get('na', 0),         f"{summary['na']/total*100:.1f}%"),
        ('Pending/Block Server', summary.get('pending', 0),    f"{summary['pending']/total*100:.1f}%"),
    ]
    fill_map = [
        PatternFill('solid', fgColor='EDE9FE'),
        PatternFill('solid', fgColor='D4EDDA'),
        PatternFill('solid', fgColor='FFF3CD'),
        PatternFill('solid', fgColor='E2E3E5'),
        PatternFill('solid', fgColor='F8D7DA'),
        PatternFill('solid', fgColor='CCE5FF'),
    ]
    for i, (lbl, count, pct) in enumerate(rows_data):
        r = 3 + i
        for ci, val in enumerate([lbl, count, pct], 1):
            cell       = ws2.cell(row=r, column=ci, value=val)
            cell.fill  = fill_map[i]
            cell.font  = Font(bold=(i == 0), size=11, name='Arial')
            cell.alignment = Alignment(
                horizontal='center' if ci > 1 else 'left',
                vertical='center',
            )
            cell.border = THIN_BORDER
        ws2.row_dimensions[r].height = 22

    return wb


# ─────────────────────────────────────────────────────────────────────────────
# VIEW 2 — export_robotic_calls_excel   (reads from VOICE_DB = fifth_db)
# ─────────────────────────────────────────────────────────────────────────────

@api_view(['GET'])
@permission_classes([AllowAny])
def export_robotic_calls_excel(request):
    """
    GET /api/robotic-calls/export/?type=filtered|full&<filter params>

    Returns an .xlsx file.
    - filtered : respects all active filters + date range, up to 50 000 rows
    - full     : all records for the user's IMEIs, no date restriction, up to 100 000 rows
    """
    user_data  = request.session.get('user_data')
    user_aid   = request.session.get('user_id')
    user_ctmid = user_data[5] if user_data and len(user_data) > 5 else None
    user_role  = request.session.get('role')

    if not user_aid:
        return Response(
            {'status': 'error', 'message': 'User not logged in'},
            status=status.HTTP_401_UNAUTHORIZED,
        )
    
    if user_role != "Superadmin" and not user_ctmid:
        return Response(
            {'status': 'error', 'message': 'Customer ID not found in session'},
            status=status.HTTP_400_BAD_REQUEST,
        )

    export_type      = request.GET.get('type', 'filtered')
    status_filter    = request.GET.get('status', 'all').strip()
    site_filter      = request.GET.get('site_id', '').strip()
    date_from        = request.GET.get('date_from', '').strip()
    date_to          = request.GET.get('date_to', '').strip()
    state_id         = request.GET.get('state_id', '').strip()
    district_id      = request.GET.get('district_id', '').strip()
    cluster_id       = request.GET.get('cluster_id', '').strip()
    imei_filter      = request.GET.get('imei', '').strip()
    site_name_filter = request.GET.get('site_name', '').strip()
    alarm_type       = request.GET.get('alarm_type', '').strip()
    global_id_filter = request.GET.get('global_id', '').strip()
    search_query     = request.GET.get('search', '').strip()
    
    ctmids_raw  = request.GET.get('ctmids', '').strip()
    ctmids_list = [c.strip() for c in ctmids_raw.split(',') if c.strip()] if ctmids_raw else []
    
    

    filter_meta = {
        'status': status_filter,   'site_id': site_filter,
        'date_from': date_from,    'date_to': date_to,
        'state_id': state_id,      'district_id': district_id,
        'cluster_id': cluster_id,  'imei': imei_filter,
        'site_name': site_name_filter, 'alarm_type': alarm_type,
        'global_id': global_id_filter, 'search': search_query,
    }
    EXPORT_LIMIT = 50_000 if export_type != 'full' else 100_000

    try:
        # ── Step 1: trackers from third_db ────────────────────────────────────
        geo_filters = {
            'state_id': state_id,   'district_id': district_id,
            'cluster_id': cluster_id, 'imei': imei_filter,
            'site_name': site_name_filter, 'site_id': site_filter,
            'global_id': global_id_filter,
        } if export_type == 'filtered' else {}

        tracker_data, _ = _get_filtered_trackers(
            user_ctmid, user_aid, user_role, geo_filters, ctmids_list=ctmids_list,
        )
        imeis = list(tracker_data.keys())
        if not imeis:
            return Response(
                {'status': 'error', 'message': 'No matching trackers found'},
                status=status.HTTP_404_NOT_FOUND,
            )

        placeholders = ','.join(['%s'] * len(imeis))

        # ── Step 2: date condition ────────────────────────────────────────────
        date_condition, date_params = _build_date_condition(
            date_from, date_to,
            apply_today_default=(export_type == 'filtered'),
        )

        base_params = list(imeis) + date_params

        # ── Step 3: build SQL against VOICE_TABLE ─────────────────────────────
        summary_q = f"""
            SELECT COUNT(*),
              SUM(CASE WHEN UPPER(IFNULL(call_result,''))
                       IN ('ANSWER','ANSWERED')                      THEN 1 ELSE 0 END),
              SUM(CASE WHEN UPPER(IFNULL(call_result,''))
                       IN ('NOANSWER','NO ANSWER','NO-ANSWER')       THEN 1 ELSE 0 END),
              SUM(CASE WHEN UPPER(IFNULL(call_result,'')) = 'BUSY'   THEN 1 ELSE 0 END),
              SUM(CASE WHEN UPPER(IFNULL(call_result,''))
                       IN ('CHANUNAVAIL','CONGESTION','CANCEL','FAILED') THEN 1 ELSE 0 END),
              SUM(CASE WHEN call_result IS NULL OR TRIM(call_result)='' THEN 1 ELSE 0 END)
            FROM {VOICE_TABLE}
            WHERE imei IN ({placeholders}) {date_condition}
        """

        data_q = f"""
            SELECT id, imei, number, site_id, msg,
                   create_dt, call_time, call_result, call_try, level
            FROM   {VOICE_TABLE}
            WHERE  imei IN ({placeholders}) {date_condition}
        """

        if export_type == 'filtered':
            if status_filter in STATUS_SQL_CLAUSES:
                data_q += STATUS_SQL_CLAUSES[status_filter]
            if alarm_type and alarm_type != 'all':
                data_q += ' AND msg LIKE %s'
                base_params.append(f'%{alarm_type}%')
            if search_query and len(search_query) >= 2:
                data_q += ' AND (imei LIKE %s OR number LIKE %s OR site_id LIKE %s OR msg LIKE %s)'
                sp = f'%{search_query}%'
                base_params.extend([sp] * 4)

        data_q += f' ORDER BY create_dt DESC, id DESC LIMIT {EXPORT_LIMIT}'

        # ── Step 4: execute on VOICE_DB (fifth_db) ───────────────────────────
        with connections[VOICE_DB].cursor() as cursor:          # ← fifth_db
            cursor.execute(summary_q, list(imeis) + date_params)
            sr      = cursor.fetchone()
            summary = {
                'total':      int(sr[0] or 0),
                'answered':   int(sr[1] or 0),
                'unanswered': int(sr[2] or 0),
                'busy':       int(sr[3] or 0),
                'na':         int(sr[4] or 0),
                'pending':    int(sr[5] or 0),
            }

            cursor.execute(data_q, base_params)
            cols = [c[0].lower() for c in cursor.description]
            rows = cursor.fetchall()

        # ── Step 5: format rows ───────────────────────────────────────────────
        calls = []
        for row in rows:
            rec       = dict(zip(cols, row))
            imei      = str(rec.get('imei', ''))
            ti        = tracker_data.get(imei, {})
            norm      = normalize_call_status(rec.get('call_result'))
            create_dt = rec.get('create_dt')
            call_time = rec.get('call_time')
            calls.append({
                'imei_no':     imei or 'N/A',
                'call_number': rec.get('number') or 'N/A',
                'site_id':     rec.get('site_id') or ti.get('site_id') or 'N/A',
                'alarm_name':  rec.get('msg') or 'No Alarm',
                'create_dt':   create_dt.strftime('%d-%m-%Y %H:%M:%S') if create_dt else '-',
                'call_time':   call_time.strftime('%d-%m-%Y %H:%M:%S') if call_time else '-',
                'call_result': norm,
                'call_try':    rec.get('call_try') or 0,
                'level':       rec.get('level'),
            })

        # ── Step 6: build workbook & stream ──────────────────────────────────
        wb  = _build_workbook(calls, summary, filter_meta, export_type)
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        xlsx_bytes = buf.read()

        if len(xlsx_bytes) < 4 or xlsx_bytes[:2] != b'PK':
            raise ValueError(
                f'Generated file is not valid xlsx (size={len(xlsx_bytes)})'
            )

        date_str = datetime.now().strftime('%Y%m%d_%H%M')
        filename = f'robotic_calls_{export_type}_{date_str}.xlsx'

        resp = HttpResponse(
            xlsx_bytes,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
        resp['Content-Disposition'] = f'attachment; filename="{filename}"'
        resp['Content-Length']      = len(xlsx_bytes)
        resp['Cache-Control']       = 'no-cache, no-store, must-revalidate'
        resp['Pragma']              = 'no-cache'
        resp['Expires']             = '0'
        resp['Content-Encoding']    = 'identity'
        return resp

    except Exception as e:
        import traceback
        traceback.print_exc()
        return HttpResponseServerError(
            f'Export failed: {e}', content_type='text/plain'
        )


# ─────────────────────────────────────────────────────────────────────────────
# VIEW 3 — export_debug_view   (reads from VOICE_DB = fifth_db)
# ─────────────────────────────────────────────────────────────────────────────

@api_view(['GET'])
@permission_classes([AllowAny])
def export_debug_view(request):
    """
    GET /api/robotic-calls/export/debug/

    Diagnostic endpoint — returns JSON with connection/table stats.
    Safe to call; writes no files.  Remove after confirming export works.
    """
    user_data  = request.session.get('user_data')
    user_aid   = request.session.get('user_id')
    user_ctmid = user_data[5] if user_data and len(user_data) > 5 else None
    user_role  = request.session.get('role')

    if not user_aid or not user_ctmid:
        return Response({
            'error': 'not authenticated',
            'user_aid': user_aid,
            'user_ctmid': user_ctmid,
        })

    export_type = request.GET.get('type', 'full')
    date_from   = request.GET.get('date_from', '').strip()
    date_to     = request.GET.get('date_to', '').strip()

    try:
        # ── Tracker count from third_db ───────────────────────────────────────
        with connections[TRACKER_DB].cursor() as cursor:
            if user_role != 'NationalLevel':
                cursor.execute(
                    """SELECT COUNT(*) FROM tpms_tracker_master
                       WHERE ptye = 6 AND ctmid = %s
                       AND %s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5)""",
                    [user_ctmid, user_aid],
                )
            else:
                cursor.execute(
                    'SELECT COUNT(*) FROM tpms_tracker_master WHERE ptye = 6 AND ctmid = %s',
                    [user_ctmid],
                )
            tracker_count = cursor.fetchone()[0]

        # ── Voice table stats from fifth_db ───────────────────────────────────
        with connections[VOICE_DB].cursor() as cursor:          # ← fifth_db
            cursor.execute(f"""
                SELECT
                    COUNT(*)             AS total_all_time,
                    SUM(CASE WHEN DATE(create_dt) = CURDATE() THEN 1 ELSE 0 END) AS today,
                    MIN(create_dt)       AS oldest,
                    MAX(create_dt)       AS newest
                FROM {VOICE_TABLE}
            """)
            r = cursor.fetchone()
            voice_stats = {
                'total_all_time': r[0],
                'today_only':     r[1],
                'oldest_record':  str(r[2]),
                'newest_record':  str(r[3]),
            }

        return Response({
            'status': 'ok',
            'export_type': export_type,
            'user_ctmid':  user_ctmid,
            'user_role':   user_role,
            'tracker_db':  TRACKER_DB,
            'voice_db':    VOICE_DB,
            'voice_table': VOICE_TABLE,
            'tracker_count_for_user':    tracker_count,
            'voice_communication_stats': voice_stats,
            'date_from_param': date_from,
            'date_to_param':   date_to,
            'note': 'full export uses NO date filter — all records for your IMEIs',
        })

    except Exception as e:
        import traceback
        return Response(
            {'error': str(e), 'traceback': traceback.format_exc()},
            status=status.HTTP_500_INTERNAL_SERVER_ERROR,
        )
    
# views.py
from django.shortcuts import render
from django.db.models import Sum, Avg, Max, Min, Count
from django.db.models.functions import TruncDate
from datetime import datetime, timedelta
from .models import RmsEnergyLog

def amf_runhours_report(request):
    # Get filter parameters
    start_date = request.GET.get('start_date')
    end_date = request.GET.get('end_date')
    site_id = request.GET.get('site_id')
    
    # Base queryset
    queryset = RmsEnergyLog.objects.using('second_db').all()
    
    # Apply filters
    if start_date:
        queryset = queryset.filter(updated_dt__gte=start_date)
    if end_date:
        queryset = queryset.filter(updated_dt__lte=end_date)
    if site_id:
        queryset = queryset.filter(site_id=site_id)
    
    # Get detailed logs
    energy_logs = queryset.select_related().order_by('-updated_dt')[:100]
    
    # Calculate summary statistics
    summary = queryset.aggregate(
        total_mains_hours=Sum('mains_total_run_hours'),
        total_dg_hours=Sum('dg_run_hours'),
        total_solar_hours=Sum('solar_run_hours'),
        total_bts_hours=Sum('bts_total_run_hours'),
        avg_mains_hours=Avg('mains_total_run_hours'),
        avg_dg_hours=Avg('dg_run_hours'),
        total_sites=Count('site_id', distinct=True),
        total_solar_energy=Sum('solar_energy')
    )
    
    # Site-wise summary
    site_summary = queryset.values('site_id', 'site_name').annotate(
        total_mains=Sum('mains_total_run_hours'),
        total_dg=Sum('dg_run_hours'),
        total_solar=Sum('solar_run_hours'),
        total_bts=Sum('bts_total_run_hours'),
        last_updated=Max('updated_dt')
    ).order_by('-total_mains')
    
    # Daily trend data
    daily_trend = queryset.annotate(
        date=TruncDate('updated_dt')
    ).values('date').annotate(
        mains_hours=Sum('mains_total_run_hours'),
        dg_hours=Sum('dg_run_hours'),
        solar_hours=Sum('solar_run_hours')
    ).order_by('date')
    
    # Get unique sites for filter dropdown
    sites = RmsEnergyLog.objects.using('second_db').values(
        'site_id', 'site_name'
    ).distinct().order_by('site_name')
    
    context = {
        'energy_logs': energy_logs,
        'summary': summary,
        'site_summary': site_summary,
        'daily_trend': daily_trend,
        'sites': sites,
        'filters': {
            'start_date': start_date,
            'end_date': end_date,
            'site_id': site_id
        }
    }
    
    return render(request, 'reports/amf_runhours_report.html', context)

from django.shortcuts import render
from django.db import connections
from django.http import JsonResponse
from datetime import datetime, timedelta
import json


def dcem_monthly_comparison_report(request):
    """
    Generate DCEM Energy Meter Comparison Report comparing TWO date ranges for a single IMEI.
    Compares current period vs previous period for specified IMEI.

    FIX APPLIED: Data age-based table selection now correctly uses `sn_event` for the
    most recent data (0-5 days old), instead of `ti_event`, which was empty/stale.

    - sn_event: 0-5 days old data (current/recent)   <-- FIXED (was ti_event)
    - ti_event_back: 6-60 days old data (medium-term)
    - ti_event_back_back: 61+ days old data (long-term archive)

    UPDATED: Now provides OPERATOR-WISE consumption data for charts instead of total consumption.

    SUPPORTS TWO MODES:
    1. Explicit date ranges: Provide all date parameters (current_start_date, current_end_date, previous_start_date, previous_end_date)
    2. Auto monthly ranges: Provide only imei, current_year, current_month - auto-calculates full month ranges

    Parameters expected:
    - imei: Single IMEI number
    - current_year, current_month: For current period reference
    - current_start_date, current_end_date: (Optional) Current period date range
    - previous_start_date, previous_end_date: (Optional) Previous period date range

    If date ranges are not provided, the function will:
    - Set current period to the full month specified by current_year and current_month
    - Set previous period to the full previous month

    Enhanced with proper multi-table data merging for complete date range coverage.
    NOW INCLUDES: Channel names from rms_site_inc_data (operator mapping)
    WITH FIBER SUPPORT: Fiber operators are included in calculations but not counted as separate operators
    NOTE: Only uses Channels 1-4 (Channel 5 completely removed)
    """
    try:
        # ===================================================================
        # PART 1: Get parameters and validate input
        # ===================================================================

        def is_non_bts_operator(operator_name):
            """Check if operator is non-BTS and should be excluded from calculations"""
            if not operator_name:
                return False
            operator_name_clean = str(operator_name).upper().strip()
            return operator_name_clean == 'NON BTS OPERATOR (TCL)' or operator_name_clean == 'OP'

        def is_fiber_operator(operator_name):
            """Check if operator name represents a fiber connection"""
            if not operator_name:
                return False
            return str(operator_name).upper().strip().endswith('_FIBER')

        def get_parent_operator_from_fiber(fiber_name):
            """Extract parent operator name from fiber name (e.g., 'VI_FIBER' -> 'VI')"""
            if not fiber_name:
                return None
            fiber_name = str(fiber_name).upper().strip()
            if fiber_name.endswith('_FIBER'):
                return fiber_name.replace('_FIBER', '')
            return None

        # Get single IMEI
        imei = request.GET.get('imei', '').strip()

        # Get date range parameters
        current_year = request.GET.get('current_year', str(datetime.now().year))
        current_month = request.GET.get('current_month', str(datetime.now().month))
        current_start_date = request.GET.get('current_start_date', '')
        current_end_date = request.GET.get('current_end_date', '')
        previous_start_date = request.GET.get('previous_start_date', '')
        previous_end_date = request.GET.get('previous_end_date', '')

        export_format = request.GET.get('export', '')
        site_name = request.GET.get('site_name', '').strip()

        # Convert to integers for reference
        current_year = int(current_year)
        current_month = int(current_month)

        # ===================================================================
        # NEW: Auto-calculate date ranges if not provided
        # ===================================================================

        auto_date_mode = False

        if not all([current_start_date, current_end_date, previous_start_date, previous_end_date]):
            # Auto-calculate mode: Use month ranges up to today
            auto_date_mode = True

            from calendar import monthrange

            # Calculate current period (from month start to today or month end, whichever is earlier)
            current_start = datetime(current_year, current_month, 1)

            # Check if the requested month is the current month or in the past
            today = datetime.now()

            if current_year == today.year and current_month == today.month:
                # Current month - use today's date as end date
                current_end = datetime(today.year, today.month, today.day, 23, 59, 59)
            elif datetime(current_year, current_month, 1) > today:
                # Future month requested - use today as end date
                current_end = datetime(today.year, today.month, today.day, 23, 59, 59)
            else:
                # Past month - use full month
                last_day_current = monthrange(current_year, current_month)[1]
                current_end = datetime(current_year, current_month, last_day_current, 23, 59, 59)

            # Calculate previous period (full previous month)
            if current_month == 1:
                previous_year = current_year - 1
                previous_month = 12
            else:
                previous_year = current_year
                previous_month = current_month - 1

            previous_start = datetime(previous_year, previous_month, 1)
            last_day_previous = monthrange(previous_year, previous_month)[1]
            previous_end = datetime(previous_year, previous_month, last_day_previous, 23, 59, 59)

            # Convert to string format for consistency
            current_start_date = current_start.strftime('%Y-%m-%d')
            current_end_date = current_end.strftime('%Y-%m-%d')
            previous_start_date = previous_start.strftime('%Y-%m-%d')
            previous_end_date = previous_end.strftime('%Y-%m-%d')

            print(f"Auto-calculated date ranges:")
            print(f"  Current: {current_start_date} to {current_end_date}")
            print(f"  Previous: {previous_start_date} to {previous_end_date}")

        print(f"Processing comparison request - IMEI: {imei}")
        print(f"Current Period: {current_start_date} to {current_end_date}")
        print(f"Previous Period: {previous_start_date} to {previous_end_date}")

        # Validate IMEI input
        if not imei:
            context = {
                'comparison_data': [],
                'total_records': 0,
                'imei': '',
                'info_message': 'Please enter an IMEI number to generate the comparison report.',
                'current_avg_voltage': 0,
                'current_total_consumption': 0,
                'current_avg_current': 0,
                'current_avg_power': 0,
                'current_max_voltage': 0,
                'current_min_voltage': 0,
                'current_total_hours': 0,
                'current_operator_count': 0,
                'previous_avg_voltage': 0,
                'previous_total_consumption': 0,
                'previous_avg_current': 0,
                'previous_avg_power': 0,
                'previous_max_voltage': 0,
                'previous_min_voltage': 0,
                'previous_total_hours': 0,
                'previous_operator_count': 0,
                'current_start_date': '',
                'current_end_date': '',
                'previous_start_date': '',
                'previous_end_date': '',
                # NEW: Operator-wise consumption data
                'current_operator_consumption': {},
                'previous_operator_consumption': {},
            }
            return render(request, 'dcem_comparison.html', context)

        # Parse date strings
        try:
            current_start = datetime.strptime(current_start_date, '%Y-%m-%d')
            current_end = datetime.strptime(current_end_date, '%Y-%m-%d')
            previous_start = datetime.strptime(previous_start_date, '%Y-%m-%d')
            previous_end = datetime.strptime(previous_end_date, '%Y-%m-%d')
        except ValueError as e:
            context = {
                'comparison_data': [],
                'total_records': 0,
                'imei': imei,
                'error_message': f'Invalid date format. Please use YYYY-MM-DD format. Error: {str(e)}',
                'current_start_date': current_start_date,
                'current_end_date': current_end_date,
                'previous_start_date': previous_start_date,
                'previous_end_date': previous_end_date,
                'current_avg_voltage': 0,
                'current_total_consumption': 0,
                'current_avg_current': 0,
                'current_avg_power': 0,
                'current_max_voltage': 0,
                'current_min_voltage': 0,
                'current_total_hours': 0,
                'current_operator_count': 0,
                'previous_avg_voltage': 0,
                'previous_total_consumption': 0,
                'previous_avg_current': 0,
                'previous_avg_power': 0,
                'previous_max_voltage': 0,
                'previous_min_voltage': 0,
                'previous_total_hours': 0,
                'previous_operator_count': 0,
                # NEW: Operator-wise consumption data
                'current_operator_consumption': {},
                'previous_operator_consumption': {},
            }
            return render(request, 'dcem_comparison.html', context)

        # Ensure end dates are at end of day
        current_end = current_end.replace(hour=23, minute=59, second=59)
        previous_end = previous_end.replace(hour=23, minute=59, second=59)

        # Define the two periods to compare
        periods = [
            {
                'name': 'Current Period',
                'start_date': current_start,
                'end_date': current_end,
                'year': current_year,
                'month': current_month,
                'key': 'current'
            },
            {
                'name': 'Previous Period',
                'start_date': previous_start,
                'end_date': previous_end,
                'year': previous_start.year,
                'month': previous_start.month,
                'key': 'previous'
            }
        ]

        print(f"Comparing 2 periods for IMEI: {imei}")
        for period in periods:
            print(f"  - {period['name']}: {period['start_date'].date()} to {period['end_date'].date()}")

        # ===================================================================
        # PART 2: Fetch operator/channel mapping from rms_site_inc_data WITH FIBER SUPPORT
        # ===================================================================

        operator_mapping = {}

        with connections['default'].cursor() as cursor:
            operator_query = """
                SELECT
                    imei_number,
                    Operator_1_Name,
                    DCEM_Channel_Number_for_operator_1,
                    Technology_for_Operator_1,
                    Operator_2_Name,
                    DCEM_Channel_Number_for_operator_2,
                    Technology_for_Operator_2,
                    Operator_3_Name,
                    DCEM_Channel_Number_for_operator_3,
                    Technology_for_Operator_3,
                    Operator_4_Name,
                    DCEM_Channel_Number_for_operator_4,
                    Technology_for_Operator_4
                FROM rms_site_inc_data
                WHERE imei_number = %s
            """
            cursor.execute(operator_query, [imei])
            rows = cursor.fetchall()
            print(f"Found {len(rows)} operator mappings for IMEI {imei}")

            for row in rows:
                if not row[0]:
                    continue

                imei_str = str(row[0]).strip()
                operator_mapping[imei_str] = {
                    'channel_names': {
                        1: 'Channel 1',
                        2: 'Channel 2',
                        3: 'Channel 3',
                        4: 'Channel 4'
                    },
                    'operator_names': {},
                    'operator_info': {},
                    'fiber_mappings': {},
                    'channel_to_operator': {}  # NEW: Map channel number to operator name
                }

                # Process all 4 operators WITH FIBER SUPPORT
                for i in range(4):
                    base_idx = 1 + (i * 3)
                    op_name = row[base_idx]
                    op_channel = row[base_idx + 1]
                    op_tech = row[base_idx + 2]

                    if op_name:
                        operator_name = str(op_name).upper().strip()
                        if not operator_name or operator_name == 'NONE' or operator_name == 'NULL':
                            continue

                        try:
                            channel_num = None
                            if op_channel:
                                if isinstance(op_channel, (int, float)):
                                    channel_num = int(op_channel)
                                else:
                                    import re
                                    match = re.search(r'\d+', str(op_channel))
                                    if match:
                                        channel_num = int(match.group())

                            if channel_num and 1 <= channel_num <= 4:
                                if is_fiber_operator(operator_name):
                                    parent_operator = get_parent_operator_from_fiber(operator_name)
                                    if parent_operator:
                                        operator_mapping[imei_str]['fiber_mappings'][operator_name] = {
                                            'parent_operator': parent_operator,
                                            'channel': channel_num,
                                            'technology': op_tech or 'FIBER'
                                        }

                                operator_mapping[imei_str]['channel_names'][channel_num] = operator_name
                                operator_mapping[imei_str]['channel_to_operator'][channel_num] = operator_name  # NEW

                                if operator_name not in operator_mapping[imei_str]['operator_names']:
                                    operator_mapping[imei_str]['operator_names'][operator_name] = []
                                    operator_mapping[imei_str]['operator_info'][operator_name] = {
                                        'channels': [],
                                        'technology': op_tech or 'N/A',
                                        'is_fiber': is_fiber_operator(operator_name)
                                    }

                                operator_mapping[imei_str]['operator_names'][operator_name].append(channel_num)
                                operator_mapping[imei_str]['operator_info'][operator_name]['channels'].append(channel_num)

                        except (ValueError, TypeError) as e:
                            print(f"Error processing operator {i+1} for IMEI {imei}: {e}")
                            continue

        print(f"Loaded operator mapping for IMEI: {imei}")

        # ===================================================================
        # PART 3: Process each period and collect data
        # ===================================================================

        all_period_data = []

        for period_info in periods:
            period_name = period_info['name']
            period_key = period_info['key']
            start_date = period_info['start_date']
            end_date = period_info['end_date']
            year = period_info['year']
            month = period_info['month']

            print(f"\n{'='*80}")
            print(f"Processing Period: {period_name} ({start_date.date()} to {end_date.date()})")
            print(f"{'='*80}\n")

            # Calculate data age for intelligent table selection
            today = datetime.now().date()
            period_start_date = start_date.date()
            period_end_date = end_date.date()

            days_since_period_start = (today - period_start_date).days
            days_since_period_end = (today - period_end_date).days

            print(f"Data age analysis - Period: {period_start_date} to {period_end_date}")
            print(f"Days since start: {days_since_period_start}, Days since end: {days_since_period_end}")

            # FIXED: 3-Tier Table Selection Logic
            # sn_event holds the most recent / actively-written rows (0-5 days old).
            # ti_event was pointing at an empty/stale table and has been replaced.
            tables_to_query = []

            # Tier 1: Current data (0-5 days old)  -- FIXED: was 'ti_event'
            if days_since_period_end <= 5 or days_since_period_start <= 5:
                tables_to_query.append('sn_event')

            # Tier 2: Medium-term data (6-60 days old)
            if (days_since_period_start <= 60 and days_since_period_end >= 6) or \
               (days_since_period_start >= 6 and days_since_period_start <= 60) or \
               (days_since_period_end >= 6 and days_since_period_end <= 60):
                tables_to_query.append('ti_event_back')

            # Tier 3: Long-term archive (61+ days old)
            if days_since_period_start > 60 or (days_since_period_end > 60):
                tables_to_query.append('ti_event_back_back')

            # Ensure complete coverage
            if len(tables_to_query) == 1:
                if 'sn_event' in tables_to_query and days_since_period_start > 5:
                    if days_since_period_start <= 60:
                        tables_to_query.append('ti_event_back')
                    else:
                        tables_to_query.append('ti_event_back_back')

                elif 'ti_event_back' in tables_to_query:
                    if days_since_period_end <= 5:
                        tables_to_query.append('sn_event')
                    if days_since_period_start > 60:
                        tables_to_query.append('ti_event_back_back')

            # Fallback  -- FIXED: was 'ti_event'
            if not tables_to_query:
                if days_since_period_start <= 5:
                    tables_to_query = ['sn_event']
                elif days_since_period_start <= 60:
                    tables_to_query = ['ti_event_back']
                else:
                    tables_to_query = ['ti_event_back_back']

            # Remove duplicates
            tables_to_query = list(dict.fromkeys(tables_to_query))

            print(f"Selected tables: {tables_to_query}")

            # ===================================================================
            # PART 4: Calculate CURRENT statistics for this period (WITH FIBER SUPPORT)
            # ===================================================================

            print(f"Calculating current statistics for {period_name}")

            all_current_rows = []

            for table_name in tables_to_query:
                per_imei_current_query = f'''
                    SELECT
                        imei,
                        AVG(NULLIF(idc1, 0)) as avg_cur1,
                        AVG(NULLIF(idc2, 0)) as avg_cur2,
                        AVG(NULLIF(idc3, 0)) as avg_cur3,
                        AVG(NULLIF(idc4, 0)) as avg_cur4,
                        MAX(idc1) as max_cur1,
                        MAX(idc2) as max_cur2,
                        MAX(idc3) as max_cur3,
                        MAX(idc4) as max_cur4,
                        MIN(NULLIF(idc1, 0)) AS min_cur1,
                        MIN(NULLIF(idc2, 0)) AS min_cur2,
                        MIN(NULLIF(idc3, 0)) AS min_cur3,
                        MIN(NULLIF(idc4, 0)) AS min_cur4
                    FROM {table_name}
                    WHERE imei = %s
                    AND created_dt BETWEEN %s AND %s
                    AND (
                        idc1 IS NOT NULL OR idc2 IS NOT NULL
                        OR idc3 IS NOT NULL OR idc4 IS NOT NULL
                    )
                    GROUP BY imei
                '''

                current_params = [
                    imei,
                    start_date.strftime('%Y-%m-%d 00:00:00'),
                    end_date.strftime('%Y-%m-%d 23:59:59')
                ]

                # sn_event lives on a separate DB connection (fifth_db); the
                # older/archive tables (ti_event_back, ti_event_back_back) stay on third_db
                db_alias = 'fifth_db' if table_name == 'sn_event' else 'third_db'

                try:
                    with connections[db_alias].cursor() as cursor:
                        cursor.execute(per_imei_current_query, current_params)
                        table_current_rows = cursor.fetchall()
                        all_current_rows.extend(table_current_rows)
                except Exception as table_error:
                    print(f"Error querying {table_name} on '{db_alias}' for current stats: {str(table_error)}")
                    continue

            # Merge current data
            imei_current_dict = {}
            for row in all_current_rows:
                imei_val = str(row[0]).strip() if row[0] else "N/A"
                if imei_val not in imei_current_dict:
                    imei_current_dict[imei_val] = {
                        'avg_cur1': [], 'avg_cur2': [], 'avg_cur3': [], 'avg_cur4': [],
                        'max_cur1': [], 'max_cur2': [], 'max_cur3': [], 'max_cur4': [],
                        'min_cur1': [], 'min_cur2': [], 'min_cur3': [], 'min_cur4': []
                    }

                imei_current_dict[imei_val]['avg_cur1'].append(float(row[1] or 0))
                imei_current_dict[imei_val]['avg_cur2'].append(float(row[2] or 0))
                imei_current_dict[imei_val]['avg_cur3'].append(float(row[3] or 0))
                imei_current_dict[imei_val]['avg_cur4'].append(float(row[4] or 0))
                imei_current_dict[imei_val]['max_cur1'].append(float(row[5] or 0))
                imei_current_dict[imei_val]['max_cur2'].append(float(row[6] or 0))
                imei_current_dict[imei_val]['max_cur3'].append(float(row[7] or 0))
                imei_current_dict[imei_val]['max_cur4'].append(float(row[8] or 0))
                imei_current_dict[imei_val]['min_cur1'].append(float(row[9] or 0))
                imei_current_dict[imei_val]['min_cur2'].append(float(row[10] or 0))
                imei_current_dict[imei_val]['min_cur3'].append(float(row[11] or 0))
                imei_current_dict[imei_val]['min_cur4'].append(float(row[12] or 0))

            # Calculate final current statistics
            per_imei_currents = {}

            for imei_val, currents in imei_current_dict.items():
                per_imei_currents[imei_val] = {
                    'avg_cur1': round(sum(currents['avg_cur1']) / len(currents['avg_cur1']), 2) if currents['avg_cur1'] else 0,
                    'avg_cur2': round(sum(currents['avg_cur2']) / len(currents['avg_cur2']), 2) if currents['avg_cur2'] else 0,
                    'avg_cur3': round(sum(currents['avg_cur3']) / len(currents['avg_cur3']), 2) if currents['avg_cur3'] else 0,
                    'avg_cur4': round(sum(currents['avg_cur4']) / len(currents['avg_cur4']), 2) if currents['avg_cur4'] else 0,
                    'max_cur1': round(max(currents['max_cur1']), 2) if currents['max_cur1'] else 0,
                    'max_cur2': round(max(currents['max_cur2']), 2) if currents['max_cur2'] else 0,
                    'max_cur3': round(max(currents['max_cur3']), 2) if currents['max_cur3'] else 0,
                    'max_cur4': round(max(currents['max_cur4']), 2) if currents['max_cur4'] else 0,
                    'min_cur1': round(min([x for x in currents['min_cur1'] if x > 0]), 2) if [x for x in currents['min_cur1'] if x > 0] else 0,
                    'min_cur2': round(min([x for x in currents['min_cur2'] if x > 0]), 2) if [x for x in currents['min_cur2'] if x > 0] else 0,
                    'min_cur3': round(min([x for x in currents['min_cur3'] if x > 0]), 2) if [x for x in currents['min_cur3'] if x > 0] else 0,
                    'min_cur4': round(min([x for x in currents['min_cur4'] if x > 0]), 2) if [x for x in currents['min_cur4'] if x > 0] else 0,
                }

                # Calculate total average current (SUM, fiber-aware)
                imei_operators = operator_mapping.get(imei_val, {})
                operator_names_dict = imei_operators.get('operator_names', {})

                active_currents = []

                for channel in range(1, 5):
                    operator_for_channel = None
                    for op_name, channels in operator_names_dict.items():
                        if channel in channels:
                            operator_for_channel = op_name
                            break

                    curr_value = per_imei_currents[imei_val][f'avg_cur{channel}']

                    if curr_value > 0:
                        if not operator_for_channel or not is_non_bts_operator(operator_for_channel):
                            active_currents.append(curr_value)

                per_imei_currents[imei_val]['total_avgCurr'] = round(sum(active_currents), 2) if active_currents else 0

                # Calculate overall max/min current
                max_currents = []
                min_values = []
                for channel in range(1, 5):
                    operator_for_channel = None
                    for op_name, channels in operator_names_dict.items():
                        if channel in channels:
                            operator_for_channel = op_name
                            break

                    max_val = per_imei_currents[imei_val][f'max_cur{channel}']
                    min_val = per_imei_currents[imei_val][f'min_cur{channel}']

                    if max_val > 0:
                        if not operator_for_channel or not is_non_bts_operator(operator_for_channel):
                            max_currents.append(max_val)

                    if min_val > 0:
                        if not operator_for_channel or not is_non_bts_operator(operator_for_channel):
                            min_values.append(min_val)

                per_imei_currents[imei_val]['overall_max_curr'] = round(sum(max_currents), 2) if max_currents else 0
                per_imei_currents[imei_val]['overall_min_curr'] = round(sum(min_values), 2) if min_values else 0

            # ===================================================================
            # PART 5: Calculate LOAD for this period (WITH FIBER SUPPORT + OPERATOR-WISE)
            # ===================================================================

            print(f"Calculating load for {period_name}")

            all_load_rows = []

            for table_name in tables_to_query:
                load_readings_query = f'''
                    SELECT
                        imei,
                        MIN(created_dt) AS start_time,
                        MAX(created_dt) AS end_time,
                        MIN(kwh1) AS start_operator1,
                        MAX(kwh1) AS end_operator1,
                        MIN(kwh2) AS start_operator2,
                        MAX(kwh2) AS end_operator2,
                        MIN(kwh3) AS start_operator3,
                        MAX(kwh3) AS end_operator3,
                        MIN(kwh4) AS start_operator4,
                        MAX(kwh4) AS end_operator4
                    FROM {table_name}
                    WHERE imei = %s
                        AND created_dt BETWEEN %s AND %s
                        AND (
                            (kwh1 IS NOT NULL AND kwh1 > 0)
                            OR (kwh2 IS NOT NULL AND kwh2 > 0)
                            OR (kwh3 IS NOT NULL AND kwh3 > 0)
                            OR (kwh4 IS NOT NULL AND kwh4 > 0)
                        )
                    GROUP BY imei
                '''

                load_params = [
                    imei,
                    start_date.strftime('%Y-%m-%d 00:00:00'),
                    end_date.strftime('%Y-%m-%d 23:59:59')
                ]

                db_alias = 'fifth_db' if table_name == 'sn_event' else 'third_db'

                try:
                    with connections[db_alias].cursor() as cursor:
                        cursor.execute(load_readings_query, load_params)
                        table_load_rows = cursor.fetchall()
                        all_load_rows.extend(table_load_rows)
                except Exception as table_error:
                    print(f"Error querying {table_name} on '{db_alias}' for load data: {str(table_error)}")
                    continue

            # Merge load data
            imei_load_dict = {}

            for row in all_load_rows:
                imei_val = str(row[0]).strip() if row[0] else "N/A"

                if imei_val not in imei_load_dict:
                    imei_load_dict[imei_val] = {
                        'start_times': [],
                        'end_times': [],
                        'start_operator1': [],
                        'end_operator1': [],
                        'start_operator2': [],
                        'end_operator2': [],
                        'start_operator3': [],
                        'end_operator3': [],
                        'start_operator4': [],
                        'end_operator4': []
                    }

                imei_load_dict[imei_val]['start_times'].append(row[1])
                imei_load_dict[imei_val]['end_times'].append(row[2])
                imei_load_dict[imei_val]['start_operator1'].append(float(row[3] or 0))
                imei_load_dict[imei_val]['end_operator1'].append(float(row[4] or 0))
                imei_load_dict[imei_val]['start_operator2'].append(float(row[5] or 0))
                imei_load_dict[imei_val]['end_operator2'].append(float(row[6] or 0))
                imei_load_dict[imei_val]['start_operator3'].append(float(row[7] or 0))
                imei_load_dict[imei_val]['end_operator3'].append(float(row[8] or 0))
                imei_load_dict[imei_val]['start_operator4'].append(float(row[9] or 0))
                imei_load_dict[imei_val]['end_operator4'].append(float(row[10] or 0))

            # Calculate final load values (fiber-aware + OPERATOR-WISE)
            per_imei_loads = {}
            per_imei_operator_consumption = {}  # NEW: Track operator-wise consumption

            for imei_val, data in imei_load_dict.items():
                start_time = min(data['start_times']) if data['start_times'] else None
                end_time = max(data['end_times']) if data['end_times'] else None

                start_operator1_list = [x for x in data['start_operator1'] if x > 0]
                start_operator2_list = [x for x in data['start_operator2'] if x > 0]
                start_operator3_list = [x for x in data['start_operator3'] if x > 0]
                start_operator4_list = [x for x in data['start_operator4'] if x > 0]

                start_operator1 = min(start_operator1_list) if start_operator1_list else 0
                end_operator1 = max(data['end_operator1']) if data['end_operator1'] else 0
                start_operator2 = min(start_operator2_list) if start_operator2_list else 0
                end_operator2 = max(data['end_operator2']) if data['end_operator2'] else 0
                start_operator3 = min(start_operator3_list) if start_operator3_list else 0
                end_operator3 = max(data['end_operator3']) if data['end_operator3'] else 0
                start_operator4 = min(start_operator4_list) if start_operator4_list else 0
                end_operator4 = max(data['end_operator4']) if data['end_operator4'] else 0

                if start_time and end_time:
                    time_diff = end_time - start_time
                    total_hours = time_diff.total_seconds() / 3600
                else:
                    total_hours = 0

                # Get channel names and operator mapping
                imei_operators = operator_mapping.get(imei_val, {})
                channel_to_operator = imei_operators.get('channel_to_operator', {})

                operator_for_ch1 = channel_to_operator.get(1, 'Channel 1')
                operator_for_ch2 = channel_to_operator.get(2, 'Channel 2')
                operator_for_ch3 = channel_to_operator.get(3, 'Channel 3')
                operator_for_ch4 = channel_to_operator.get(4, 'Channel 4')

                # Calculate consumption per channel
                operator1_consumption = (end_operator1 - start_operator1) if not is_non_bts_operator(operator_for_ch1) else 0
                operator2_consumption = (end_operator2 - start_operator2) if not is_non_bts_operator(operator_for_ch2) else 0
                operator3_consumption = (end_operator3 - start_operator3) if not is_non_bts_operator(operator_for_ch3) else 0
                operator4_consumption = (end_operator4 - start_operator4) if not is_non_bts_operator(operator_for_ch4) else 0

                # NEW: Store operator-wise consumption with fiber awareness
                operator_consumption_map = {}

                # Channel 1
                if operator1_consumption > 0:
                    base_operator = operator_for_ch1
                    if is_fiber_operator(base_operator):
                        parent_op = get_parent_operator_from_fiber(base_operator)
                        if parent_op:
                            if parent_op not in operator_consumption_map:
                                operator_consumption_map[parent_op] = 0
                            operator_consumption_map[parent_op] += operator1_consumption
                    else:
                        if base_operator not in operator_consumption_map:
                            operator_consumption_map[base_operator] = 0
                        operator_consumption_map[base_operator] += operator1_consumption

                # Channel 2
                if operator2_consumption > 0:
                    base_operator = operator_for_ch2
                    if is_fiber_operator(base_operator):
                        parent_op = get_parent_operator_from_fiber(base_operator)
                        if parent_op:
                            if parent_op not in operator_consumption_map:
                                operator_consumption_map[parent_op] = 0
                            operator_consumption_map[parent_op] += operator2_consumption
                    else:
                        if base_operator not in operator_consumption_map:
                            operator_consumption_map[base_operator] = 0
                        operator_consumption_map[base_operator] += operator2_consumption

                # Channel 3
                if operator3_consumption > 0:
                    base_operator = operator_for_ch3
                    if is_fiber_operator(base_operator):
                        parent_op = get_parent_operator_from_fiber(base_operator)
                        if parent_op:
                            if parent_op not in operator_consumption_map:
                                operator_consumption_map[parent_op] = 0
                            operator_consumption_map[parent_op] += operator3_consumption
                    else:
                        if base_operator not in operator_consumption_map:
                            operator_consumption_map[base_operator] = 0
                        operator_consumption_map[base_operator] += operator3_consumption

                # Channel 4
                if operator4_consumption > 0:
                    base_operator = operator_for_ch4
                    if is_fiber_operator(base_operator):
                        parent_op = get_parent_operator_from_fiber(base_operator)
                        if parent_op:
                            if parent_op not in operator_consumption_map:
                                operator_consumption_map[parent_op] = 0
                            operator_consumption_map[parent_op] += operator4_consumption
                    else:
                        if base_operator not in operator_consumption_map:
                            operator_consumption_map[base_operator] = 0
                        operator_consumption_map[base_operator] += operator4_consumption

                # Round operator consumption values
                for op_name in operator_consumption_map:
                    operator_consumption_map[op_name] = round(operator_consumption_map[op_name], 2)

                per_imei_operator_consumption[imei_val] = operator_consumption_map

                # Calculate total consumption
                total_kwh_consumed = operator1_consumption + operator2_consumption + operator3_consumption + operator4_consumption

                # Count actual operators (excluding fiber and non-BTS)
                actual_operator_count = 0
                imei_op_names = operator_mapping.get(imei_val, {}).get('operator_names', {})
                for op_name in imei_op_names.keys():
                    if not is_fiber_operator(op_name) and not is_non_bts_operator(op_name):
                        actual_operator_count += 1

                # Calculate average load per site
                if total_hours > 0 and actual_operator_count > 0:
                    avg_load_per_site = total_kwh_consumed / total_hours / actual_operator_count
                else:
                    avg_load_per_site = 0

                per_imei_loads[imei_val] = {
                    'total_kwh_consumed': float(f"{total_kwh_consumed:.2f}"),
                    'avg_load_per_site': round(avg_load_per_site, 2),
                    'total_hours': round(total_hours, 2),
                    'actual_operator_count': actual_operator_count
                }

            # ===================================================================
            # PART 6: Calculate VOLTAGE statistics for this period
            # ===================================================================

            print(f"Calculating voltage statistics for {period_name}")

            all_voltage_rows = []

            for table_name in tables_to_query:
                per_imei_voltage_query = f'''
                    SELECT
                        imei,
                        ROUND(AVG(NULLIF(volt, 0)), 2) AS avg_volt,
                        MIN(NULLIF(volt, 0)) AS min_volt,
                        MAX(NULLIF(volt, 0)) AS max_volt
                    FROM {table_name}
                    WHERE imei = %s
                      AND created_dt BETWEEN %s AND %s
                      AND volt IS NOT NULL
                      AND volt > 0
                    GROUP BY imei
                '''

                voltage_params = [
                    imei,
                    start_date.strftime('%Y-%m-%d 00:00:00'),
                    end_date.strftime('%Y-%m-%d 23:59:59')
                ]

                db_alias = 'fifth_db' if table_name == 'sn_event' else 'third_db'

                try:
                    with connections[db_alias].cursor() as cursor:
                        cursor.execute(per_imei_voltage_query, voltage_params)
                        table_voltage_rows = cursor.fetchall()
                        all_voltage_rows.extend(table_voltage_rows)
                except Exception as table_error:
                    print(f"Error querying {table_name} on '{db_alias}' for voltage stats: {str(table_error)}")
                    continue

            # Merge voltage data
            imei_voltage_dict = {}
            for row in all_voltage_rows:
                imei_val = str(row[0]).strip() if row[0] else "N/A"
                if imei_val not in imei_voltage_dict:
                    imei_voltage_dict[imei_val] = {
                        'avg_volt': [],
                        'min_volt': [],
                        'max_volt': []
                    }

                imei_voltage_dict[imei_val]['avg_volt'].append(float(row[1] or 0))
                imei_voltage_dict[imei_val]['min_volt'].append(float(row[2] or 0))
                imei_voltage_dict[imei_val]['max_volt'].append(float(row[3] or 0))

            # Calculate final voltage statistics
            per_imei_voltages = {}
            for imei_val, voltages in imei_voltage_dict.items():
                per_imei_voltages[imei_val] = {
                    'avg_volt': round(sum(voltages['avg_volt']) / len(voltages['avg_volt']), 2) if voltages['avg_volt'] else 0,
                    'min_volt': round(min([v for v in voltages['min_volt'] if v > 0]), 2) if [v for v in voltages['min_volt'] if v > 0] else 0,
                    'max_volt': round(max(voltages['max_volt']), 2) if voltages['max_volt'] else 0
                }

            # ===================================================================
            # PART 7: Calculate POWER for this period (WITH FIBER SUPPORT)
            # ===================================================================

            print(f"Calculating power for {period_name}")

            DEFAULT_VOLTAGE = 48
            per_imei_power = {}

            if imei in per_imei_currents:
                voltage = per_imei_voltages.get(imei, {}).get('avg_volt', DEFAULT_VOLTAGE)
                if voltage <= 0:
                    voltage = DEFAULT_VOLTAGE

                # Get channel-level average currents
                channel_averages = {
                    'avg_cur1': per_imei_currents[imei].get('avg_cur1', 0),
                    'avg_cur2': per_imei_currents[imei].get('avg_cur2', 0),
                    'avg_cur3': per_imei_currents[imei].get('avg_cur3', 0),
                    'avg_cur4': per_imei_currents[imei].get('avg_cur4', 0),
                }

                # Get operator mapping
                imei_operators = operator_mapping.get(imei, {})
                operator_names_dict = imei_operators.get('operator_names', {})

                # Calculate site average current (SUM of active channel currents)
                active_currents = []

                for channel_num in range(1, 5):
                    operator_name = None
                    for op_name, channels in operator_names_dict.items():
                        if channel_num in channels:
                            operator_name = op_name
                            break

                    curr_value = channel_averages.get(f'avg_cur{channel_num}', 0)

                    if curr_value > 0:
                        if not operator_name or (not is_non_bts_operator(operator_name)):
                            active_currents.append(curr_value)

                site_avg_current = round(sum(active_currents), 2) if active_currents else 0

                # Calculate site average power (W)
                site_avg_power = round(site_avg_current * voltage, 2)

                # Get actual operator count
                actual_operator_count = per_imei_loads.get(imei, {}).get('actual_operator_count', 0)

                per_imei_power[imei] = {
                    'site_avg_current': site_avg_current,
                    'site_avg_power': site_avg_power,
                    'voltage': round(voltage, 2),
                    'actual_operator_count': actual_operator_count
                }

            # ===================================================================
            # PART 8: Aggregate period data (WITH OPERATOR-WISE CONSUMPTION)
            # ===================================================================

            period_data = {
                'period_name': period_name,
                'period_key': period_key,
                'year': year,
                'month': month,
                'start_date': start_date.strftime('%Y-%m-%d'),
                'end_date': end_date.strftime('%Y-%m-%d'),
                'imei_data': {},
                'operator_consumption': {}  # NEW: Store operator-wise consumption
            }

            # Get total consumption
            total_consumption = per_imei_loads.get(imei, {}).get('total_kwh_consumed', 0)

            # Get average voltage
            avg_voltage = per_imei_voltages.get(imei, {}).get('avg_volt', 0)
            max_voltage = per_imei_voltages.get(imei, {}).get('max_volt', 0)
            min_voltage = per_imei_voltages.get(imei, {}).get('min_volt', 0)

            # Get average current
            avg_current = per_imei_currents.get(imei, {}).get('total_avgCurr', 0)

            # Get average power (convert to kW)
            avg_power = per_imei_power.get(imei, {}).get('site_avg_power', 0) / 1000

            # NEW: Get operator-wise consumption
            operator_consumption = per_imei_operator_consumption.get(imei, {})

            period_data['imei_data'][imei] = {
                'total_consumption': total_consumption,
                'avg_voltage': avg_voltage,
                'max_voltage': max_voltage,
                'min_voltage': min_voltage,
                'avg_current': avg_current,
                'avg_power': avg_power,
                'avg_load': per_imei_loads.get(imei, {}).get('avg_load_per_site', 0),
                'total_hours': per_imei_loads.get(imei, {}).get('total_hours', 0),
                'operator_count': per_imei_loads.get(imei, {}).get('actual_operator_count', 0)
            }

            period_data['operator_consumption'][imei] = operator_consumption

            all_period_data.append(period_data)

        # ===================================================================
        # PART 9: Prepare comparison data structure (WITH OPERATOR-WISE DATA)
        # ===================================================================

        comparison_data = []

        # Create comparison for the single IMEI
        imei_comparison = {
            'imei': imei,
            'site_name': site_name or 'N/A',
            'period_data': []
        }

        for period_data in all_period_data:
            imei_period_data = period_data['imei_data'].get(imei, {})
            operator_consumption = period_data['operator_consumption'].get(imei, {})

            imei_comparison['period_data'].append({
                'period_name': period_data['period_name'],
                'period_key': period_data['period_key'],
                'year': period_data['year'],
                'month': period_data['month'],
                'start_date': period_data['start_date'],
                'end_date': period_data['end_date'],
                'total_consumption': imei_period_data.get('total_consumption', 0),
                'avg_voltage': imei_period_data.get('avg_voltage', 0),
                'max_voltage': imei_period_data.get('max_voltage', 0),
                'min_voltage': imei_period_data.get('min_voltage', 0),
                'avg_current': imei_period_data.get('avg_current', 0),
                'avg_power': imei_period_data.get('avg_power', 0),
                'avg_load': imei_period_data.get('avg_load', 0),
                'total_hours': imei_period_data.get('total_hours', 0),
                'operator_count': imei_period_data.get('operator_count', 0),
                'operator_consumption': operator_consumption  # NEW
            })

        comparison_data.append(imei_comparison)

        # Calculate percentage differences between periods
        if len(comparison_data[0]['period_data']) == 2:
            current_data = comparison_data[0]['period_data'][0]
            previous_data = comparison_data[0]['period_data'][1]

            # Calculate differences
            consumption_diff = current_data['total_consumption'] - previous_data['total_consumption']
            consumption_pct = (consumption_diff / previous_data['total_consumption'] * 100) if previous_data['total_consumption'] > 0 else 0

            voltage_diff = current_data['avg_voltage'] - previous_data['avg_voltage']
            voltage_pct = (voltage_diff / previous_data['avg_voltage'] * 100) if previous_data['avg_voltage'] > 0 else 0

            current_diff = current_data['avg_current'] - previous_data['avg_current']
            current_pct = (current_diff / previous_data['avg_current'] * 100) if previous_data['avg_current'] > 0 else 0

            power_diff = current_data['avg_power'] - previous_data['avg_power']
            power_pct = (power_diff / previous_data['avg_power'] * 100) if previous_data['avg_power'] > 0 else 0

            load_diff = current_data['avg_load'] - previous_data['avg_load']
            load_pct = (load_diff / previous_data['avg_load'] * 100) if previous_data['avg_load'] > 0 else 0

            comparison_data[0]['differences'] = {
                'consumption': {'diff': round(consumption_diff, 2), 'pct': round(consumption_pct, 2)},
                'voltage': {'diff': round(voltage_diff, 2), 'pct': round(voltage_pct, 2)},
                'current': {'diff': round(current_diff, 2), 'pct': round(current_pct, 2)},
                'power': {'diff': round(power_diff, 2), 'pct': round(power_pct, 2)},
                'load': {'diff': round(load_diff, 2), 'pct': round(load_pct, 2)}
            }

        fetched_site_name = None

        with connections['default'].cursor() as cursor:
            site_name_query = """
                SELECT site_name
                FROM rms_site_inc_data
                WHERE imei_number = %s
                LIMIT 1
            """
            cursor.execute(site_name_query, [imei])
            site_name_row = cursor.fetchone()

            if site_name_row and site_name_row[0]:
                fetched_site_name = str(site_name_row[0]).strip()
                print(f"Found site name for IMEI {imei}: {fetched_site_name}")
            else:
                fetched_site_name = 'N/A'
                print(f"No site name found for IMEI {imei}")

        # Use fetched site name if not provided in query parameter

        site_name = fetched_site_name

        print(f"Using site name: {site_name}")

        # ===================================================================
        # PART 10: Prepare context and render (WITH OPERATOR-WISE DATA)
        # ===================================================================

        context = {
            'comparison_data': comparison_data,
            'total_records': 1,  # Single IMEI
            'imei': imei,
            'current_year': current_year,
            'current_month': current_month,
            'current_start_date': current_start_date,
            'current_end_date': current_end_date,
            'previous_start_date': previous_start_date,
            'previous_end_date': previous_end_date,
            'success_message': f'Successfully generated comparison for IMEI {imei} across 2 periods.',
            'report_generated': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        }

        # ===================================================================
        # PART 11: Extract data for template display (WITH OPERATOR-WISE DATA)
        # ===================================================================

        # Extract current and previous period data for template
        if comparison_data and len(comparison_data) > 0:
            period_data_list = comparison_data[0]['period_data']

            # Current period (first in list)
            if len(period_data_list) > 0:
                current_period = period_data_list[0]
                context['current_avg_voltage'] = current_period.get('avg_voltage', 0)
                context['current_total_consumption'] = current_period.get('total_consumption', 0)
                context['current_avg_current'] = current_period.get('avg_current', 0)
                context['current_avg_power'] = current_period.get('avg_power', 0)
                context['current_max_voltage'] = current_period.get('max_voltage', 0)
                context['current_min_voltage'] = current_period.get('min_voltage', 0)
                context['current_total_hours'] = current_period.get('total_hours', 0)
                context['current_operator_count'] = current_period.get('operator_count', 0)
                context['current_operator_consumption'] = current_period.get('operator_consumption', {})  # NEW
            else:
                # Set defaults if no current period data
                context['current_avg_voltage'] = 0
                context['current_total_consumption'] = 0
                context['current_avg_current'] = 0
                context['current_avg_power'] = 0
                context['current_max_voltage'] = 0
                context['current_min_voltage'] = 0
                context['current_total_hours'] = 0
                context['current_operator_count'] = 0
                context['current_operator_consumption'] = {}  # NEW

            # Previous period (second in list)
            if len(period_data_list) > 1:
                previous_period = period_data_list[1]
                context['previous_avg_voltage'] = previous_period.get('avg_voltage', 0)
                context['previous_total_consumption'] = previous_period.get('total_consumption', 0)
                context['previous_avg_current'] = previous_period.get('avg_current', 0)
                context['previous_avg_power'] = previous_period.get('avg_power', 0)
                context['previous_max_voltage'] = previous_period.get('max_voltage', 0)
                context['previous_min_voltage'] = previous_period.get('min_voltage', 0)
                context['previous_total_hours'] = previous_period.get('total_hours', 0)
                context['previous_operator_count'] = previous_period.get('operator_count', 0)
                context['previous_operator_consumption'] = previous_period.get('operator_consumption', {})  # NEW
            else:
                # Set defaults if no previous period data
                context['previous_avg_voltage'] = 0
                context['previous_total_consumption'] = 0
                context['previous_avg_current'] = 0
                context['previous_avg_power'] = 0
                context['previous_max_voltage'] = 0
                context['previous_min_voltage'] = 0
                context['previous_total_hours'] = 0
                context['previous_operator_count'] = 0
                context['previous_operator_consumption'] = {}  # NEW

            # Add site_name to context
            context['site_name'] = site_name
        else:
            # Set all defaults if no comparison data
            context['current_avg_voltage'] = 0
            context['current_total_consumption'] = 0
            context['current_avg_current'] = 0
            context['current_avg_power'] = 0
            context['current_max_voltage'] = 0
            context['current_min_voltage'] = 0
            context['current_total_hours'] = 0
            context['current_operator_count'] = 0
            context['current_operator_consumption'] = {}  # NEW
            context['previous_avg_voltage'] = 0
            context['previous_total_consumption'] = 0
            context['previous_avg_current'] = 0
            context['previous_avg_power'] = 0
            context['previous_max_voltage'] = 0
            context['previous_min_voltage'] = 0
            context['previous_total_hours'] = 0
            context['previous_operator_count'] = 0
            context['previous_operator_consumption'] = {}  # NEW
            context['site_name'] = ''

        # Debug output
        print("=" * 80)
        print("FINAL COMPARISON DATA:")
        print(f"Auto-date mode: {auto_date_mode}")
        print(f"Comparison data length: {len(comparison_data)}")
        if comparison_data:
            print(f"Period data count: {len(comparison_data[0]['period_data'])}")
            for idx, period in enumerate(comparison_data[0]['period_data']):
                print(f"  Period {idx}: {period['period_name']} - Consumption: {period.get('total_consumption', 0)} kWh")
                print(f"    Operator-wise consumption: {period.get('operator_consumption', {})}")
        print(f"Context current_total_consumption: {context.get('current_total_consumption', 'NOT SET')}")
        print(f"Context previous_total_consumption: {context.get('previous_total_consumption', 'NOT SET')}")
        print(f"Context current_operator_consumption: {context.get('current_operator_consumption', 'NOT SET')}")
        print(f"Context previous_operator_consumption: {context.get('previous_operator_consumption', 'NOT SET')}")
        print("=" * 80)

        return render(request, 'dcem_comparison.html', context)

    except Exception as e:
        print(f"Error generating comparison report: {str(e)}")
        import traceback
        traceback.print_exc()

        context = {
            'comparison_data': [],
            'error_message': f"Error generating comparison report: {str(e)}",
            'imei': request.GET.get('imei', ''),
            'current_start_date': request.GET.get('current_start_date', ''),
            'current_end_date': request.GET.get('current_end_date', ''),
            'previous_start_date': request.GET.get('previous_start_date', ''),
            'previous_end_date': request.GET.get('previous_end_date', ''),
            'current_avg_voltage': 0,
            'current_total_consumption': 0,
            'current_avg_current': 0,
            'current_avg_power': 0,
            'current_max_voltage': 0,
            'current_min_voltage': 0,
            'current_total_hours': 0,
            'current_operator_count': 0,
            'current_operator_consumption': {},  # NEW
            'previous_avg_voltage': 0,
            'previous_total_consumption': 0,
            'previous_avg_current': 0,
            'previous_avg_power': 0,
            'previous_max_voltage': 0,
            'previous_min_voltage': 0,
            'previous_total_hours': 0,
            'previous_operator_count': 0,
            'previous_operator_consumption': {},  # NEW
        }

        return render(request, 'dcem_comparison.html', context)


def dcem_comparison_api(request):
    """
    API endpoint to fetch comparison data in JSON format.
    Accepts: imei, current_year, current_month
    Returns: JSON with current and previous month data
    """
    try:
        imei = request.GET.get('imei', '').strip()
        current_year = int(request.GET.get('current_year', datetime.now().year))
        current_month = int(request.GET.get('current_month', datetime.now().month))

        if not imei:
            return JsonResponse({'error': 'No IMEI provided'}, status=400)

        # Calculate previous month
        if current_month == 1:
            previous_month = 12
            previous_year = current_year - 1
        else:
            previous_month = current_month - 1
            previous_year = current_year

        response_data = {
            'imei': imei,
            'current_month': {
                'year': current_year,
                'month': current_month,
                'name': datetime(current_year, current_month, 1).strftime('%B %Y')
            },
            'previous_month': {
                'year': previous_year,
                'month': previous_month,
                'name': datetime(previous_year, previous_month, 1).strftime('%B %Y')
            }
        }

        return JsonResponse(response_data)

    except Exception as e:
        return JsonResponse({'error': str(e)}, status=500)

def dcem_comparison_api(request):
    """
    API endpoint to fetch comparison data in JSON format.
    Accepts: imei, current_year, current_month
    Returns: JSON with current and previous month data
    """
    try:
        imei = request.GET.get('imei', '').strip()
        current_year = int(request.GET.get('current_year', datetime.now().year))
        current_month = int(request.GET.get('current_month', datetime.now().month))

        if not imei:
            return JsonResponse({'error': 'No IMEI provided'}, status=400)

        # Calculate previous month
        if current_month == 1:
            previous_month = 12
            previous_year = current_year - 1
        else:
            previous_month = current_month - 1
            previous_year = current_year

        response_data = {
            'imei': imei,
            'current_month': {
                'year': current_year,
                'month': current_month,
                'name': datetime(current_year, current_month, 1).strftime('%B %Y')
            },
            'previous_month': {
                'year': previous_year,
                'month': previous_month,
                'name': datetime(previous_year, previous_month, 1).strftime('%B %Y')
            }
        }

        return JsonResponse(response_data)

    except Exception as e:
        return JsonResponse({'error': str(e)}, status=500)
        
@api_view(['GET'])
@permission_classes([AllowAny])
def dcem_comparison_api(request):
    """
    API endpoint to fetch comparison data in JSON format.
    Accepts: imei, current_year, current_month
    Returns: JSON with current and previous month data
    """
    try:
        imei = request.GET.get('imei', '').strip()
        current_year = int(request.GET.get('current_year', datetime.now().year))
        current_month = int(request.GET.get('current_month', datetime.now().month))
        
        if not imei:
            return JsonResponse({'error': 'No IMEI provided'}, status=400)
        
        # Calculate previous month
        if current_month == 1:
            previous_month = 12
            previous_year = current_year - 1
        else:
            previous_month = current_month - 1
            previous_year = current_year
        
        response_data = {
            'imei': imei,
            'current_month': {
                'year': current_year,
                'month': current_month,
                'name': datetime(current_year, current_month, 1).strftime('%B %Y')
            },
            'previous_month': {
                'year': previous_year,
                'month': previous_month,
                'name': datetime(previous_year, previous_month, 1).strftime('%B %Y')
            }
        }
        
        return JsonResponse(response_data)
        
    except Exception as e:
        return JsonResponse({'error': str(e)}, status=500)
    
 #======================================================================================================================================================================================== SOLAR REPORT ================================================================================
#============================================================ OMC CLIENT==================================================================
"""
Solar Report views.

Mirrors the pattern already used in your codebase (StatusAPIView /
export_sites_excel): fetch site-master rows first, fetch the telemetry
rows separately, merge + compute in Python, return JSON (for the page)
or an .xlsx (for export).

>>> FIX APPLIED IN THIS VERSION <<<
Previously, Start KWH / End KWH / Run Hours were read from the literal
first and last telemetry rows in the period:

    first, last = site_readings[0], site_readings[-1]
    start_kwh = self._to_float(first["solar_energy"])
    end_kwh   = self._to_float(last["solar_energy"])

But `solar_energy` (and `solar_rn_hrs`) are NOT populated on every single
poll — plenty of rows come back with NULL there even though the site is
reporting fine otherwise (see the `orion_ipms_parameters` sample data:
rows with real mains/battery data but NULL solar_energy). So whenever the
chronologically-last row of the period happened to have a NULL
solar_energy, End KWH (and therefore Total Solar Units) came back blank
— even though earlier rows in that same period had perfectly good values.

Fix: `_first_last_valid()` walks the readings and returns the first and
last values where the field is actually present, independent of which
row is chronologically first/last. `solar_reading_start_date` /
`solar_reading_end_date` / `solar_reading_start_time` /
`solar_reading_end_time` still come from the literal first/last reading
(that's "when did this site report", which is correct as before) —
only the *_kwh and run-hours values now skip NULLs.

>>> NEW IN THIS VERSION: solar_presence <<<
`sn_master_inc_data` has a `solar_presence` column ('yes' / 'Yes' / NULL
— inconsistent casing in the source data). This is now fetched in the
SAME query as Solar_Installation_Date (inside `_fetch_site_master`) and
normalized once into:
    row["solar_presence_raw"]    -> the raw DB value, for display
    row["has_solar_presence"]    -> True/False, case/whitespace-insensitive
Along with a few other solar detail columns (Total_KW_Solar,
Number_of_Panels, Number_of_MPPT, Last_Maintenance_Date,
Total_Units_of_Solar), all merged onto each site row.

Both SolarMonthlyReportAPIView and SolarDailyReportAPIView now accept an
optional `only_solar_presence=1` query param to filter down to sites
flagged solar_presence='yes'. No separate class/query was needed for
this — it reuses the existing site-master fetch and report-building
pipeline.

>>> ASSUMPTIONS YOU SHOULD STILL CHECK <<<
1. DB alias for `orion_ipms_parameters` — assumed SOLAR_DB_ALIAS = "fifth_db"
   (same as sn_current_status). Change if it lives elsewhere.
2. "Circle" = tpms_state_master.state_name via m.state_id = s.state_id.
3. "Solar Integration Date" = first-ever telemetry row for that site
   (MIN(created_at) across all history, not just the report period).
4. "Remarks if Any" has no source table — always blank.
5. solar_energy / solar_rn_hrs treated as *cumulative counters*
   (last valid − first valid in the period). If your device reports
   incremental per-tick values instead, change to SUM.
6. solar_presence is treated as a simple yes/no flag on the site's
   incident/master record (sn_master_inc_data), not derived from
   telemetry — a site can be flagged solar_presence='yes' even if it
   has no readings yet (has_solar_data may still be False).
"""

from datetime import datetime, timedelta

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from django.db import connections
from django.http import HttpResponse, JsonResponse
from django.views import View


SOLAR_DB_ALIAS = "fifth_db"  # TODO: confirm — see assumption #1 above


def dictfetchall(cursor):
    columns = [col[0] for col in cursor.description]
    return [dict(zip(columns, row)) for row in cursor.fetchall()]


# ----------------------------------------------------------------------
# Shared helpers
# ----------------------------------------------------------------------
# class SolarReportBase(View):
#     """Common auth + site-master + filter logic shared by monthly/daily views."""

#     def _get_user_context(self, request):
#         user_data = request.session.get("user_data", [])
#         if not user_data:
#             raise PermissionError("not_authenticated")
#         user_ctmid = user_data[5] if len(user_data) > 5 else None
#         user_aid = request.session.get("user_id")
#         user_role = request.session.get("role")
#         return user_ctmid, user_aid, user_role

#     @staticmethod
#     def _norm(sid):
#         """Normalize a site_id for use as a Python dict key. MySQL's
#         utf8_general_ci collation matches 'ABC-1' and 'abc-1' (or with
#         stray whitespace) as equal when filtering in SQL, but a plain
#         Python dict lookup afterward is case/whitespace-sensitive — so
#         without this, a reading can come back from the DB yet still fail
#         to find its site info during the Python merge, showing up as a
#         row with blank Global ID / Site Name / Circle."""
#         if sid is None:
#             return sid
#         return str(sid).strip().upper()

#     def _fetch_site_master(self, user_role, user_ctmid, user_aid, request):
#         site_name = request.GET.get("site_name", "").strip()
#         site_id_param = request.GET.get("site_id", "").strip()
#         global_id = request.GET.get("global_id", "").strip()
#         circle = request.GET.get("circle", "").strip()
#         state_id = request.GET.get("state_id", "").strip()
#         dist_id = request.GET.get("district_id", "").strip()
#         cluster_id = request.GET.get("cluster_id", "").strip()

#         base_query = """
#             SELECT m.site_id,
#                   m.site_name,
#                   m.globel_id     AS global_id,
#                   s.state_name    AS circle,
#                   m.state_id,
#                   m.dist_id,
#                   m.cluster_id,
#                   m.gsm_imei_no   AS imei
#             FROM tpms_tracker_master AS m
#             LEFT JOIN tpms_state_master AS s ON m.state_id = s.state_id
#             WHERE m.ptye = 6
#         """
#         filter_clauses = []
#         params = []

#         if user_role == "Superadmin":
#             pass
#         elif user_role == "NationalLevel":
#             filter_clauses.append("m.ctmid = %s")
#             params.append(user_ctmid)
#         else:
#             filter_clauses.append("m.ctmid = %s")
#             params.append(user_ctmid)
#             filter_clauses.append("(%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))")
#             params.append(user_aid)

#         if site_id_param:
#             filter_clauses.append("m.site_id LIKE %s")
#             params.append(f"%{site_id_param}%")
#         if global_id:
#             filter_clauses.append("m.globel_id LIKE %s")
#             params.append(f"%{global_id}%")
#         if site_name:
#             filter_clauses.append("m.site_name LIKE %s")
#             params.append(f"%{site_name}%")
#         if circle:
#             filter_clauses.append("s.state_name LIKE %s")
#             params.append(f"%{circle}%")
#         if state_id:
#             filter_clauses.append("m.state_id = %s")
#             params.append(state_id)
#         if dist_id:
#             filter_clauses.append("m.dist_id = %s")
#             params.append(dist_id)
#         if cluster_id:
#             filter_clauses.append("m.cluster_id = %s")
#             params.append(cluster_id)

#         if filter_clauses:
#             base_query += " AND " + " AND ".join(filter_clauses)

#         with connections["third_db"].cursor() as cursor:
#             cursor.execute(base_query, params)
#             rows = dictfetchall(cursor)

#         for row in rows:
#             row["site_id"] = self._norm(row["site_id"])

#         # --- cross-db lookup: sn_master_data lives in fifth_db, keyed by imei ---
#         imeis = sorted({row["imei"] for row in rows if row.get("imei")})
#         ip_by_imei = {}
#         if imeis:
#             placeholders = ", ".join(["%s"] * len(imeis))
#             sn_query = f"""
#                 SELECT imei, ip_address
#                 FROM sn_master_data
#                 WHERE imei IN ({placeholders})
#             """
#             with connections["fifth_db"].cursor() as cursor:
#                 cursor.execute(sn_query, imeis)
#                 sn_rows = dictfetchall(cursor)
#             ip_by_imei = {r["imei"]: r["ip_address"] for r in sn_rows if r.get("imei")}

#         for row in rows:
#             row["ip_address"] = ip_by_imei.get(row.get("imei"))

#         # --- cross-db lookup: sn_master_inc_data lives in fifth_db too, keyed by imei ---
#         # Pulls Solar_Installation_Date PLUS solar_presence + solar detail
#         # columns in ONE query, so we don't need a separate class/query
#         # just to know "does this site have solar".
#         install_data_by_imei = {}
#         if imeis:
#             placeholders = ", ".join(["%s"] * len(imeis))
#             inc_query = f"""
#                 SELECT imei_number AS imei,
#                       Solar_Installation_Date,
#                       solar_presence,
#                       Total_KW_Solar,
#                       Number_of_Panels,
#                       Number_of_MPPT,
#                       Last_Maintenance_Date,
#                       Total_Units_of_Solar
#                 FROM sn_master_inc_data
#                 WHERE imei_number IN ({placeholders})
#             """
#             with connections["fifth_db"].cursor() as cursor:
#                 cursor.execute(inc_query, imeis)
#                 inc_rows = dictfetchall(cursor)
#             install_data_by_imei = {r["imei"]: r for r in inc_rows if r.get("imei")}

#         for row in rows:
#             inc = install_data_by_imei.get(row.get("imei"), {})
#             row["solar_installation_date"] = inc.get("Solar_Installation_Date")
#             # solar_presence values are inconsistent in the DB ('yes' / 'Yes' /
#             # NULL / blank) — normalize once here so callers can just check
#             # row["has_solar_presence"] instead of re-parsing the raw string
#             # everywhere it's used.
#             presence_raw = (inc.get("solar_presence") or "").strip().lower()
#             row["solar_presence_raw"] = inc.get("solar_presence")
#             row["has_solar_presence"] = presence_raw == "yes"
#             row["total_kw_solar"] = self._to_float(inc.get("Total_KW_Solar"))
#             row["number_of_panels"] = inc.get("Number_of_Panels")
#             row["number_of_mppt"] = inc.get("Number_of_MPPT")
#             row["last_maintenance_date"] = inc.get("Last_Maintenance_Date")
#             row["total_units_of_solar"] = self._to_float(inc.get("Total_Units_of_Solar"))

#         print("DEBUG imeis:", imeis[:5])
#         print("DEBUG install_data_by_imei:", install_data_by_imei)

#         return rows

#     def _fetch_readings(self, ip_addresses, start_dt, end_dt):
#         """All telemetry rows for the given site IPs within [start_dt, end_dt]."""
#         if not ip_addresses:
#             return []
#         placeholders = ", ".join(["%s"] * len(ip_addresses))
#         sql = f"""
#             SELECT site_id,
#                   ip_address,
#                   created_at,
#                   solar_energy,
#                   solar_rn_hrs,
#                   solar_voltage,
#                   solar_current,
#                   solar_bb_rn_hrs,
#                   solar_eb_rn_hrs,
#                   solar_dg_rn_hrs,
#                   mppt_installed,
#                   active_mppt_modules,
#                   mppt1_energy, mppt2_energy, mppt3_energy,
#                   mppt4_energy, mppt5_energy
#             FROM orion_ipms_parameters
#             WHERE ip_address IN ({placeholders})
#               AND created_at BETWEEN %s AND %s
#             ORDER BY ip_address ASC, created_at ASC
#         """
#         with connections[SOLAR_DB_ALIAS].cursor() as cursor:
#             cursor.execute(sql, [*ip_addresses, start_dt, end_dt])
#             rows = dictfetchall(cursor)
#         for row in rows:
#             row["site_id"] = self._norm(row["site_id"])
#         return rows

#     def _fetch_integration_dates(self, site_ids):
#         """First-ever telemetry row per site, across all history (assumption #3)."""
#         if not site_ids:
#             return {}
#         placeholders = ", ".join(["%s"] * len(site_ids))
#         sql = f"""
#             SELECT site_id, MIN(created_at) AS integration_date
#             FROM orion_ipms_parameters
#             WHERE site_id IN ({placeholders})
#             GROUP BY site_id
#         """
#         with connections[SOLAR_DB_ALIAS].cursor() as cursor:
#             cursor.execute(sql, site_ids)
#             rows = dictfetchall(cursor)
#         return {self._norm(r["site_id"]): r["integration_date"] for r in rows}

#     @staticmethod
#     def _to_float(val):
#         """solar_energy / solar_rn_hrs etc. are varchar(100) columns, not
#         numeric ones — they can contain units, commas, stray whitespace,
#         or empty strings. Pull the first numeric token out rather than
#         calling float() directly, which fails (and used to fail silently)
#         on anything not already a clean number."""
#         if val is None:
#             return None
#         if isinstance(val, (int, float)):
#             return float(val)

#         import re
#         s = str(val).strip()
#         if not s or s.upper() in ("NULL", "N/A", "NA", "-"):
#             return None
#         match = re.search(r"-?\d+(\.\d+)?", s.replace(",", ""))
#         if not match:
#             return None
#         try:
#             return float(match.group())
#         except ValueError:
#             return None

#     @classmethod
#     def _first_last_valid(cls, readings, field):
#         """Return (first_valid, last_valid) numeric values for `field` across
#         a list of readings, SKIPPING rows where the field is None/blank/
#         unparseable — instead of blindly using readings[0] / readings[-1].

#         This is the actual fix for the "Start/End KWH shows blank" bug:
#         solar_energy isn't populated on every poll, so the chronologically
#         first/last reading in a period is very often not the first/last
#         reading that actually HAS a solar_energy value. Walking the full
#         list and skipping NULLs finds the true first/last valid values.
#         """
#         first_val = last_val = None
#         for r in readings:
#             v = cls._to_float(r.get(field))
#             if v is not None:
#                 if first_val is None:
#                     first_val = v
#                 last_val = v
#         return first_val, last_val

#     @classmethod
#     def _last_valid_raw(cls, readings, field, numeric=True):
#         """Scan `readings` from the END backwards and return the raw
#         (unconverted) value of the most recent row where `field` is
#         actually usable, or None if no row in the period has one.

#         Why this exists: the "extra parameters" panel (solar voltage/
#         current, MPPT energies, run-hour counters) was previously built
#         from ONLY the single last reading of the period:

#             self._extra_params(site_readings[-1])

#         Each of those fields is populated on its own independent
#         schedule — one poll might have solar_voltage but not
#         solar_bb_rn_hrs, the next might have the opposite. If the very
#         last row happens to be missing a given field, that field showed
#         blank in the UI even though an earlier row in the SAME period had
#         a perfectly good value for it. This walks backward per-field
#         instead of trusting one row for everything.

#         numeric=True treats non-numeric junk (e.g. a literal "def" string
#         sent by faulty firmware) as invalid, same as NULL — since a
#         field like solar_voltage/solar_bb_rn_hrs is expected to be a
#         number, garbage text is not a usable reading either.
#         numeric=False is for fields that are legitimately non-numeric
#         (e.g. serial numbers), where only real NULL/blank is invalid.
#         """
#         for r in reversed(readings):
#             raw = r.get(field)
#             if raw is None:
#                 continue
#             if numeric:
#                 if cls._to_float(raw) is None:
#                     continue
#                 return raw
#             else:
#                 s = str(raw).strip()
#                 if s and s.upper() != "NULL":
#                     return raw
#         return None

#     SOLAR_FIELDS = [
#         "solar_energy", "solar_rn_hrs", "solar_voltage", "solar_current",
#         "solar_bb_rn_hrs", "solar_eb_rn_hrs", "solar_dg_rn_hrs",
#         "mppt_installed", "active_mppt_modules",
#         "mppt1_energy", "mppt2_energy", "mppt3_energy",
#         "mppt4_energy", "mppt5_energy",
#     ]

#     @classmethod
#     def _serialize_readings(cls, readings):
#         """Return EVERY individual raw telemetry row for this site/period as
#         plain dicts, exactly as stored (including NULL and garbage values
#         like the literal string 'def') — no aggregation, no skipping.

#         This backs the "browse individual entries" dropdown in the UI: the
#         aggregated summary (_first_last_valid / _last_valid_raw) is useful
#         for the headline Start/End KWH and the 'best available' details
#         panel, but sometimes you need to see every single poll to check
#         data quality for yourself. Each entry includes a formatted
#         timestamp plus every solar-related column as-is.
#         """
#         out = []
#         for r in readings:
#             entry = {"created_at": cls._fmt_dt(r.get("created_at"))}
#             for field in cls.SOLAR_FIELDS:
#                 entry[field] = r.get(field)
#             out.append(entry)
#         return out

#     @staticmethod
#     def _fmt_dt(val, fmt="%Y-%m-%d %H:%M:%S"):
#         if val is None:
#             return None
#         if isinstance(val, str):
#             for f in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
#                 try:
#                     val = datetime.strptime(val, f)
#                     break
#                 except ValueError:
#                     continue
#         if hasattr(val, "strftime"):
#             return val.strftime(fmt)
#         return None


# # ----------------------------------------------------------------------
# # Monthly report
# # ----------------------------------------------------------------------
# class SolarMonthlyReportAPIView(SolarReportBase):
#     """
#     GET /api/solar-report/monthly/

#     Query params:
#         month=YYYY-MM        (defaults to current month)
#         only_with_data=1     only sites that have EVER sent a solar reading
#         only_solar_presence=1  only sites flagged solar_presence='yes'
#                                 in sn_master_inc_data
#         + the site filters handled by _fetch_site_master
#     """

#     def get(self, request, *args, **kwargs):
#         try:
#             user_ctmid, user_aid, user_role = self._get_user_context(request)
#         except PermissionError:
#             return JsonResponse({"error": "Authentication required."}, status=401)

#         rows, meta = self._build_report(request, user_role, user_ctmid, user_aid)
#         return JsonResponse({"rows": rows, "period": meta})

#     def _build_report(self, request, user_role, user_ctmid, user_aid):
#         month_param = request.GET.get("month", "").strip()
#         if month_param:
#             period_start = datetime.strptime(month_param, "%Y-%m")
#         else:
#             today = datetime.now()
#             period_start = today.replace(day=1, hour=0, minute=0, second=0, microsecond=0)

#         # last moment of that month
#         if period_start.month == 12:
#             next_month = period_start.replace(year=period_start.year + 1, month=1)
#         else:
#             next_month = period_start.replace(month=period_start.month + 1)
#         period_end = next_month - timedelta(seconds=1)

#         sites = self._fetch_site_master(user_role, user_ctmid, user_aid, request)

#         # optional filter: only sites flagged solar_presence = 'yes' in
#         # sn_master_inc_data (merged onto each site row in _fetch_site_master)
#         only_solar_presence = request.GET.get("only_solar_presence", "").strip().lower() in ("1", "true", "yes")
#         if only_solar_presence:
#             sites = [s for s in sites if s.get("has_solar_presence")]

#         site_ids = [s["site_id"] for s in sites if s["site_id"]]
#         ip_addresses = [s["ip_address"] for s in sites if s.get("ip_address")]

#         readings = self._fetch_readings(ip_addresses, period_start, period_end)
#         integration_dates = self._fetch_integration_dates(site_ids)

#         # group readings by site_id, in order (already ORDER BY created_at ASC)
#         # works unchanged: orion_ipms_parameters returns site_id directly on
#         # each row, so no extra ip -> site_id mapping step is needed.
#         by_site = {}
#         for r in readings:
#             by_site.setdefault(r["site_id"], []).append(r)

#         rows = []
#         for site in sites:
#             sid = site["site_id"]
#             site_readings = by_site.get(sid, [])

#             if site_readings:
#                 first, last = site_readings[0], site_readings[-1]

#                 # FIX: use first/last VALID (non-NULL) solar_energy / solar_rn_hrs
#                 # values instead of blindly reading them off the literal
#                 # first/last row — see _first_last_valid docstring above.
#                 start_kwh, end_kwh = self._first_last_valid(site_readings, "solar_energy")
#                 start_rn, end_rn = self._first_last_valid(site_readings, "solar_rn_hrs")

#                 total_units = (
#                     round(end_kwh - start_kwh, 2)
#                     if start_kwh is not None and end_kwh is not None
#                     else None
#                 )
#                 run_hours = (
#                     round(end_rn - start_rn, 2)
#                     if start_rn is not None and end_rn is not None
#                     else None
#                 )
#                 no_of_days = len({self._fmt_dt(r["created_at"], "%Y-%m-%d") for r in site_readings})
#                 # date/time columns still reflect the literal first/last
#                 # reading — that's "when did this site report", unaffected
#                 # by whether solar_energy specifically was populated.
#                 reading_start_date = self._fmt_dt(first["created_at"], "%Y-%m-%d")
#                 reading_end_date = self._fmt_dt(last["created_at"], "%Y-%m-%d")
#             else:
#                 first = last = None
#                 start_kwh = end_kwh = total_units = run_hours = None
#                 no_of_days = 0
#                 reading_start_date = reading_end_date = None

#             rows.append({
#                 "global_id": site["global_id"],
#                 "site_name": site["site_name"],
#                 "circle": site["circle"],
#                 "solar_integration_date": self._fmt_dt(
#                     integration_dates.get(sid), "%Y-%m-%d"
#                 ),
#                 # from sn_master_inc_data (fifth_db), merged onto the site row
#                 # inside _fetch_site_master
#                 "solar_installation_date": self._fmt_dt(
#                     site.get("solar_installation_date"), "%Y-%m-%d"
#                 ),
#                 "solar_presence": site.get("solar_presence_raw"),
#                 "has_solar_presence": site.get("has_solar_presence", False),
#                 "total_kw_solar": site.get("total_kw_solar"),
#                 "number_of_panels": site.get("number_of_panels"),
#                 "number_of_mppt": site.get("number_of_mppt"),
#                 "last_maintenance_date": self._fmt_dt(
#                     site.get("last_maintenance_date"), "%Y-%m-%d"
#                 ),
#                 "total_units_of_solar": site.get("total_units_of_solar"),
#                 "solar_reading_start_date": reading_start_date,
#                 "solar_reading_end_date": reading_end_date,
#                 "solar_no_of_days": no_of_days,
#                 "solar_start_kwh": start_kwh,
#                 "solar_end_kwh": end_kwh,
#                 "total_solar_units": total_units,
#                 "solar_run_hours": run_hours,
#                 "remarks": "",  # see assumption #4
#                 # extra solar parameters — scans ALL readings in the period
#                 # per-field, not just the single last row (see _extra_params)
#                 "extra": self._extra_params(site_readings),
#                 # every individual raw reading in the period, unaggregated —
#                 # powers the "browse entries" dropdown in the details panel
#                 "all_readings": self._serialize_readings(site_readings),
#                 # debug: raw (unparsed) values actually used for start/end —
#                 # these now come from the first/last row that HAD a real
#                 # solar_energy value, not necessarily the chronological
#                 # first/last row of the period.
#                 "debug_raw_start_kwh": start_kwh,
#                 "debug_raw_end_kwh": end_kwh,
#                 # True if this site has EVER sent a solar reading, regardless
#                 # of the selected month — lets the frontend hide sites that
#                 # simply have no solar hardware/telemetry at all
#                 "has_solar_data": integration_dates.get(sid) is not None,
#             })

#         only_with_data = request.GET.get("only_with_data", "").strip().lower() in ("1", "true", "yes")
#         if only_with_data:
#             rows = [r for r in rows if r["has_solar_data"]]

#         meta = {
#             "period_start": period_start.strftime("%Y-%m-%d"),
#             "period_end": period_end.strftime("%Y-%m-%d"),
#             "sites_considered": len(sites),
#             "readings_fetched": len(readings),
#         }
#         return rows, meta

#     @classmethod
#     def _extra_params(cls, readings):
#         """Build the 'View Details' extra-parameters panel by scanning ALL
#         readings in the period for each field independently (see
#         _last_valid_raw docstring) — NOT just the single last reading.
#         `readings` is the full list of telemetry rows for this site in
#         the period (or for this day, in the daily report), already
#         ordered oldest -> newest.
#         """
#         if not readings:
#             return None
#         return {
#             "solar_voltage": cls._last_valid_raw(readings, "solar_voltage"),
#             "solar_current": cls._last_valid_raw(readings, "solar_current"),
#             "solar_bb_rn_hrs": cls._last_valid_raw(readings, "solar_bb_rn_hrs"),
#             "solar_eb_rn_hrs": cls._last_valid_raw(readings, "solar_eb_rn_hrs"),
#             "solar_dg_rn_hrs": cls._last_valid_raw(readings, "solar_dg_rn_hrs"),
#             "mppt_installed": cls._last_valid_raw(readings, "mppt_installed"),
#             "active_mppt_modules": cls._last_valid_raw(readings, "active_mppt_modules"),
#             "mppt1_energy": cls._last_valid_raw(readings, "mppt1_energy"),
#             "mppt2_energy": cls._last_valid_raw(readings, "mppt2_energy"),
#             "mppt3_energy": cls._last_valid_raw(readings, "mppt3_energy"),
#             "mppt4_energy": cls._last_valid_raw(readings, "mppt4_energy"),
#             "mppt5_energy": cls._last_valid_raw(readings, "mppt5_energy"),
#         }


# # ----------------------------------------------------------------------
# # Daily report
# # ----------------------------------------------------------------------
# class SolarDailyReportAPIView(SolarReportBase):
#     """
#     GET /api/solar-report/daily/

#     Query params:
#         start_date=YYYY-MM-DD
#         end_date=YYYY-MM-DD
#         (defaults to the current day if omitted)
#         only_solar_presence=1  only sites flagged solar_presence='yes'
#                                 in sn_master_inc_data
#         + the site filters handled by _fetch_site_master
#     """

#     def get(self, request, *args, **kwargs):
#         try:
#             user_ctmid, user_aid, user_role = self._get_user_context(request)
#         except PermissionError:
#             return JsonResponse({"error": "Authentication required."}, status=401)

#         rows, meta = self._build_report(request, user_role, user_ctmid, user_aid)
#         return JsonResponse({"rows": rows, "period": meta})

#     def _build_report(self, request, user_role, user_ctmid, user_aid):
#         start_param = request.GET.get("start_date", "").strip()
#         end_param = request.GET.get("end_date", "").strip()
#         today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
#         period_start = (
#             datetime.strptime(start_param, "%Y-%m-%d") if start_param else today
#         )
#         end_date_only = (
#             datetime.strptime(end_param, "%Y-%m-%d") if end_param else today
#         )
#         period_end = end_date_only + timedelta(hours=23, minutes=59, seconds=59)

#         sites = self._fetch_site_master(user_role, user_ctmid, user_aid, request)

#         # optional filter: only sites flagged solar_presence = 'yes'
#         only_solar_presence = request.GET.get("only_solar_presence", "").strip().lower() in ("1", "true", "yes")
#         if only_solar_presence:
#             sites = [s for s in sites if s.get("has_solar_presence")]

#         ip_addresses = [s["ip_address"] for s in sites if s.get("ip_address")]

#         # site_id comes straight off orion_ipms_parameters via _fetch_readings —
#         # no ip -> site_id re-mapping needed (same pattern as the monthly view).
#         readings = self._fetch_readings(ip_addresses, period_start, period_end)

#         by_site = {}
#         for r in readings:
#             by_site.setdefault(r["site_id"], []).append(r)

#         site_lookup = {s["site_id"]: s for s in sites}

#         # readings that came back from the DB but don't match any site in
#         # site_lookup — if this is non-empty, it means orion_ipms_parameters
#         # has telemetry for a site_id that either isn't in tpms_tracker_master
#         # at all, or is there but filtered out (e.g. wrong ptye / ctmid / aid
#         # for this user). Surfaced in `meta` so it's visible without a DB tool.
#         unmatched_site_ids = sorted(sid for sid in by_site if sid not in site_lookup)

#         rows = []
#         for sid, site_readings in by_site.items():
#             site = site_lookup.get(sid) or {
#                 "global_id": f"(unmatched: {sid})",
#                 "site_name": "Unknown — no matching tracker-master row",
#                 "circle": None,
#                 "solar_installation_date": None,
#                 "solar_presence_raw": None,
#                 "has_solar_presence": False,
#                 "total_kw_solar": None,
#                 "number_of_panels": None,
#                 "number_of_mppt": None,
#                 "last_maintenance_date": None,
#                 "total_units_of_solar": None,
#             }
#             by_day = {}
#             for r in site_readings:
#                 day_key = self._fmt_dt(r["created_at"], "%Y-%m-%d")
#                 by_day.setdefault(day_key, []).append(r)

#             running_total = 0.0
#             for day in sorted(by_day.keys()):
#                 day_readings = by_day[day]
#                 first, last = day_readings[0], day_readings[-1]

#                 start_kwh, end_kwh = self._first_last_valid(day_readings, "solar_energy")
#                 start_rn, end_rn = self._first_last_valid(day_readings, "solar_rn_hrs")

#                 solar_units = (
#                     round(end_kwh - start_kwh, 2)
#                     if start_kwh is not None and end_kwh is not None
#                     else None
#                 )
#                 run_hours = (
#                     round(end_rn - start_rn, 2)
#                     if start_rn is not None and end_rn is not None
#                     else None
#                 )
#                 if end_kwh is not None:
#                     running_total = end_kwh

#                 rows.append({
#                     "global_id": site.get("global_id"),
#                     "site_name": site.get("site_name"),
#                     "circle": site.get("circle"),
#                     # from sn_master_inc_data (fifth_db), merged onto the site row
#                     # inside _fetch_site_master
#                     "solar_installation_date": self._fmt_dt(
#                         site.get("solar_installation_date"), "%Y-%m-%d"
#                     ),
#                     "solar_presence": site.get("solar_presence_raw"),
#                     "has_solar_presence": site.get("has_solar_presence", False),
#                     "total_kw_solar": site.get("total_kw_solar"),
#                     "number_of_panels": site.get("number_of_panels"),
#                     "number_of_mppt": site.get("number_of_mppt"),
#                     "last_maintenance_date": self._fmt_dt(
#                         site.get("last_maintenance_date"), "%Y-%m-%d"
#                     ),
#                     "total_units_of_solar": site.get("total_units_of_solar"),
#                     "date": day,
#                     "solar_reading_start_time": self._fmt_dt(first["created_at"], "%H:%M:%S"),
#                     "solar_reading_end_time": self._fmt_dt(last["created_at"], "%H:%M:%S"),
#                     "solar_units": solar_units,
#                     "solar_run_hours": run_hours,
#                     "remarks": "",
#                     "accumulative_data": round(running_total, 2),
#                     "extra": SolarMonthlyReportAPIView._extra_params(day_readings),
#                     "all_readings": SolarMonthlyReportAPIView._serialize_readings(day_readings),
#                     "debug_raw_start_kwh": start_kwh,
#                     "debug_raw_end_kwh": end_kwh,
#                 })

#         rows.sort(key=lambda r: (r["site_name"] or "", r["date"] or ""))

#         meta = {
#             "period_start": period_start.strftime("%Y-%m-%d"),
#             "period_end": end_date_only.strftime("%Y-%m-%d"),
#             "sites_considered": len(sites),
#             "readings_fetched": len(readings),
#             "sites_with_readings_today": len(by_site),
#             "unmatched_site_ids": unmatched_site_ids[:10],
#         }
#         return rows, meta






class SolarReportBase(View):
    """Common auth + site-master + filter logic shared by monthly/daily views."""

    def _get_user_context(self, request):
        user_data = request.session.get("user_data", [])
        if not user_data:
            raise PermissionError("not_authenticated")
        user_ctmid = user_data[5] if len(user_data) > 5 else None
        user_aid = request.session.get("user_id")
        user_role = request.session.get("role")
        return user_ctmid, user_aid, user_role

    @staticmethod
    def _norm(sid):
        """Normalize a site_id for use as a Python dict key. MySQL's
        utf8_general_ci collation matches 'ABC-1' and 'abc-1' (or with
        stray whitespace) as equal when filtering in SQL, but a plain
        Python dict lookup afterward is case/whitespace-sensitive — so
        without this, a reading can come back from the DB yet still fail
        to find its site info during the Python merge, showing up as a
        row with blank Global ID / Site Name / Circle."""
        if sid is None:
            return sid
        return str(sid).strip().upper()

    def _fetch_site_master(self, user_role, user_ctmid, user_aid, request):
        site_name = request.GET.get("site_name", "").strip()
        site_id_param = request.GET.get("site_id", "").strip()
        global_id = request.GET.get("global_id", "").strip()
        circle = request.GET.get("circle", "").strip()
        state_id = request.GET.get("state_id", "").strip()
        dist_id = request.GET.get("district_id", "").strip()
        cluster_id = request.GET.get("cluster_id", "").strip()
        # NEW: IMEI filter (matches the shared filter bar's "Search By: IMEI")
        imei_param = request.GET.get("imei", "").strip()
        # NEW: client filter — comma-separated ctmids from the shared
        # filter bar's "Client Name" dropdown (hidden input name="ctmids")
        ctmids_param = request.GET.get("ctmids", "").strip()

        base_query = """
            SELECT m.site_id,
                   m.site_name,
                   m.globel_id     AS global_id,
                   s.state_name    AS circle,
                   m.state_id,
                   m.dist_id,
                   m.cluster_id,
                   m.gsm_imei_no   AS imei
            FROM tpms_tracker_master AS m
            LEFT JOIN tpms_state_master AS s ON m.state_id = s.state_id
            WHERE m.ptye = 6
        """
        filter_clauses = []
        params = []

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

        if site_id_param:
            filter_clauses.append("m.site_id LIKE %s")
            params.append(f"%{site_id_param}%")
        if global_id:
            filter_clauses.append("m.globel_id LIKE %s")
            params.append(f"%{global_id}%")
        if site_name:
            filter_clauses.append("m.site_name LIKE %s")
            params.append(f"%{site_name}%")
        if circle:
            filter_clauses.append("s.state_name LIKE %s")
            params.append(f"%{circle}%")
        if state_id:
            filter_clauses.append("m.state_id = %s")
            params.append(state_id)
        if dist_id:
            filter_clauses.append("m.dist_id = %s")
            params.append(dist_id)
        if cluster_id:
            filter_clauses.append("m.cluster_id = %s")
            params.append(cluster_id)
        # NEW
        if imei_param:
            filter_clauses.append("m.gsm_imei_no LIKE %s")
            params.append(f"%{imei_param}%")
        # NEW: additional client-level narrowing on top of the role-based
        # ctmid restriction above. Superadmin has no role-based ctmid
        # restriction, so for them this is the ONLY ctmid filter applied.
        if ctmids_param:
            ctmid_list = [c.strip() for c in ctmids_param.split(",") if c.strip()]
            if ctmid_list:
                placeholders = ", ".join(["%s"] * len(ctmid_list))
                filter_clauses.append(f"m.ctmid IN ({placeholders})")
                params.extend(ctmid_list)

        if filter_clauses:
            base_query += " AND " + " AND ".join(filter_clauses)

        with connections["third_db"].cursor() as cursor:
            cursor.execute(base_query, params)
            rows = dictfetchall(cursor)

        for row in rows:
            row["site_id"] = self._norm(row["site_id"])

        # --- cross-db lookup: sn_master_data lives in fifth_db, keyed by imei ---
        imeis = sorted({row["imei"] for row in rows if row.get("imei")})
        ip_by_imei = {}
        if imeis:
            placeholders = ", ".join(["%s"] * len(imeis))
            sn_query = f"""
                SELECT imei, ip_address
                FROM sn_master_data
                WHERE imei IN ({placeholders})
            """
            with connections["fifth_db"].cursor() as cursor:
                cursor.execute(sn_query, imeis)
                sn_rows = dictfetchall(cursor)
            ip_by_imei = {r["imei"]: r["ip_address"] for r in sn_rows if r.get("imei")}

        for row in rows:
            row["ip_address"] = ip_by_imei.get(row.get("imei"))

        # --- cross-db lookup: sn_master_inc_data lives in fifth_db too, keyed by imei ---
        install_data_by_imei = {}
        if imeis:
            placeholders = ", ".join(["%s"] * len(imeis))
            inc_query = f"""
                SELECT imei_number AS imei,
                       Solar_Installation_Date,
                       solar_presence,
                       Total_KW_Solar,
                       Number_of_Panels,
                       Number_of_MPPT,
                       Last_Maintenance_Date,
                       Total_Units_of_Solar
                FROM sn_master_inc_data
                WHERE imei_number IN ({placeholders})
            """
            with connections["fifth_db"].cursor() as cursor:
                cursor.execute(inc_query, imeis)
                inc_rows = dictfetchall(cursor)
            install_data_by_imei = {r["imei"]: r for r in inc_rows if r.get("imei")}

        for row in rows:
            inc = install_data_by_imei.get(row.get("imei"), {})
            row["solar_installation_date"] = inc.get("Solar_Installation_Date")
            presence_raw = (inc.get("solar_presence") or "").strip().lower()
            row["solar_presence_raw"] = inc.get("solar_presence")
            row["has_solar_presence"] = presence_raw == "yes"
            row["total_kw_solar"] = self._to_float(inc.get("Total_KW_Solar"))
            row["number_of_panels"] = inc.get("Number_of_Panels")
            row["number_of_mppt"] = inc.get("Number_of_MPPT")
            row["last_maintenance_date"] = inc.get("Last_Maintenance_Date")
            row["total_units_of_solar"] = self._to_float(inc.get("Total_Units_of_Solar"))

        print("DEBUG imeis:", imeis[:5])
        print("DEBUG install_data_by_imei:", install_data_by_imei)

        return rows

    def _fetch_readings(self, ip_addresses, start_dt, end_dt):
        """All telemetry rows for the given site IPs within [start_dt, end_dt]."""
        if not ip_addresses:
            return []
        placeholders = ", ".join(["%s"] * len(ip_addresses))
        sql = f"""
            SELECT site_id,
                   ip_address,
                   created_at,
                   solar_energy,
                   solar_rn_hrs,
                   solar_voltage,
                   solar_current,
                   solar_bb_rn_hrs,
                   solar_eb_rn_hrs,
                   solar_dg_rn_hrs,
                   mppt_installed,
                   active_mppt_modules,
                   mppt1_energy, mppt2_energy, mppt3_energy,
                   mppt4_energy, mppt5_energy
            FROM orion_ipms_parameters
            WHERE ip_address IN ({placeholders})
              AND created_at BETWEEN %s AND %s
            ORDER BY ip_address ASC, created_at ASC
        """
        with connections[SOLAR_DB_ALIAS].cursor() as cursor:
            cursor.execute(sql, [*ip_addresses, start_dt, end_dt])
            rows = dictfetchall(cursor)
        for row in rows:
            row["site_id"] = self._norm(row["site_id"])
        return rows

    def _fetch_integration_dates(self, site_ids):
        """First-ever telemetry row per site, across all history (assumption #3)."""
        if not site_ids:
            return {}
        placeholders = ", ".join(["%s"] * len(site_ids))
        sql = f"""
            SELECT site_id, MIN(created_at) AS integration_date
            FROM orion_ipms_parameters
            WHERE site_id IN ({placeholders})
            GROUP BY site_id
        """
        with connections[SOLAR_DB_ALIAS].cursor() as cursor:
            cursor.execute(sql, site_ids)
            rows = dictfetchall(cursor)
        return {self._norm(r["site_id"]): r["integration_date"] for r in rows}

    @staticmethod
    def _to_float(val):
        """solar_energy / solar_rn_hrs etc. are varchar(100) columns, not
        numeric ones — they can contain units, commas, stray whitespace,
        or empty strings. Pull the first numeric token out rather than
        calling float() directly, which fails (and used to fail silently)
        on anything not already a clean number."""
        if val is None:
            return None
        if isinstance(val, (int, float)):
            return float(val)

        import re
        s = str(val).strip()
        if not s or s.upper() in ("NULL", "N/A", "NA", "-"):
            return None
        match = re.search(r"-?\d+(\.\d+)?", s.replace(",", ""))
        if not match:
            return None
        try:
            return float(match.group())
        except ValueError:
            return None

    @classmethod
    def _first_last_valid(cls, readings, field):
        """Return (first_valid, last_valid) numeric values for `field` across
        a list of readings, SKIPPING rows where the field is None/blank/
        unparseable — instead of blindly using readings[0] / readings[-1].
        """
        first_val = last_val = None
        for r in readings:
            v = cls._to_float(r.get(field))
            if v is not None:
                if first_val is None:
                    first_val = v
                last_val = v
        return first_val, last_val

    @classmethod
    def _last_valid_raw(cls, readings, field, numeric=True):
        """Scan `readings` from the END backwards and return the raw
        (unconverted) value of the most recent row where `field` is
        actually usable, or None if no row in the period has one.
        """
        for r in reversed(readings):
            raw = r.get(field)
            if raw is None:
                continue
            if numeric:
                if cls._to_float(raw) is None:
                    continue
                return raw
            else:
                s = str(raw).strip()
                if s and s.upper() != "NULL":
                    return raw
        return None

    SOLAR_FIELDS = [
        "solar_energy", "solar_rn_hrs", "solar_voltage", "solar_current",
        "solar_bb_rn_hrs", "solar_eb_rn_hrs", "solar_dg_rn_hrs",
        "mppt_installed", "active_mppt_modules",
        "mppt1_energy", "mppt2_energy", "mppt3_energy",
        "mppt4_energy", "mppt5_energy",
    ]

    @classmethod
    def _serialize_readings(cls, readings):
        out = []
        for r in readings:
            entry = {"created_at": cls._fmt_dt(r.get("created_at"))}
            for field in cls.SOLAR_FIELDS:
                entry[field] = r.get(field)
            out.append(entry)
        return out

    @staticmethod
    def _fmt_dt(val, fmt="%Y-%m-%d %H:%M:%S"):
        if val is None:
            return None
        if isinstance(val, str):
            for f in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
                try:
                    val = datetime.strptime(val, f)
                    break
                except ValueError:
                    continue
        if hasattr(val, "strftime"):
            return val.strftime(fmt)
        return None


# ----------------------------------------------------------------------
# Monthly report
# ----------------------------------------------------------------------
class SolarMonthlyReportAPIView(SolarReportBase):
    """
    GET /api/solar-report/monthly/

    Query params:
        month=YYYY-MM               (used if date_from/date_to absent;
                                      defaults to current month if neither given)
        date_from=YYYY-MM-DD        NEW — takes priority over `month` when
        date_to=YYYY-MM-DD          both date_from AND date_to are supplied
        only_with_data=1            only sites that have EVER sent a solar reading
        only_solar_presence=1       only sites flagged solar_presence='yes'
                                     in sn_master_inc_data
        + the site filters handled by _fetch_site_master (now includes
          imei and ctmids too)
    """

    def get(self, request, *args, **kwargs):
        try:
            user_ctmid, user_aid, user_role = self._get_user_context(request)
        except PermissionError:
            return JsonResponse({"error": "Authentication required."}, status=401)

        rows, meta = self._build_report(request, user_role, user_ctmid, user_aid)
        return JsonResponse({"rows": rows, "period": meta})

    def _build_report(self, request, user_role, user_ctmid, user_aid):
        month_param = request.GET.get("month", "").strip()
        # NEW: explicit date range from the shared filter bar wins over
        # `month` when both date_from and date_to are present.
        date_from_param = request.GET.get("date_from", "").strip()
        date_to_param = request.GET.get("date_to", "").strip()

        if date_from_param and date_to_param:
            period_start = datetime.strptime(date_from_param, "%Y-%m-%d")
            period_end = datetime.strptime(date_to_param, "%Y-%m-%d") + timedelta(
                hours=23, minutes=59, seconds=59
            )
        else:
            if month_param:
                period_start = datetime.strptime(month_param, "%Y-%m")
            else:
                today = datetime.now()
                period_start = today.replace(day=1, hour=0, minute=0, second=0, microsecond=0)

            # last moment of that month
            if period_start.month == 12:
                next_month = period_start.replace(year=period_start.year + 1, month=1)
            else:
                next_month = period_start.replace(month=period_start.month + 1)
            period_end = next_month - timedelta(seconds=1)

        sites = self._fetch_site_master(user_role, user_ctmid, user_aid, request)

        only_solar_presence = request.GET.get("only_solar_presence", "").strip().lower() in ("1", "true", "yes")
        if only_solar_presence:
            sites = [s for s in sites if s.get("has_solar_presence")]

        site_ids = [s["site_id"] for s in sites if s["site_id"]]
        ip_addresses = [s["ip_address"] for s in sites if s.get("ip_address")]

        readings = self._fetch_readings(ip_addresses, period_start, period_end)
        integration_dates = self._fetch_integration_dates(site_ids)

        by_site = {}
        for r in readings:
            by_site.setdefault(r["site_id"], []).append(r)

        rows = []
        for site in sites:
            sid = site["site_id"]
            site_readings = by_site.get(sid, [])

            if site_readings:
                first, last = site_readings[0], site_readings[-1]

                start_kwh, end_kwh = self._first_last_valid(site_readings, "solar_energy")
                start_rn, end_rn = self._first_last_valid(site_readings, "solar_rn_hrs")

                total_units = (
                    round(end_kwh - start_kwh, 2)
                    if start_kwh is not None and end_kwh is not None
                    else None
                )
                run_hours = (
                    round(end_rn - start_rn, 2)
                    if start_rn is not None and end_rn is not None
                    else None
                )
                no_of_days = len({self._fmt_dt(r["created_at"], "%Y-%m-%d") for r in site_readings})
                reading_start_date = self._fmt_dt(first["created_at"], "%Y-%m-%d")
                reading_end_date = self._fmt_dt(last["created_at"], "%Y-%m-%d")
            else:
                first = last = None
                start_kwh = end_kwh = total_units = run_hours = None
                no_of_days = 0
                reading_start_date = reading_end_date = None

            rows.append({
                "global_id": site["global_id"],
                "site_name": site["site_name"],
                "circle": site["circle"],
                "solar_integration_date": self._fmt_dt(
                    integration_dates.get(sid), "%Y-%m-%d"
                ),
                "solar_installation_date": self._fmt_dt(
                    site.get("solar_installation_date"), "%Y-%m-%d"
                ),
                "solar_presence": site.get("solar_presence_raw"),
                "has_solar_presence": site.get("has_solar_presence", False),
                "total_kw_solar": site.get("total_kw_solar"),
                "number_of_panels": site.get("number_of_panels"),
                "number_of_mppt": site.get("number_of_mppt"),
                "last_maintenance_date": self._fmt_dt(
                    site.get("last_maintenance_date"), "%Y-%m-%d"
                ),
                "total_units_of_solar": site.get("total_units_of_solar"),
                "solar_reading_start_date": reading_start_date,
                "solar_reading_end_date": reading_end_date,
                "solar_no_of_days": no_of_days,
                "solar_start_kwh": start_kwh,
                "solar_end_kwh": end_kwh,
                "total_solar_units": total_units,
                "solar_run_hours": run_hours,
                "remarks": "",
                "extra": self._extra_params(site_readings),
                "all_readings": self._serialize_readings(site_readings),
                "debug_raw_start_kwh": start_kwh,
                "debug_raw_end_kwh": end_kwh,
                "has_solar_data": integration_dates.get(sid) is not None,
            })

        only_with_data = request.GET.get("only_with_data", "").strip().lower() in ("1", "true", "yes")
        if only_with_data:
            rows = [r for r in rows if r["has_solar_data"]]

        meta = {
            "period_start": period_start.strftime("%Y-%m-%d"),
            "period_end": period_end.strftime("%Y-%m-%d"),
            "sites_considered": len(sites),
            "readings_fetched": len(readings),
        }
        return rows, meta

    @classmethod
    def _extra_params(cls, readings):
        if not readings:
            return None
        return {
            "solar_voltage": cls._last_valid_raw(readings, "solar_voltage"),
            "solar_current": cls._last_valid_raw(readings, "solar_current"),
            "solar_bb_rn_hrs": cls._last_valid_raw(readings, "solar_bb_rn_hrs"),
            "solar_eb_rn_hrs": cls._last_valid_raw(readings, "solar_eb_rn_hrs"),
            "solar_dg_rn_hrs": cls._last_valid_raw(readings, "solar_dg_rn_hrs"),
            "mppt_installed": cls._last_valid_raw(readings, "mppt_installed"),
            "active_mppt_modules": cls._last_valid_raw(readings, "active_mppt_modules"),
            "mppt1_energy": cls._last_valid_raw(readings, "mppt1_energy"),
            "mppt2_energy": cls._last_valid_raw(readings, "mppt2_energy"),
            "mppt3_energy": cls._last_valid_raw(readings, "mppt3_energy"),
            "mppt4_energy": cls._last_valid_raw(readings, "mppt4_energy"),
            "mppt5_energy": cls._last_valid_raw(readings, "mppt5_energy"),
        }


# ----------------------------------------------------------------------
# Daily report
# ----------------------------------------------------------------------
class SolarDailyReportAPIView(SolarReportBase):
    """
    GET /api/solar-report/daily/

    Query params:
        start_date=YYYY-MM-DD
        end_date=YYYY-MM-DD
        (defaults to the current day if omitted)
        only_solar_presence=1  only sites flagged solar_presence='yes'
                                in sn_master_inc_data
        + the site filters handled by _fetch_site_master (now includes
          imei and ctmids too)
    """

    def get(self, request, *args, **kwargs):
        try:
            user_ctmid, user_aid, user_role = self._get_user_context(request)
        except PermissionError:
            return JsonResponse({"error": "Authentication required."}, status=401)

        rows, meta = self._build_report(request, user_role, user_ctmid, user_aid)
        return JsonResponse({"rows": rows, "period": meta})

    def _build_report(self, request, user_role, user_ctmid, user_aid):
        start_param = request.GET.get("start_date", "").strip()
        end_param = request.GET.get("end_date", "").strip()
        today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
        period_start = (
            datetime.strptime(start_param, "%Y-%m-%d") if start_param else today
        )
        end_date_only = (
            datetime.strptime(end_param, "%Y-%m-%d") if end_param else today
        )
        period_end = end_date_only + timedelta(hours=23, minutes=59, seconds=59)

        sites = self._fetch_site_master(user_role, user_ctmid, user_aid, request)

        only_solar_presence = request.GET.get("only_solar_presence", "").strip().lower() in ("1", "true", "yes")
        if only_solar_presence:
            sites = [s for s in sites if s.get("has_solar_presence")]

        ip_addresses = [s["ip_address"] for s in sites if s.get("ip_address")]

        readings = self._fetch_readings(ip_addresses, period_start, period_end)

        by_site = {}
        for r in readings:
            by_site.setdefault(r["site_id"], []).append(r)

        site_lookup = {s["site_id"]: s for s in sites}

        unmatched_site_ids = sorted(sid for sid in by_site if sid not in site_lookup)

        rows = []
        for sid, site_readings in by_site.items():
            site = site_lookup.get(sid) or {
                "global_id": f"(unmatched: {sid})",
                "site_name": "Unknown — no matching tracker-master row",
                "circle": None,
                "solar_installation_date": None,
                "solar_presence_raw": None,
                "has_solar_presence": False,
                "total_kw_solar": None,
                "number_of_panels": None,
                "number_of_mppt": None,
                "last_maintenance_date": None,
                "total_units_of_solar": None,
            }
            by_day = {}
            for r in site_readings:
                day_key = self._fmt_dt(r["created_at"], "%Y-%m-%d")
                by_day.setdefault(day_key, []).append(r)

            running_total = 0.0
            for day in sorted(by_day.keys()):
                day_readings = by_day[day]
                first, last = day_readings[0], day_readings[-1]

                start_kwh, end_kwh = self._first_last_valid(day_readings, "solar_energy")
                start_rn, end_rn = self._first_last_valid(day_readings, "solar_rn_hrs")

                solar_units = (
                    round(end_kwh - start_kwh, 2)
                    if start_kwh is not None and end_kwh is not None
                    else None
                )
                run_hours = (
                    round(end_rn - start_rn, 2)
                    if start_rn is not None and end_rn is not None
                    else None
                )
                if end_kwh is not None:
                    running_total = end_kwh

                rows.append({
                    "global_id": site.get("global_id"),
                    "site_name": site.get("site_name"),
                    "circle": site.get("circle"),
                    "solar_installation_date": self._fmt_dt(
                        site.get("solar_installation_date"), "%Y-%m-%d"
                    ),
                    "solar_presence": site.get("solar_presence_raw"),
                    "has_solar_presence": site.get("has_solar_presence", False),
                    "total_kw_solar": site.get("total_kw_solar"),
                    "number_of_panels": site.get("number_of_panels"),
                    "number_of_mppt": site.get("number_of_mppt"),
                    "last_maintenance_date": self._fmt_dt(
                        site.get("last_maintenance_date"), "%Y-%m-%d"
                    ),
                    "total_units_of_solar": site.get("total_units_of_solar"),
                    "date": day,
                    "solar_reading_start_time": self._fmt_dt(first["created_at"], "%H:%M:%S"),
                    "solar_reading_end_time": self._fmt_dt(last["created_at"], "%H:%M:%S"),
                    "solar_units": solar_units,
                    "solar_run_hours": run_hours,
                    "remarks": "",
                    "accumulative_data": round(running_total, 2),
                    "extra": SolarMonthlyReportAPIView._extra_params(day_readings),
                    "all_readings": SolarMonthlyReportAPIView._serialize_readings(day_readings),
                    "debug_raw_start_kwh": start_kwh,
                    "debug_raw_end_kwh": end_kwh,
                })

        rows.sort(key=lambda r: (r["site_name"] or "", r["date"] or ""))

        meta = {
            "period_start": period_start.strftime("%Y-%m-%d"),
            "period_end": end_date_only.strftime("%Y-%m-%d"),
            "sites_considered": len(sites),
            "readings_fetched": len(readings),
            "sites_with_readings_today": len(by_site),
            "unmatched_site_ids": unmatched_site_ids[:10],
        }
        return rows, meta






# ----------------------------------------------------------------------
# Excel export (both report types share one builder)
# ----------------------------------------------------------------------
class ExportSolarReportExcel(View):
    """
    GET /export_solar_report_excel/?report_type=monthly|daily&...filters

    Reuses SolarMonthlyReportAPIView / SolarDailyReportAPIView to build the
    row data, then writes it out the same way export_sites_excel does.

    Now also includes Solar Presence / Total KW Solar / No. of Panels /
    No. of MPPT / Last Maintenance Date columns (both report types),
    sourced from sn_master_inc_data via _fetch_site_master.
    """

    def get(self, request, *args, **kwargs):
        report_type = request.GET.get("report_type", "monthly").strip().lower()

        view = (
            SolarMonthlyReportAPIView() if report_type == "monthly" else SolarDailyReportAPIView()
        )
        try:
            user_ctmid, user_aid, user_role = view._get_user_context(request)
        except PermissionError:
            return JsonResponse({"error": "Authentication required."}, status=401)

        rows, meta = view._build_report(request, user_role, user_ctmid, user_aid)

        if report_type == "monthly":
            headers = [
                "Global ID", "Site Name", "Circle", "Solar Integration Date",
                "Solar Reading Start Date", "Solar Reading End Date",
                "Solar No of Days", "Solar Start KWH Reading",
                "Solar End KWH Reading", "Total Solar Units",
                "Solar (Run Hours)", "Solar Presence", "Total KW Solar",
                "No. of Panels", "No. of MPPT", "Last Maintenance Date",
                "Remarks if Any",
            ]
            field_order = [
                "global_id", "site_name", "circle", "solar_integration_date",
                "solar_reading_start_date", "solar_reading_end_date",
                "solar_no_of_days", "solar_start_kwh", "solar_end_kwh",
                "total_solar_units", "solar_run_hours", "solar_presence",
                "total_kw_solar", "number_of_panels", "number_of_mppt",
                "last_maintenance_date", "remarks",
            ]
            sheet_title = "Solar Monthly Report"
        else:
            headers = [
                "Global ID", "Site Name", "Circle", "Date",
                "Solar Reading Start Time", "Solar Reading End Time",
                "Solar Units", "Solar (Run Hours)", "Solar Presence",
                "Total KW Solar", "No. of Panels", "No. of MPPT",
                "Last Maintenance Date", "Remarks if Any",
                "Accumulative Data",
            ]
            field_order = [
                "global_id", "site_name", "circle", "date",
                "solar_reading_start_time", "solar_reading_end_time",
                "solar_units", "solar_run_hours", "solar_presence",
                "total_kw_solar", "number_of_panels", "number_of_mppt",
                "last_maintenance_date", "remarks",
                "accumulative_data",
            ]
            sheet_title = "Solar Daily Report"

        return self._build_excel(rows, field_order, headers, sheet_title, meta)

    @staticmethod
    def _build_excel(rows, field_order, headers, sheet_title, meta):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = sheet_title[:31]

        header_fill = PatternFill(start_color="89C2D9", end_color="89C2D9", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=12)
        thin_border = Border(
            left=Side(style="thin"), right=Side(style="thin"),
            top=Side(style="thin"), bottom=Side(style="thin"),
        )

        last_col_letter = openpyxl.utils.get_column_letter(len(headers))
        ws.merge_cells(f"A1:{last_col_letter}1")
        title_cell = ws["A1"]
        title_cell.value = sheet_title
        title_cell.font = Font(bold=True, size=14, color="2C3E50")
        title_cell.alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells(f"A2:{last_col_letter}2")
        info_cell = ws["A2"]
        info_cell.value = (
            f"Period: {meta.get('period_start', '-')} to {meta.get('period_end', '-')}  |  "
            f"Generated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        )
        info_cell.font = Font(size=10, italic=True, color="7F8C8D")
        info_cell.alignment = Alignment(horizontal="center")

        ws.append([])
        ws.append(headers)
        for cell in ws[4]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

        for row_data in rows:
            ws.append([row_data.get(f, "") for f in field_order])

        for row in ws.iter_rows(min_row=5, max_row=ws.max_row):
            for cell in row:
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center")

        for i in range(1, len(headers) + 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 20

        response = HttpResponse(
            content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        filename = f"{sheet_title.lower().replace(' ', '_')}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        response["Content-Disposition"] = f'attachment; filename="{filename}"'
        wb.save(response)
        return response


from django.shortcuts import render


def solar_report_page(request):
    """Plain page render for solar_report.html — the page itself calls the
    JSON endpoints above via fetch(), so nothing needs to be passed in here."""
    
    state_data = get_state_for_filter(request)
    
    return render(request, "home/solar_report.html", {'state_data' : state_data})
    
    
    
def dcem_daily(request):
    return render(request, "dcem/dcem_daily.html")
    

def get_dcem_daily_report_api(request):
    """JSON API to get DCEM daily report logs from sn_event, merged with site info
    from tpms_tracker_master. Mirrors get_historical_alarms_api's structure/filters.
    """

    # --- User session ---
    user_data = request.session.get('user_data', [])
    if not user_data:
        return JsonResponse({
            'success': False,
            'error': 'User not authenticated',
            'logs': [],
            'total_logs': 0
        })

    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_aid = request.session.get("user_id")
    user_role = request.session.get("role")

    print(f"[get_dcem_daily_report_api] DEBUG: user_role={user_role}, ctmid={user_ctmid}, aid={user_aid}")

    # -----------------------------
    # Get filter parameters
    # -----------------------------
    state_id = request.GET.get('state_id', '').strip()
    dist_id = request.GET.get('district_id', '').strip()
    cluster_id = request.GET.get('cluster_id', '').strip()
    site_id_param = request.GET.get('site_id', '').strip()
    imei_param = request.GET.get('imei', '').strip()
    site_name = request.GET.get('site_name', '').strip()
    global_id = request.GET.get('global_id', '').strip()

    # sn_event specific filters
    from_date = request.GET.get('date_from', '').strip()
    to_date = request.GET.get('date_to', '').strip()
    search = request.GET.get('search', '').strip()

    # Pagination
    page = int(request.GET.get('page', 1))
    limit = int(request.GET.get('limit', 100))
    offset = (page - 1) * limit

    # ------------------------------------------------------------------
    # STEP 1: GET SITES FROM third_db (for site information)
    # ------------------------------------------------------------------
    site_query = """
        SELECT 
            m.site_id,
            m.site_name,
            m.gsm_imei_no AS imei,
            m.globel_id,
            s.state_name,
            d.district_name,
            c.cluster_name,
            m.site_type,
            m.ctmid, m.state_id, m.dist_id, m.cluster_id,
            m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5
        FROM tpms_tracker_master m
        LEFT JOIN tpms_state_master s ON m.state_id = s.state_id
        LEFT JOIN tpms_district_master d ON m.dist_id = d.dist_id
        LEFT JOIN tpms_cluster_master c ON m.cluster_id = c.cluster_id
        WHERE m.ptye = 6
          AND m.gsm_imei_no IS NOT NULL
          AND m.gsm_imei_no != ''
    """
    site_params = []

    # -----------------------------
    # User-specific filters
    # -----------------------------
    if user_role == "Superadmin":
        # Superadmin: No ctmid or aid filters
        print("[get_dcem_daily_report_api] Superadmin - no user filters")
        pass
    elif user_role == "NationalLevel" and user_ctmid:
        # NationalLevel: Filter by ctmid only
        site_query += " AND m.ctmid = %s"
        site_params.append(user_ctmid)
        print(f"[get_dcem_daily_report_api] NationalLevel - filtering by ctmid={user_ctmid}")
    elif user_ctmid and user_aid:
        # Other roles: Filter by ctmid AND aid
        site_query += " AND m.ctmid = %s AND (%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))"
        site_params.append(user_ctmid)
        site_params.append(user_aid)
        print(f"[get_dcem_daily_report_api] {user_role} - filtering by ctmid={user_ctmid} AND aid={user_aid}")
    else:
        # Invalid user data
        site_query += " AND 1=0"
        print("[get_dcem_daily_report_api] WARNING: Invalid user data")

    # -----------------------------
    # Optional site filters
    # -----------------------------
    if state_id:
        site_query += " AND m.state_id = %s"
        site_params.append(state_id)
    if dist_id:
        site_query += " AND m.dist_id = %s"
        site_params.append(dist_id)
    if cluster_id:
        site_query += " AND m.cluster_id = %s"
        site_params.append(cluster_id)
    if site_id_param:
        site_query += " AND m.site_id = %s"
        site_params.append(site_id_param)
    if imei_param:
        site_query += " AND m.gsm_imei_no = %s"
        site_params.append(imei_param)
    if site_name:
        site_query += " AND m.site_name LIKE %s"
        site_params.append(f"%{site_name}%")
    if global_id:
        site_query += " AND m.globel_id = %s"
        site_params.append(global_id)

    print(f"[get_dcem_daily_report_api] Site Query: {site_query}")
    print(f"[get_dcem_daily_report_api] Site Params: {site_params}")

    # Execute site query on third_db to get site map
    site_map = {}
    try:
        with connections['third_db'].cursor() as cursor:
            cursor.execute(site_query, site_params)
            sites = dictfetchall(cursor)
            for site in sites:
                site_map[site['imei']] = {
                    'site_id': site['site_id'],
                    'site_name': site['site_name'],
                    'globel_id': site.get('globel_id'),
                    'state_name': site.get('state_name'),
                    'district_name': site.get('district_name'),
                    'cluster_name': site.get('cluster_name'),
                    'site_type': site.get('site_type')
                }
        print(f"[get_dcem_daily_report_api] Found {len(site_map)} sites")
    except Exception as e:
        print(f"Error fetching sites from third_db: {e}")
        import traceback
        traceback.print_exc()
        return JsonResponse({
            'success': False,
            'error': str(e),
            'logs': [],
            'total_logs': 0
        })

    if not site_map:
        return JsonResponse({
            'success': True,
            'logs': [],
            'total_logs': 0,
            'page': page,
            'limit': limit,
            'total_pages': 0,
            'has_next': False,
            'has_previous': False
        })

    # ------------------------------------------------------------------
    # STEP 2: GET DCEM LOGS FROM sn_event (adjust db alias below if it
    # lives somewhere other than fifth_db)
    # ------------------------------------------------------------------
    imei_list = list(site_map.keys())

    if not imei_list:
        return JsonResponse({
            'success': True,
            'logs': [],
            'total_logs': 0,
            'page': page,
            'limit': limit,
            'total_pages': 0,
            'has_next': False,
            'has_previous': False
        })

    placeholders = ', '.join(['%s'] * len(imei_list))

    # Base WHERE clause for both count and main query
    base_where = f"imei IN ({placeholders})"
    count_where = base_where
    logs_where = base_where

    # Collect parameters for count and logs queries
    count_params = imei_list.copy()
    log_params = imei_list.copy()

    # Add date range filter (on created_dt)
    if from_date:
        date_condition = " AND DATE(created_dt) >= %s"
        count_where += date_condition
        logs_where += date_condition
        count_params.append(from_date)
        log_params.append(from_date)

    if to_date:
        date_condition = " AND DATE(created_dt) <= %s"
        count_where += date_condition
        logs_where += date_condition
        count_params.append(to_date)
        log_params.append(to_date)

    # Add search by IMEI or site_id if provided
    if search:
        search_condition = " AND (imei LIKE %s OR site_id LIKE %s)"
        count_where += search_condition
        logs_where += search_condition
        search_pattern = f"%{search}%"
        count_params.extend([search_pattern, search_pattern])
        log_params.extend([search_pattern, search_pattern])

    # Count query for pagination
    count_query = f"""
        SELECT COUNT(*) as total
        FROM sn_event
        WHERE {count_where}
    """

    # Main query for DCEM logs
    logs_query = f"""
        SELECT 
            id,
            ip_address,
            imei,
            site_id,
            volt,
            temp,
            vdc,
            idc1,
            idc2,
            idc3,
            idc4,
            ipc1,
            ipc2,
            ipc3,
            ipc4,
            kwh1,
            kwh2,
            kwh3,
            kwh4,
            sig,
            created_dt
        FROM sn_event
        WHERE {logs_where}
        ORDER BY created_dt DESC
        LIMIT %s OFFSET %s
    """

    # Add pagination parameters for logs query
    log_params.extend([limit, offset])

    print(f"[get_dcem_daily_report_api] Count Query: {count_query}")
    print(f"[get_dcem_daily_report_api] Count Params: {count_params}")
    print(f"[get_dcem_daily_report_api] Logs Query: {logs_query}")
    print(f"[get_dcem_daily_report_api] Logs Params: {log_params}")

    try:
        with connections['fifth_db'].cursor() as cursor:
            # Get total count
            cursor.execute(count_query, count_params)
            count_result = cursor.fetchone()
            total_logs = count_result[0] if count_result else 0

            # Get logs
            cursor.execute(logs_query, log_params)
            log_rows = dictfetchall(cursor)

            print(f"[get_dcem_daily_report_api] Found {len(log_rows)} logs out of {total_logs} total")

            # Merge with site information and format
            merged_logs = []
            for log in log_rows:
                imei_val = log['imei']
                site_info = site_map.get(imei_val, {})

                # Format datetime object
                if log.get('created_dt') and hasattr(log['created_dt'], 'isoformat'):
                    log['created_dt'] = log['created_dt'].isoformat()

                merged_log = {
                    **log,
                    'site_name': site_info.get('site_name'),
                    'global_id': site_info.get('globel_id'),
                    'state': site_info.get('state_name'),
                    'district_name': site_info.get('district_name'),
                    'cluster_name': site_info.get('cluster_name'),
                    'site_type': site_info.get('site_type'),
                    'created_date': log.get('created_dt'),
                }
                merged_logs.append(merged_log)

            total_pages = (total_logs + limit - 1) // limit if limit > 0 else 1

            return JsonResponse({
                'success': True,
                'logs': merged_logs,
                'total_logs': total_logs,
                'page': page,
                'limit': limit,
                'total_pages': total_pages,
                'has_next': page < total_pages,
                'has_previous': page > 1,
                'filters_applied': {
                    'state_id': state_id or None,
                    'district_id': dist_id or None,
                    'cluster_id': cluster_id or None,
                    'site_id': site_id_param or None,
                    'imei': imei_param or None,
                    'site_name': site_name or None,
                    'global_id': global_id or None,
                    'from_date': from_date or None,
                    'to_date': to_date or None,
                    'search': search or None
                }
            })

    except Exception as e:
        print(f"Error fetching DCEM logs from fifth_db: {e}")
        import traceback
        traceback.print_exc()
        return JsonResponse({
            'success': False,
            'error': str(e),
            'logs': [],
            'total_logs': 0
        })
        


import io
from datetime import datetime

from django.http import JsonResponse, HttpResponse
from django.db import connections

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


def export_dcem_daily_report_api(request):
    """Export DCEM daily report logs (sn_event, merged with site info from
    tpms_tracker_master) to an Excel file. Applies the same filters as
    get_dcem_daily_report_api, but returns ALL matching rows (no pagination).
    """

    # --- User session ---
    user_data = request.session.get('user_data', [])
    if not user_data:
        return JsonResponse({
            'success': False,
            'error': 'User not authenticated'
        })

    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_aid = request.session.get("user_id")
    user_role = request.session.get("role")

    print(f"[export_dcem_daily_report_api] DEBUG: user_role={user_role}, ctmid={user_ctmid}, aid={user_aid}")

    # -----------------------------
    # Get filter parameters (same as get_dcem_daily_report_api)
    # -----------------------------
    state_id = request.GET.get('state_id', '').strip()
    dist_id = request.GET.get('district_id', '').strip()
    cluster_id = request.GET.get('cluster_id', '').strip()
    site_id_param = request.GET.get('site_id', '').strip()
    imei_param = request.GET.get('imei', '').strip()
    site_name = request.GET.get('site_name', '').strip()
    global_id = request.GET.get('global_id', '').strip()

    # sn_event specific filters
    from_date = request.GET.get('date_from', '').strip()
    to_date = request.GET.get('date_to', '').strip()
    search = request.GET.get('search', '').strip()

    # Safety cap so an unfiltered export can't lock up the worker/DB.
    # Bump this (or remove it) if you need larger exports.
    max_export_rows = int(request.GET.get('max_rows', 50000))

    # ------------------------------------------------------------------
    # STEP 1: GET SITES FROM third_db (for site information)
    # ------------------------------------------------------------------
    site_query = """
        SELECT 
            m.site_id,
            m.site_name,
            m.gsm_imei_no AS imei,
            m.globel_id,
            s.state_name,
            d.district_name,
            c.cluster_name,
            m.site_type,
            m.ctmid, m.state_id, m.dist_id, m.cluster_id,
            m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5
        FROM tpms_tracker_master m
        LEFT JOIN tpms_state_master s ON m.state_id = s.state_id
        LEFT JOIN tpms_district_master d ON m.dist_id = d.dist_id
        LEFT JOIN tpms_cluster_master c ON m.cluster_id = c.cluster_id
        WHERE m.ptye = 6
          AND m.gsm_imei_no IS NOT NULL
          AND m.gsm_imei_no != ''
    """
    site_params = []

    # -----------------------------
    # User-specific filters
    # -----------------------------
    if user_role == "Superadmin":
        print("[export_dcem_daily_report_api] Superadmin - no user filters")
        pass
    elif user_role == "NationalLevel" and user_ctmid:
        site_query += " AND m.ctmid = %s"
        site_params.append(user_ctmid)
        print(f"[export_dcem_daily_report_api] NationalLevel - filtering by ctmid={user_ctmid}")
    elif user_ctmid and user_aid:
        site_query += " AND m.ctmid = %s AND (%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))"
        site_params.append(user_ctmid)
        site_params.append(user_aid)
        print(f"[export_dcem_daily_report_api] {user_role} - filtering by ctmid={user_ctmid} AND aid={user_aid}")
    else:
        site_query += " AND 1=0"
        print("[export_dcem_daily_report_api] WARNING: Invalid user data")

    # -----------------------------
    # Optional site filters
    # -----------------------------
    if state_id:
        site_query += " AND m.state_id = %s"
        site_params.append(state_id)
    if dist_id:
        site_query += " AND m.dist_id = %s"
        site_params.append(dist_id)
    if cluster_id:
        site_query += " AND m.cluster_id = %s"
        site_params.append(cluster_id)
    if site_id_param:
        site_query += " AND m.site_id = %s"
        site_params.append(site_id_param)
    if imei_param:
        site_query += " AND m.gsm_imei_no = %s"
        site_params.append(imei_param)
    if site_name:
        site_query += " AND m.site_name LIKE %s"
        site_params.append(f"%{site_name}%")
    if global_id:
        site_query += " AND m.globel_id = %s"
        site_params.append(global_id)

    print(f"[export_dcem_daily_report_api] Site Query: {site_query}")
    print(f"[export_dcem_daily_report_api] Site Params: {site_params}")

    # Execute site query on third_db to get site map
    site_map = {}
    try:
        with connections['third_db'].cursor() as cursor:
            cursor.execute(site_query, site_params)
            sites = dictfetchall(cursor)
            for site in sites:
                site_map[site['imei']] = {
                    'site_id': site['site_id'],
                    'site_name': site['site_name'],
                    'globel_id': site.get('globel_id'),
                    'state_name': site.get('state_name'),
                    'district_name': site.get('district_name'),
                    'cluster_name': site.get('cluster_name'),
                    'site_type': site.get('site_type')
                }
        print(f"[export_dcem_daily_report_api] Found {len(site_map)} sites")
    except Exception as e:
        print(f"Error fetching sites from third_db: {e}")
        import traceback
        traceback.print_exc()
        return JsonResponse({'success': False, 'error': str(e)})

    if not site_map:
        return _empty_workbook_response()

    # ------------------------------------------------------------------
    # STEP 2: GET DCEM LOGS FROM sn_event (adjust db alias if needed)
    # ------------------------------------------------------------------
    imei_list = list(site_map.keys())
    if not imei_list:
        return _empty_workbook_response()

    placeholders = ', '.join(['%s'] * len(imei_list))
    logs_where = f"imei IN ({placeholders})"
    log_params = imei_list.copy()

    if from_date:
        logs_where += " AND DATE(created_dt) >= %s"
        log_params.append(from_date)

    if to_date:
        logs_where += " AND DATE(created_dt) <= %s"
        log_params.append(to_date)

    if search:
        logs_where += " AND (imei LIKE %s OR site_id LIKE %s)"
        search_pattern = f"%{search}%"
        log_params.extend([search_pattern, search_pattern])

    logs_query = f"""
        SELECT 
            imei,
            site_id,
            idc1,
            idc2,
            idc3,
            idc4,
            kwh1,
            kwh2,
            kwh3,
            kwh4,
            created_dt
        FROM sn_event
        WHERE {logs_where}
        ORDER BY created_dt DESC
        LIMIT %s
    """
    log_params.append(max_export_rows)

    print(f"[export_dcem_daily_report_api] Logs Query: {logs_query}")
    print(f"[export_dcem_daily_report_api] Logs Params: {log_params}")

    try:
        with connections['fifth_db'].cursor() as cursor:
            cursor.execute(logs_query, log_params)
            log_rows = dictfetchall(cursor)
        print(f"[export_dcem_daily_report_api] Found {len(log_rows)} logs to export")
    except Exception as e:
        print(f"Error fetching DCEM logs from fifth_db: {e}")
        import traceback
        traceback.print_exc()
        return JsonResponse({'success': False, 'error': str(e)})

    # ------------------------------------------------------------------
    # STEP 3: BUILD EXCEL WORKBOOK
    # ------------------------------------------------------------------
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DCEM Daily Report"

    headers = [
        "Site Name", "Global ID", "IMEI", "State",
        "IDC1", "IDC2", "IDC3", "IDC4",
        "KWH1", "KWH2", "KWH3", "KWH4",
        "Created Date"
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="A9D6E5", end_color="A9D6E5", fill_type="solid")
    header_font = Font(bold=True, color="233344")
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for log in log_rows:
        site_info = site_map.get(log['imei'], {})
        created_dt = log.get('created_dt')
        if isinstance(created_dt, datetime):
            created_dt_display = created_dt.strftime('%Y-%m-%d %H:%M:%S')
        else:
            created_dt_display = created_dt or 'N/A'

        ws.append([
            site_info.get('site_name') or 'N/A',
            site_info.get('globel_id') or 'N/A',
            log.get('imei') or 'N/A',
            site_info.get('state_name') or 'N/A',
            log.get('idc1'),
            log.get('idc2'),
            log.get('idc3'),
            log.get('idc4'),
            log.get('kwh1'),
            log.get('kwh2'),
            log.get('kwh3'),
            log.get('kwh4'),
            created_dt_display,
        ])

    # Auto-size columns roughly based on header length / content
    for col_idx, header in enumerate(headers, start=1):
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = max(14, len(header) + 4)

    ws.freeze_panes = "A2"

    # ------------------------------------------------------------------
    # STEP 4: RETURN AS DOWNLOADABLE FILE
    # ------------------------------------------------------------------
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    filename = f"dcem_daily_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    response = HttpResponse(
        buffer.read(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response


def _empty_workbook_response():
    """Return an empty (headers-only) DCEM report workbook when no sites
    match the filters, so the download still succeeds cleanly."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DCEM Daily Report"
    headers = [
        "Site Name", "Global ID", "IMEI", "State",
        "IDC1", "IDC2", "IDC3", "IDC4",
        "KWH1", "KWH2", "KWH3", "KWH4",
        "Created Date"
    ]
    ws.append(headers)
    header_fill = PatternFill(start_color="A9D6E5", end_color="A9D6E5", fill_type="solid")
    header_font = Font(bold=True, color="233344")
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    filename = f"dcem_daily_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    response = HttpResponse(
        buffer.read(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response
    
    


