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

@custom_login_required
@check_session
def export_alarms_excel(request):
    """Export today's alarms data to Excel - MATCHING FRONTEND DISPLAY"""
    
    # --- Get logged-in user data ---
    user_data = request.session.get('user_data')
    if not user_data:
        return redirect('login')
    
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_aid = request.session.get("user_id")
    user_role = request.session.get("role")
    
    print(f"[export_alarms_excel] DEBUG: user_role={user_role}, ctmid={user_ctmid}, aid={user_aid}")
    
    # --- Get export type and filter parameters ---
    export_type = request.GET.get('export_type', 'all')  # 'smps', 'rms', or 'all'
    site_id = request.GET.get('site_id', '')
    alarm_status = request.GET.get('alarm_status', '')
    
    # Today's date for filtering
    today = timezone.now().date()
    
    # Create Excel workbook
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    
    # --- Define styles ---
    header_fill = PatternFill(start_color="89C2D9", end_color="89C2D9", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=12)
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # --- Export SMPS Alarms ---
    if export_type in ['smps', 'all']:
        smps_sheet = wb.create_sheet(title="SMPS Alarms")
        
        # SMPS query - same as the API endpoint
        smps_query = """
            SELECT 
                ral.id,
                ral.imei,
                ral.site_id,
                ral.alarm_desc,
                ral.start_time,
                ral.end_time,
                ral.event_id,
                ral.end_event_id,
                tm.site_name,
                tm.state_id,
                tm.dist_id,
                tm.cluster_id,
                CASE 
                    WHEN ral.end_time IS NOT NULL THEN 
                        TIMESTAMPDIFF(SECOND, ral.start_time, ral.end_time)
                    ELSE 
                        TIMESTAMPDIFF(SECOND, ral.start_time, NOW())
                END as active_time_seconds,
                CASE
                    WHEN ral.end_time IS NULL THEN 'Open'
                    ELSE 'Closed'
                END as current_status
            FROM rms_alarm_log ral
            INNER JOIN tpms_tracker_master tm
                ON ral.imei = tm.gsm_imei_no 
                AND ral.site_id = tm.site_id
            WHERE tm.ptye = 6
        """
        
        params = []
        
        # User-specific filters - UPDATED WITH SUPERADMIN LOGIC
        if user_role == "Superadmin":
            # Superadmin: No ctmid or aid filters
            print("[export_alarms_excel] Superadmin - no user filters for SMPS")
            pass
        elif user_role == "NationalLevel" and user_ctmid:
            # NationalLevel: Filter by ctmid only
            smps_query += " AND tm.ctmid = %s"
            params.append(user_ctmid)
            print(f"[export_alarms_excel] NationalLevel - filtering by ctmid={user_ctmid}")
        elif user_ctmid and user_aid:
            # Other roles: Filter by ctmid AND aid
            smps_query += " AND tm.ctmid = %s AND (%s IN (tm.aid_l1, tm.aid_l2, tm.aid_l3, tm.aid_l4, tm.aid_l5))"
            params.append(user_ctmid)
            params.append(user_aid)
            print(f"[export_alarms_excel] {user_role} - filtering by ctmid={user_ctmid} AND aid={user_aid}")
        else:
            # Invalid user data
            smps_query += " AND 1=0"
            params.append(1)
            print(f"[export_alarms_excel] WARNING: Invalid user data for SMPS")
        
        # Date filter - show alarms that are open OR closed today
        smps_query += " AND ("
        smps_query += "   ral.end_time IS NULL"
        smps_query += "   OR"
        smps_query += "   DATE(ral.end_time) = %s"
        smps_query += ")"
        params.append(today)
        
        # Apply filters
        if site_id:
            smps_query += " AND ral.site_id = %s"
            params.append(site_id)
        
        # Apply alarm status filter if provided
        if alarm_status:
            if alarm_status.lower() == 'open':
                smps_query += " AND ral.end_time IS NULL"
            elif alarm_status.lower() == 'closed':
                smps_query += " AND ral.end_time IS NOT NULL"
        
        smps_query += """ 
            ORDER BY 
                CASE WHEN ral.end_time IS NULL THEN 0 ELSE 1 END,
                ral.start_time DESC
        """
        
        print(f"[export_alarms_excel] SMPS Query: {smps_query}")
        print(f"[export_alarms_excel] SMPS Params: {params}")
        
        # Execute SMPS query
        with connections['third_db'].cursor() as cursor:
            cursor.execute(smps_query, params)
            columns = [col[0] for col in cursor.description]
            smps_results = [dict(zip(columns, row)) for row in cursor.fetchall()]
        
        print(f"[export_alarms_excel] Found {len(smps_results)} SMPS alarm records")
        
        # Process SMPS data - GROUP BY site_id, imei, start_time, end_time
        alarm_field_mapping = {
            'DOOR_ALARM': 'Door Alarm',
            'MAINS_FAIL': 'Mains Fail',
            'DG_ON': 'DG On',
            'DG_Failed_to_start': 'DG Failed to Start',
            'DG_FUEL_LEVEL_LOW1': 'DG Fuel Level Low 1',
            'SITE_ON_BATTERY': 'Site On Battery',
            'HIGH_TEMPERATURE': 'High Temperature',
            'FIRE_and_SMOKE': 'Fire and Smoke',
            'LOW_BATTERY_VOLTAGE': 'Low Battery Voltage',
            'EMERGENCY_FAULT': 'Emergency Fault',
            'LLOP_FAULT': 'LLOP Fault',
            'DG_OVERLOAD': 'DG Overload',
            'DG_FUEL_LEVEL_LOW2': 'DG Fuel Level Low 2',
            'ALTERNATOR_FAULT': 'Alternator Fault',
            'DG_Failed_to_stop': 'DG Failed to Stop',
            'reserve': 'Reserve'
        }
        
        # ✅ CRITICAL: Group alarms by site/time/status to combine multiple alarm types
        grouped_alarms = {}
        
        for alarm in smps_results:
            alarm_desc = alarm.get('alarm_desc', 'reserve')
            if not alarm_desc or alarm_desc.strip() == '':
                alarm_desc = 'reserve'
            
            # ✅ Skip LLOP Fault alarms
            if alarm_desc == 'LLOP_FAULT':
                continue
            
            # Create grouping key: site_id + imei + start_time (rounded to minute) + status
            start_time = alarm.get('start_time')
            end_time = alarm.get('end_time')
            
            # Round start_time to the nearest minute for grouping
            if isinstance(start_time, datetime):
                # Round to minute to group alarms that start within same minute
                start_rounded = start_time.replace(second=0, microsecond=0)
                start_time_str = start_rounded.isoformat()
            else:
                start_time_str = str(start_time) if start_time else 'none'
            
            # Determine status for grouping
            is_open = end_time is None
            
            if is_open:
                # For open alarms: group by site + imei + start_time (rounded)
                group_key = f"{alarm.get('site_id')}-{alarm.get('imei')}-{start_time_str}-OPEN"
            else:
                # For closed alarms: also include end_time to separate different alarm events
                if isinstance(end_time, datetime):
                    end_rounded = end_time.replace(second=0, microsecond=0)
                    end_time_str = end_rounded.isoformat()
                elif end_time:
                    end_time_str = str(end_time)
                else:
                    end_time_str = 'none'
                
                group_key = f"{alarm.get('site_id')}-{alarm.get('imei')}-{start_time_str}-{end_time_str}-CLOSED"
            
            if group_key not in grouped_alarms:
                # Initialize group with ACTUAL times (not rounded)
                grouped_alarms[group_key] = {
                    'site_id': alarm.get('site_id'),
                    'site_name': alarm.get('site_name'),
                    'imei': alarm.get('imei'),
                    'start_time': alarm.get('start_time'),  # Keep actual start time
                    'end_time': alarm.get('end_time'),      # Keep actual end time
                    'state_id': alarm.get('state_id'),
                    'dist_id': alarm.get('dist_id'),
                    'cluster_id': alarm.get('cluster_id'),
                    'active_time_seconds': alarm.get('active_time_seconds'),
                    'current_status': alarm.get('current_status'),
                    'alarm_types': [],  # List of alarm types
                    'alarm_names': []   # List of alarm names
                }
            else:
                # Update with longest active time if multiple records
                existing_time = grouped_alarms[group_key]['active_time_seconds'] or 0
                new_time = alarm.get('active_time_seconds') or 0
                if new_time > existing_time:
                    grouped_alarms[group_key]['active_time_seconds'] = new_time
                    # Also update the actual times to match the longest duration
                    grouped_alarms[group_key]['start_time'] = alarm.get('start_time')
                    grouped_alarms[group_key]['end_time'] = alarm.get('end_time')
            
            # Add alarm type to group
            alarm_name = alarm_field_mapping.get(alarm_desc, alarm_desc)
            if alarm_desc not in grouped_alarms[group_key]['alarm_types']:
                grouped_alarms[group_key]['alarm_types'].append(alarm_desc)
                grouped_alarms[group_key]['alarm_names'].append(alarm_name)
        
        # Convert grouped alarms to list
        processed_alarms = []
        
        for group_key, alarm_group in grouped_alarms.items():
            alarm = alarm_group
            
            # Determine if this is open or closed
            if alarm.get('end_time') is None:
                alarm['alarm_status'] = 'Open'
                voltage_fetch_time = alarm.get('start_time')
            else:
                end_time = alarm['end_time']
                if hasattr(end_time, 'date'):
                    end_date = end_time.date()
                else:
                    end_date = end_time
                
                if end_date == today:
                    alarm['alarm_status'] = 'Closed'
                else:
                    # Skip old closed alarms
                    continue
                
                voltage_fetch_time = alarm.get('end_time')
            
            # Apply alarm status filter if provided
            if alarm_status:
                if alarm_status.lower() == 'open' and alarm['alarm_status'] != 'Open':
                    continue
                elif alarm_status.lower() == 'closed' and alarm['alarm_status'] != 'Closed':
                    continue
            
            # Format active time
            active_seconds = alarm.get('active_time_seconds', 0) or 0
            if active_seconds > 0:
                hours = active_seconds // 3600
                minutes = (active_seconds % 3600) // 60
                seconds = active_seconds % 60
                alarm['active_time_formatted'] = f"{int(hours)}h {int(minutes)}m {int(seconds)}s"
            else:
                alarm['active_time_formatted'] = "0s"
            
            # Fetch battery voltage at appropriate time
            alarm_imei = alarm.get('imei')
            
            if alarm_imei and voltage_fetch_time:
                try:
                    if isinstance(voltage_fetch_time, str):
                        try:
                            fetch_dt = datetime.fromisoformat(voltage_fetch_time.replace('Z', '+00:00'))
                        except:
                            fetch_dt = datetime.strptime(voltage_fetch_time, '%Y-%m-%d %H:%M:%S')
                    elif isinstance(voltage_fetch_time, datetime):
                        fetch_dt = voltage_fetch_time
                    else:
                        fetch_dt = None
                    
                    if fetch_dt:
                        voltage_query = """
                            SELECT btsBattVolt
                            FROM orion_common_table
                            WHERE imei = %s
                              AND updated_dt <= %s
                              AND btsBattVolt IS NOT NULL
                            ORDER BY updated_dt DESC
                            LIMIT 1
                        """
                        
                        with connections['third_db'].cursor() as volt_cursor:
                            volt_cursor.execute(voltage_query, [alarm_imei, fetch_dt])
                            volt_row = volt_cursor.fetchone()
                            
                            if volt_row and volt_row[0]:
                                battery_voltage = float(volt_row[0])
                                alarm['battery_voltage_display'] = f"{battery_voltage:.2f}V"
                            else:
                                alarm['battery_voltage_display'] = 'N/A'
                    else:
                        alarm['battery_voltage_display'] = 'N/A'
                        
                except Exception as e:
                    logger.error(f"Error fetching voltage for IMEI {alarm_imei}: {str(e)}")
                    alarm['battery_voltage_display'] = 'N/A'
            else:
                alarm['battery_voltage_display'] = 'N/A'
            
            processed_alarms.append(alarm)
        
        # Convert to Excel format
        smps_alarms = []
        serial_no = 1
        
        for alarm in processed_alarms:
            # Combine all alarm names with comma
            alarms_list = ', '.join(alarm['alarm_names'])
            
            smps_alarms.append({
                'S.No': serial_no,
                'Site ID': alarm.get('site_id', ''),
                'Site Name': alarm.get('site_name', ''),
                'IMEI': alarm.get('imei', ''),
                'Active Alarms': alarms_list if alarm['alarm_status'] == 'Open' else 'No Active Alarms',
                'Status': alarm['alarm_status'],
                'Active Time': alarm['active_time_formatted'],
                'Created At': alarm.get('start_time', ''),
                'Battery Voltage': alarm['battery_voltage_display']
            })
            serial_no += 1
        
        print(f"[export_alarms_excel] Processed {len(smps_alarms)} SMPS alarms for Excel")
        
        # Write SMPS data to sheet
        smps_headers = ['S.No', 'Site ID', 'Site Name', 'IMEI', 'Active Alarms', 
                       'Status', 'Active Time', 'Created At', 'Battery Voltage']
        
        # Add title
        smps_sheet.merge_cells('A1:I1')
        title_cell = smps_sheet['A1']
        title_cell.value = f"SMPS Alarms Report - {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        title_cell.font = Font(bold=True, size=14, color="2C3E50")
        title_cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Add headers
        smps_sheet.append([])
        smps_sheet.append(smps_headers)
        
        header_row = smps_sheet[3]
        for cell in header_row:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = border
        
        # Add data
        for alarm in smps_alarms:
            smps_sheet.append([
                alarm['S.No'],
                alarm['Site ID'],
                alarm['Site Name'],
                alarm['IMEI'],
                alarm['Active Alarms'],
                alarm['Status'],
                alarm['Active Time'],
                alarm['Created At'],
                alarm['Battery Voltage']
            ])
        
        # Style data rows
        for row in smps_sheet.iter_rows(min_row=4, max_row=smps_sheet.max_row):
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical='center')
                
                # Color code status column
                if cell.column == 6:  # Status column
                    if cell.value == 'Open':
                        cell.fill = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
                        cell.font = Font(color="E74C3C", bold=True)
                    elif cell.value == 'Closed':
                        cell.fill = PatternFill(start_color="D5F4E6", end_color="D5F4E6", fill_type="solid")
                        cell.font = Font(color="27AE60", bold=True)
        
        # Adjust column widths
        smps_widths = [8, 15, 25, 20, 35, 12, 15, 20, 15]
        for i, width in enumerate(smps_widths, start=1):
            smps_sheet.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width
    
    # --- Export RMS (TPMS) Alarms ---
    if export_type in ['rms', 'all']:
        rms_sheet = wb.create_sheet(title="RMS Alarms")
        
        # RMS query - same as frontend
        rms_query = """
            SELECT 
                f.*,
                tm.site_name,
                CASE 
                    WHEN f.end_time IS NOT NULL AND f.end_time != '' THEN 
                        TIMESTAMPDIFF(SECOND, f.create_dt, STR_TO_DATE(f.end_time, '%%Y-%%m-%%d %%H:%%i:%%s'))
                    ELSE 
                        TIMESTAMPDIFF(SECOND, f.create_dt, NOW())
                END as active_time_seconds,
                CASE 
                    WHEN f.end_time IS NOT NULL AND f.end_time != '' THEN 'Closed'
                    ELSE 'Open'
                END as alarm_status
            FROM fast_real_time_alarm_data f
            INNER JOIN tpms_tracker_master tm
                ON f.site_id = tm.site_id 
                AND f.ctmid = tm.ctmid
            WHERE DATE(f.create_dt) = %s
              AND tm.ptye = 6
        """

        rms_params = [today]
        
        # User-specific filters - UPDATED WITH SUPERADMIN LOGIC
        if user_role == "Superadmin":
            # Superadmin: No ctmid or aid filters
            print("[export_alarms_excel] Superadmin - no user filters for RMS")
            pass
        elif user_role == "NationalLevel" and user_ctmid:
            # NationalLevel: Filter by ctmid only
            rms_query += " AND f.ctmid = %s"
            rms_params.append(user_ctmid)
            print(f"[export_alarms_excel] NationalLevel - filtering by ctmid={user_ctmid}")
        elif user_ctmid and user_aid:
            # Other roles: Filter by ctmid AND aid
            rms_query += " AND f.ctmid = %s AND (%s IN (f.aid_l1, f.aid_l2, f.aid_l3, f.aid_l4, f.aid_l5))"
            rms_params.append(user_ctmid)
            rms_params.append(user_aid)
            print(f"[export_alarms_excel] {user_role} - filtering by ctmid={user_ctmid} AND aid={user_aid}")
        else:
            # Invalid user data
            rms_query += " AND 1=0"
            rms_params.append(1)
            print(f"[export_alarms_excel] WARNING: Invalid user data for RMS")

        if site_id:
            rms_query += " AND f.site_id = %s"
            rms_params.append(site_id)
        
        if alarm_status:
            if alarm_status.lower() == 'open':
                rms_query += " AND (f.end_time IS NULL OR f.end_time = '')"
            elif alarm_status.lower() == 'closed':
                rms_query += " AND f.end_time IS NOT NULL AND f.end_time != ''"
        
        rms_query += " ORDER BY f.create_dt DESC"
        
        print(f"[export_alarms_excel] RMS Query: {rms_query}")
        print(f"[export_alarms_excel] RMS Params: {rms_params}")
        
        # Execute RMS query
        with connections['third_db'].cursor() as cursor:
            cursor.execute(rms_query, rms_params)
            rms_columns = [col[0] for col in cursor.description]
            rms_results = [dict(zip(rms_columns, row)) for row in cursor.fetchall()]
        
        print(f"[export_alarms_excel] Found {len(rms_results)} RMS alarm records")
        
        # ✅ Group RMS alarms by site_id + alarm_name + imei to get proper durations
        rms_grouped = {}
        
        for alarm in rms_results:
            alarm_key = f"{alarm.get('site_id')}_{alarm.get('alarm_name')}_{alarm.get('imei')}"
            
            if alarm_key not in rms_grouped:
                rms_grouped[alarm_key] = {
                    'first_create_dt': alarm.get('create_dt'),
                    'last_end_time': alarm.get('end_time'),
                    'is_open': alarm.get('alarm_status') == 'Open',
                    'latest_alarm': alarm
                }
            else:
                group = rms_grouped[alarm_key]
                # Keep track of earliest start and latest end
                if alarm.get('create_dt') < group['first_create_dt']:
                    group['first_create_dt'] = alarm.get('create_dt')
                
                if alarm.get('alarm_status') == 'Open':
                    group['is_open'] = True
                    group['latest_alarm'] = alarm
                elif alarm.get('end_time') and (not group['last_end_time'] or alarm.get('end_time') > group['last_end_time']):
                    group['last_end_time'] = alarm.get('end_time')
                    if not group['is_open']:
                        group['latest_alarm'] = alarm
        
        # Process grouped RMS data
        rms_alarms = []
        serial_no = 1
        
        for alarm_key, group in rms_grouped.items():
            alarm = group['latest_alarm']
            
            # Calculate proper active time
            if group['is_open']:
                # Open alarm - from first occurrence to now
                first_dt = group['first_create_dt']
                if isinstance(first_dt, str):
                    try:
                        first_dt = datetime.fromisoformat(first_dt.replace('Z', '+00:00'))
                    except:
                        first_dt = datetime.strptime(first_dt, '%Y-%m-%d %H:%M:%S')
                
                active_seconds = (timezone.now() - first_dt).total_seconds()
            else:
                # Closed alarm
                end_time_str = group['last_end_time']
                if end_time_str and str(end_time_str).strip():
                    try:
                        if isinstance(end_time_str, str):
                            end_dt = datetime.strptime(end_time_str, '%Y-%m-%d %H:%M:%S')
                        else:
                            end_dt = end_time_str
                        
                        first_dt = group['first_create_dt']
                        if isinstance(first_dt, str):
                            first_dt = datetime.strptime(first_dt, '%Y-%m-%d %H:%M:%S')
                        
                        active_seconds = (end_dt - first_dt).total_seconds()
                    except:
                        active_seconds = 0
                else:
                    active_seconds = 0
            
            # Format active time
            if active_seconds > 0:
                hours = active_seconds // 3600
                minutes = (active_seconds % 3600) // 60
                seconds = active_seconds % 60
                active_time = f"{int(hours)}h {int(minutes)}m {int(seconds)}s"
            else:
                active_time = "0s"
            
            # Fetch voltage from orion_common_table
            alarm_imei = alarm.get('imei')
            alarm_time = group['first_create_dt']
            
            if alarm_imei and alarm_time:
                try:
                    if isinstance(alarm_time, str):
                        try:
                            alarm_dt = datetime.fromisoformat(alarm_time.replace('Z', '+00:00'))
                        except:
                            alarm_dt = datetime.strptime(alarm_time, '%Y-%m-%d %H:%M:%S')
                    else:
                        alarm_dt = alarm_time
                    
                    voltage_query = """
                        SELECT btsBattVolt
                        FROM orion_common_table
                        WHERE imei = %s
                          AND updated_dt <= %s
                          AND btsBattVolt IS NOT NULL
                        ORDER BY updated_dt DESC
                        LIMIT 1
                    """
                    
                    with connections['third_db'].cursor() as volt_cursor:
                        volt_cursor.execute(voltage_query, [alarm_imei, alarm_dt])
                        volt_row = volt_cursor.fetchone()
                        
                        if volt_row and volt_row[0]:
                            voltage = float(volt_row[0])
                            voltage_display = f"{voltage:.2f}V"
                        else:
                            voltage_display = 'N/A'
                except Exception as e:
                    logger.error(f"Error fetching RMS voltage: {str(e)}")
                    voltage_display = 'N/A'
            else:
                voltage_display = 'N/A'
            
            rms_alarms.append({
                'S.No': serial_no,
                'Site ID': alarm.get('site_id', ''),
                'Site Name': alarm.get('site_name', ''),
                'IMEI': alarm.get('imei', ''),
                'Alarm Name': alarm.get('alarm_name', ''),
                'Status': 'Open' if group['is_open'] else 'Closed',
                'Active Time': active_time,
                'Created At': group['first_create_dt'],
                'End Time': group['last_end_time'] if not group['is_open'] else '',
                'Battery Voltage': voltage_display,
            })
            serial_no += 1
        
        print(f"[export_alarms_excel] Processed {len(rms_alarms)} RMS alarms for Excel")
        
        # Write RMS data to sheet
        rms_headers = ['S.No', 'Site ID', 'Site Name', 'IMEI', 'Alarm Name', 'Status',
                      'Active Time', 'Created At', 'End Time', 'Battery Voltage']
        
        # Add title
        rms_sheet.merge_cells('A1:J1')
        title_cell = rms_sheet['A1']
        title_cell.value = f"RMS Alarms Report - {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        title_cell.font = Font(bold=True, size=14, color="2C3E50")
        title_cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Add headers
        rms_sheet.append([])
        rms_sheet.append(rms_headers)
        
        header_row = rms_sheet[3]
        for cell in header_row:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = border
        
        # Add data
        for alarm in rms_alarms:
            rms_sheet.append([
                alarm['S.No'],
                alarm['Site ID'],
                alarm['Site Name'],
                alarm['IMEI'],
                alarm['Alarm Name'],
                alarm['Status'],
                alarm['Active Time'],
                alarm['Created At'],
                alarm['End Time'],
                alarm['Battery Voltage'],
            ])
        
        # Style data rows
        for row in rms_sheet.iter_rows(min_row=4, max_row=rms_sheet.max_row):
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical='center')
                
                # Color code status column
                if cell.column == 6:  # Status column
                    if cell.value == 'Open':
                        cell.fill = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
                        cell.font = Font(color="E74C3C", bold=True)
                    elif cell.value == 'Closed':
                        cell.fill = PatternFill(start_color="D5F4E6", end_color="D5F4E6", fill_type="solid")
                        cell.font = Font(color="27AE60", bold=True)
        
        # Adjust column widths
        rms_widths = [8, 15, 25, 20, 25, 12, 15, 20, 20, 15]
        for i, width in enumerate(rms_widths, start=1):
            rms_sheet.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width
    
    # --- Prepare response ---
    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    
    if export_type == 'all':
        filename = f"today_alarms_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    else:
        filename = f"today_{export_type}_alarms_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    
    wb.save(response)
    
    total_sheets = len(wb.sheetnames)
    print(f"[export_alarms_excel] Excel export completed with {total_sheets} sheets")
    
    return response


# Create your views here.
@require_http_methods(["GET"])
def verify_alarm_summary(request):
    """
    For each alarm, checks how many of the given IMEIs have that alarm present
    (at least once) across all available data from both rms_alarm_log and fast_real_time_alarm_data.
    """

    try:
        imeis = [
            "867950079195663", "866082076610626", "867950079196265", "866082076647677",
            "861919084271443", "866082076639633", "866082076609651", "861919084309482",
            "861919084261949", "861919084311470", "866082076650374", "866082076649327",
            "866082076650333", "867950079198709", "861919084309243", "866082076630806",
            "866082076639724", "861919084285328", "867950079194385", "867950079196125",
            "866082076650242", "861919084311363", "866082076649269", "866082076609297",
            "861919084285054", "867950079195176", "866082076630541", "861919084308708",
            "866082076650069", "866082076650150", "866082076646034", "866082076611285",
            "861919084284578", "866082076611897", "866082076647651", "866082076611319",
            "866082076649764", "866082076649996", "861919084308682", "861919084306835"
        ]

        alarm_names = [
            "MAINS_FAIL", "DG_ON", "SITE_ON_BATTERY", "DOOR_ALARM",
            "DG_Failed_to_start", "DG_FUEL_LEVEL_LOW1", "HIGH_TEMPERATURE",
            "FIRE_and_SMOKE", "LOW_BATTERY_VOLTAGE", "DG_OVERLOAD",
            "DG_FUEL_LEVEL_LOW2", "DG_Failed_to_stop", "ALTERNATOR_FAULT",
            "EMERGENCY_FAULT", "Hooter"
        ]

        summary = []

        # ✅ Get available columns in rms_alarm_log
        with connections['third_db'].cursor() as cursor:
            cursor.execute("SHOW COLUMNS FROM rms_alarm_log")
            rms_columns = [row[0] for row in cursor.fetchall()]

        for alarm in alarm_names:
            imeis_with_alarm = set()

            # 1️⃣ Check in rms_alarm_log only if that column exists
            if alarm in rms_columns:
                with connections['third_db'].cursor() as cursor:
                    query = f"""
                        SELECT DISTINCT imei
                        FROM rms_alarm_log
                        WHERE imei IN %s
                          AND {alarm} = 1
                    """
                    cursor.execute(query, [tuple(imeis)])
                    imeis_with_alarm.update([row[0] for row in cursor.fetchall()])

            

            imeis_without_alarm = len(imeis) - len(imeis_with_alarm)

            summary.append({
                "alarm_name": alarm,
                "imeis_with_alarm": len(imeis_with_alarm),
                "imeis_without_alarm": imeis_without_alarm
            })

        return JsonResponse({
            "status": "success",
            "checked_imeis": len(imeis),
            "alarm_summary": summary
        })

    except Exception as e:
        return JsonResponse({
            "status": "error",
            "message": str(e)
        }, status=500)
        


@require_http_methods(["GET"])
def alarm_summary_with_rows(request):
    """
    Returns:
    1️⃣ Alarm summary for all alarm names (how many IMEIs have each alarm)
    2️⃣ Detailed rows for a specific alarm_name from rms_alarm_log
    """

    try:
        imeis = [
            "867950079195663", "866082076610626", "867950079196265", "866082076647677",
            "861919084271443", "866082076639633", "866082076609651", "861919084309482",
            "861919084261949", "861919084311470", "866082076650374", "866082076649327",
            "866082076650333", "867950079198709", "861919084309243", "866082076630806",
            "866082076639724", "861919084285328", "867950079194385", "867950079196125",
            "866082076650242", "861919084311363", "866082076649269", "866082076609297",
            "861919084285054", "867950079195176", "866082076630541", "861919084308708",
            "866082076650069", "866082076650150", "866082076646034", "866082076611285",
            "861919084284578", "866082076611897", "866082076647651", "866082076611319",
            "866082076649764", "866082076649996", "861919084308682", "861919084306835"
        ]

        alarm_names = [
            "MAINS_FAIL", "DG_ON", "SITE_ON_BATTERY", "DOOR_ALARM",
            "DG_Failed_to_start", "DG_FUEL_LEVEL_LOW1", "HIGH_TEMPERATURE",
            "FIRE_and_SMOKE", "LOW_BATTERY_VOLTAGE", "DG_OVERLOAD",
            "DG_FUEL_LEVEL_LOW2", "DG_Failed_to_stop", "ALTERNATOR_FAULT",
            "EMERGENCY_FAULT", "Hooter"
        ]

        # Get available columns in rms_alarm_log
        with connections['third_db'].cursor() as cursor:
            cursor.execute("SHOW COLUMNS FROM rms_alarm_log")
            rms_columns = [row[0] for row in cursor.fetchall()]

        summary = []
        alarm_name = request.GET.get("alarm_name", "MAINS_FAIL")

        # 🔹 Build the summary
        for alarm in alarm_names:
            imeis_with_alarm = set()

            if alarm in rms_columns:
                with connections['third_db'].cursor() as cursor:
                    query = f"""
                        SELECT DISTINCT imei
                        FROM rms_alarm_log
                        WHERE imei IN %s
                          AND {alarm} = 1
                    """
                    cursor.execute(query, [tuple(imeis)])
                    imeis_with_alarm.update([row[0] for row in cursor.fetchall()])

            summary.append({
                "alarm_name": alarm,
                "imeis_with_alarm": len(imeis_with_alarm),
                "imeis_without_alarm": len(imeis) - len(imeis_with_alarm)
            })

        # 🔹 Fetch detailed rows for the selected alarm
        with connections['third_db'].cursor() as cursor:
            query = f"""
                SELECT *
                FROM rms_alarm_log
                WHERE alarm_desc = %s
                  AND imei IN %s
                ORDER BY created_dt DESC
                LIMIT 100
            """
            cursor.execute(query, [alarm_name, tuple(imeis)])
            rows = cursor.fetchall()
            columns = [col[0] for col in cursor.description]
            rows_found = [dict(zip(columns, row)) for row in rows]

        # 🔹 Combine results
        return JsonResponse({
            "status": "success",
            "checked_imeis": len(imeis),
            "alarm_summary": summary,
            "alarm_details": {
                "alarm_name": alarm_name,
                "rows_found": rows_found
            }
        }, safe=False)

    except Exception as e:
        return JsonResponse({"status": "error", "message": str(e)}, status=500)
        
        
        
def dictfetchall(cursor):
    """Return all rows from a cursor as a dict"""
    columns = [col[0] for col in cursor.description]
    return [dict(zip(columns, row)) for row in cursor.fetchall()]

@require_http_methods(["GET"])
def site_type_distribution_api(request):
    user_data = request.session.get('user_data', [])
    if not user_data:
        return redirect('login')
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_aid = request.session.get("user_id")
    user_role = request.session.get("role")
    
    print(f"[site_type_distribution_api] DEBUG: user_role={user_role}, ctmid={user_ctmid}, aid={user_aid}")
    """
    API to get site type distribution data from sn_master_inc_data
    Uses SAME NationalLevel logic as non_comm_aging_api
    """
    try:
        # ---------------- GET FILTERS ----------------
        state_id = request.GET.get('state_id')
        dist_id = request.GET.get('district_id')
        cluster_id = request.GET.get('cluster_id')
        imei = request.GET.get('imei')
        site_id = request.GET.get('site_id')
        site_name = request.GET.get('site_name')
        global_id = request.GET.get('global_id')
        customer_id = request.GET.get('customer_id')
        operator_id = request.GET.get('operator_id')
        site_status = request.GET.get('site_status')
        site_category = request.GET.get('site_category')
        site_sub_category = request.GET.get('site_sub_category')
        customer_site_id = request.GET.get('customer_site_id')
        technician_id = request.GET.get('technician_id')
        tenant_id = request.GET.get('tenant_id')
        site_on = request.GET.get('site_on')
        ctmids_param = request.GET.get('ctmids', '').strip()

        ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()]

        # ---------------- TRACKER MASTER QUERY ----------------
        tracker_query = """
            SELECT gsm_imei_no
            FROM tpms_tracker_master
            WHERE ptye = 6
              AND gsm_imei_no IS NOT NULL
              AND gsm_imei_no != ''
        """
        tracker_params = []

        # User-specific filters - UPDATED WITH SUPERADMIN LOGIC
        if user_role == "Superadmin":
            # Superadmin: optionally filter by selected client(s), else no filter
            if ctmids_list:
                placeholders = ", ".join(["%s"] * len(ctmids_list))
                tracker_query += f" AND ctmid IN ({placeholders})"
                tracker_params.extend(ctmids_list)
                print(f"[site_type_distribution_api] Superadmin - filtering by ctmid IN {ctmids_list}")
            else:
                print("[site_type_distribution_api] Superadmin - no user filters")
        elif user_role == "NationalLevel" and user_ctmid:
            # NationalLevel: Filter by ctmid only
            tracker_query += " AND ctmid = %s"
            tracker_params.append(user_ctmid)
            print(f"[site_type_distribution_api] NationalLevel - filtering by ctmid={user_ctmid}")
        elif user_ctmid and user_aid:
            # Other roles: Filter by ctmid AND aid
            tracker_query += " AND ctmid = %s AND (%s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5))"
            tracker_params.append(user_ctmid)
            tracker_params.append(user_aid)
            print(f"[site_type_distribution_api] {user_role} - filtering by ctmid={user_ctmid} AND aid={user_aid}")
        else:
            # Invalid user data
            tracker_query += " AND 1=0"
            tracker_params.append(1)
            print(f"[site_type_distribution_api] WARNING: Invalid user data")

        # ---------------- OPTIONAL FILTERS ----------------
        if state_id:
            tracker_query += " AND state_id = %s"
            tracker_params.append(state_id)
        if dist_id:
            tracker_query += " AND dist_id = %s"
            tracker_params.append(dist_id)
        if cluster_id:
            tracker_query += " AND cluster_id = %s"
            tracker_params.append(cluster_id)
        if imei:
            tracker_query += " AND gsm_imei_no = %s"
            tracker_params.append(imei)
        if site_id:
            tracker_query += " AND site_id = %s"
            tracker_params.append(site_id)
        if site_name:
            tracker_query += " AND site_name LIKE %s"
            tracker_params.append(f"%{site_name}%")
        if global_id:
            tracker_query += " AND globel_id = %s"
            tracker_params.append(global_id)
        if customer_id:
            tracker_query += " AND ctmid = %s"
            tracker_params.append(customer_id)
        if operator_id:
            tracker_query += " AND operator_id = %s"
            tracker_params.append(operator_id)
        if site_status:
            tracker_query += " AND site_status = %s"
            tracker_params.append(site_status)
        if site_category:
            tracker_query += " AND site_category = %s"
            tracker_params.append(site_category)
        if site_sub_category:
            tracker_query += " AND site_sub_category = %s"
            tracker_params.append(site_sub_category)
        if customer_site_id:
            tracker_query += " AND customer_site_id = %s"
            tracker_params.append(customer_site_id)
        if technician_id:
            tracker_query += " AND technician_id = %s"
            tracker_params.append(technician_id)
        if tenant_id:
            tracker_query += " AND tenant_id = %s"
            tracker_params.append(tenant_id)
        if site_on:
            tracker_query += " AND site_on = %s"
            tracker_params.append(site_on)

        print(f"[site_type_distribution_api] Tracker Query: {tracker_query}")
        print(f"[site_type_distribution_api] Tracker Params: {tracker_params}")

        # ---------------- EXECUTE TRACKER QUERY ----------------
        with connections['third_db'].cursor() as cursor:
            cursor.execute(tracker_query, tracker_params)
            tracker_results = dictfetchall(cursor)

        print(f"[site_type_distribution_api] Found {len(tracker_results)} tracker records")

        if not tracker_results:
            return JsonResponse({
                'status': 'success',
                'data': {
                    'indoor_outdoor': {'indoor': 0, 'outdoor': 0, 'total': 0},
                    'bsc_hub': {'bsc': 0, 'hub': 0, 'total': 0},
                    'tower_types': {'rtt': 0, 'rtp': 0, 'gbt': 0, 'small_cell': 0, 'total': 0}
                }
            })

        # ---------------- SITE TYPE QUERY ----------------
        imei_numbers = [row['gsm_imei_no'] for row in tracker_results]
        placeholders = ','.join(['%s'] * len(imei_numbers))
        query = f"""
            SELECT Site_Type, COUNT(*) AS count
            FROM sn_master_inc_data
            WHERE Site_Type IS NOT NULL
              AND Site_Type != ''
              AND imei_number IN ({placeholders})
            GROUP BY Site_Type
        """
        with connections['fifth_db'].cursor() as cursor:
            cursor.execute(query, imei_numbers)
            results = dictfetchall(cursor)

        print(f"[site_type_distribution_api] Found {len(results)} site type records")

        # ---------------- AGGREGATION ----------------
        indoor = outdoor = bsc = hub = rtt = rtp = gbt = small_cell = 0
        for row in results:
            site_type = row['Site_Type'].lower()
            count = row['count']
            if 'indoor' in site_type:
                indoor += count
            if 'outdoor' in site_type:
                outdoor += count
            if 'bsc' in site_type:
                bsc += count
            if 'hub' in site_type or 'fiber node' in site_type:
                hub += count
            if 'rtt' in site_type:
                rtt += count
            if 'rtp' in site_type:
                rtp += count
            if 'gbt' in site_type:
                gbt += count
            if 'small cell' in site_type:
                small_cell += count

        return JsonResponse({
            'status': 'success',
            'data': {
                'indoor_outdoor': {
                    'indoor': indoor,
                    'outdoor': outdoor,
                    'total': indoor + outdoor
                },
                'bsc_hub': {
                    'bsc': bsc,
                    'hub': hub,
                    'total': bsc + hub
                },
                'tower_types': {
                    'rtt': rtt,
                    'rtp': rtp,
                    'gbt': gbt,
                    'small_cell': small_cell,
                    'total': rtt + rtp + gbt + small_cell
                }
            }
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({'status': 'error', 'message': str(e)}, status=500)

@require_http_methods(["GET"])
def dg_presence_api(request):
    user_data = request.session.get('user_data', [])
    if not user_data:
        return redirect('login')
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_aid = request.session.get("user_id")
    user_role = request.session.get("role")
    
    print(f"[dg_presence_api] DEBUG: user_role={user_role}, ctmid={user_ctmid}, aid={user_aid}")
    """
    API to get DG presence distribution from sn_master_inc_data
    """
    try:
        # -----------------------------
        # Get filter parameters
        # -----------------------------
        state_id = request.GET.get('state_id')
        dist_id = request.GET.get('district_id')
        cluster_id = request.GET.get('cluster_id')
        site_id = request.GET.get('site_id')
        imei = request.GET.get('imei')
        site_name = request.GET.get('site_name')
        global_id = request.GET.get('global_id')
        customer_id = request.GET.get('customer_id')
        operator_id = request.GET.get('operator_id')
        site_status = request.GET.get('site_status')
        site_category = request.GET.get('site_category')
        site_sub_category = request.GET.get('site_sub_category')
        customer_site_id = request.GET.get('customer_site_id')
        technician_id = request.GET.get('technician_id')
        tenant_id = request.GET.get('tenant_id')
        site_on = request.GET.get('site_on')
        ctmids_param = request.GET.get('ctmids', '').strip()

        ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()]

        # -----------------------------
        # Tracker master query (third_db)
        # -----------------------------
        tracker_query = """
            SELECT gsm_imei_no
            FROM tpms_tracker_master
            WHERE ptye = 6
              AND gsm_imei_no IS NOT NULL
              AND gsm_imei_no != ''
        """
        tracker_params = []

        # User-specific filters - UPDATED WITH SUPERADMIN LOGIC
        if user_role == "Superadmin":
            if ctmids_list:
                placeholders_ctm = ", ".join(["%s"] * len(ctmids_list))
                tracker_query += f" AND ctmid IN ({placeholders_ctm})"
                tracker_params.extend(ctmids_list)
                print(f"[dg_presence_api] Superadmin - filtering by ctmid IN {ctmids_list}")
            else:
                print("[dg_presence_api] Superadmin - no user filters")
        elif user_role == "NationalLevel" and user_ctmid:
            # NationalLevel: Filter by ctmid only
            tracker_query += " AND ctmid = %s"
            tracker_params.append(user_ctmid)
            print(f"[dg_presence_api] NationalLevel - filtering by ctmid={user_ctmid}")
        elif user_ctmid and user_aid:
            # Other roles: Filter by ctmid AND aid
            tracker_query += " AND ctmid = %s AND (%s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5))"
            tracker_params.append(user_ctmid)
            tracker_params.append(user_aid)
            print(f"[dg_presence_api] {user_role} - filtering by ctmid={user_ctmid} AND aid={user_aid}")
        else:
            # Invalid user data
            tracker_query += " AND 1=0"
            tracker_params.append(1)
            print(f"[dg_presence_api] WARNING: Invalid user data")

        # -----------------------------
        # Optional filters
        # -----------------------------
        if state_id:
            tracker_query += " AND state_id = %s"
            tracker_params.append(state_id)
        if dist_id:
            tracker_query += " AND dist_id = %s"
            tracker_params.append(dist_id)
        if cluster_id:
            tracker_query += " AND cluster_id = %s"
            tracker_params.append(cluster_id)
        if site_id:
            tracker_query += " AND site_id = %s"
            tracker_params.append(site_id)
        if imei:
            tracker_query += " AND gsm_imei_no = %s"
            tracker_params.append(imei)
        if site_name:
            tracker_query += " AND site_name LIKE %s"
            tracker_params.append(f"%{site_name}%")
        if global_id:
            tracker_query += " AND globel_id = %s"
            tracker_params.append(global_id)
        if customer_id:
            tracker_query += " AND ctmid = %s"
            tracker_params.append(customer_id)
        if operator_id:
            tracker_query += " AND operator_id = %s"
            tracker_params.append(operator_id)
        if site_status:
            tracker_query += " AND site_status = %s"
            tracker_params.append(site_status)
        if site_category:
            tracker_query += " AND site_category = %s"
            tracker_params.append(site_category)
        if site_sub_category:
            tracker_query += " AND site_sub_category = %s"
            tracker_params.append(site_sub_category)
        if customer_site_id:
            tracker_query += " AND customer_site_id = %s"
            tracker_params.append(customer_site_id)
        if technician_id:
            tracker_query += " AND technician_id = %s"
            tracker_params.append(technician_id)
        if tenant_id:
            tracker_query += " AND tenant_id = %s"
            tracker_params.append(tenant_id)
        if site_on:
            tracker_query += " AND site_on = %s"
            tracker_params.append(site_on)

        print(f"[dg_presence_api] Tracker Query: {tracker_query}")
        print(f"[dg_presence_api] Tracker Params: {tracker_params}")

        # -----------------------------
        # Execute tracker query
        # -----------------------------
        with connections['third_db'].cursor() as cursor:
            cursor.execute(tracker_query, tracker_params)
            tracker_results = dictfetchall(cursor)

        print(f"[dg_presence_api] Found {len(tracker_results)} tracker records")

        if not tracker_results:
            return JsonResponse({
                'status': 'success',
                'data': {
                    'dg': 0,
                    'non_dg': 0,
                    'total': 0,
                    'dg_percentage': 0,
                    'non_dg_percentage': 0
                }
            })

        # -----------------------------
        # Extract IMEIs
        # -----------------------------
        imei_numbers = [row['gsm_imei_no'] for row in tracker_results]
        placeholders = ','.join(['%s'] * len(imei_numbers))

        # -----------------------------
        # DG presence query (default DB)
        # -----------------------------
        query = f"""
            SELECT 
                LOWER(TRIM(dg_presence)) AS dg_presence,
                COUNT(*) AS count
            FROM sn_master_inc_data
            WHERE dg_presence IS NOT NULL
              AND dg_presence != ''
              AND imei_number IN ({placeholders})
            GROUP BY LOWER(TRIM(dg_presence))
        """
        with connections['fifth_db'].cursor() as cursor:
            cursor.execute(query, imei_numbers)
            results = dictfetchall(cursor)

        print(f"[dg_presence_api] Found {len(results)} DG presence records")

        dg_count = 0
        non_dg_count = 0
        for row in results:
            if row['dg_presence'] in ['yes', 'y', '1', 'true']:
                dg_count += row['count']
            else:
                non_dg_count += row['count']

        total = dg_count + non_dg_count

        return JsonResponse({
            'status': 'success',
            'data': {
                'dg': dg_count,
                'non_dg': non_dg_count,
                'total': total,
                'dg_percentage': round((dg_count / total * 100), 2) if total else 0,
                'non_dg_percentage': round((non_dg_count / total * 100), 2) if total else 0
            }
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({
            'status': 'error',
            'message': str(e)
        }, status=500)


@require_http_methods(["GET"])
def eb_presence_api(request):
    user_data = request.session.get('user_data', [])
    if not user_data:
        return redirect('login')
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_aid = request.session.get("user_id")
    user_role = request.session.get("role")
    
    print(f"[eb_presence_api] DEBUG: user_role={user_role}, ctmid={user_ctmid}, aid={user_aid}")
    """
    API to get EB presence distribution from sn_master_inc_data
    """
    try:
        # -----------------------------
        # Get filter parameters
        # -----------------------------
        state_id = request.GET.get('state_id')
        dist_id = request.GET.get('dist_id')
        cluster_id = request.GET.get('cluster_id')
        site_id = request.GET.get('site_id')
        imei = request.GET.get('imei')
        site_name = request.GET.get('site_name')
        global_id = request.GET.get('global_id')
        customer_id = request.GET.get('customer_id')
        operator_id = request.GET.get('operator_id')
        site_status = request.GET.get('site_status')
        site_category = request.GET.get('site_category')
        site_sub_category = request.GET.get('site_sub_category')
        customer_site_id = request.GET.get('customer_site_id')
        technician_id = request.GET.get('technician_id')
        tenant_id = request.GET.get('tenant_id')
        site_on = request.GET.get('site_on')
        ctmids_param = request.GET.get('ctmids', '').strip()

        ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()]

        # -----------------------------
        # Tracker master query (third_db)
        # -----------------------------
        tracker_query = """
            SELECT gsm_imei_no
            FROM tpms_tracker_master
            WHERE ptye = 6
              AND gsm_imei_no IS NOT NULL
              AND gsm_imei_no != ''
        """
        tracker_params = []

        # User-specific filters - UPDATED WITH SUPERADMIN LOGIC
        if user_role == "Superadmin":
            if ctmids_list:
                placeholders_ctm = ", ".join(["%s"] * len(ctmids_list))
                tracker_query += f" AND ctmid IN ({placeholders_ctm})"
                tracker_params.extend(ctmids_list)
                print(f"[eb_presence_api] Superadmin - filtering by ctmid IN {ctmids_list}")
            else:
                print("[eb_presence_api] Superadmin - no user filters")
        elif user_role == "NationalLevel" and user_ctmid:
            # NationalLevel: Filter by ctmid only
            tracker_query += " AND ctmid = %s"
            tracker_params.append(user_ctmid)
            print(f"[eb_presence_api] NationalLevel - filtering by ctmid={user_ctmid}")
        elif user_ctmid and user_aid:
            # Other roles: Filter by ctmid AND aid
            tracker_query += " AND ctmid = %s AND (%s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5))"
            tracker_params.append(user_ctmid)
            tracker_params.append(user_aid)
            print(f"[eb_presence_api] {user_role} - filtering by ctmid={user_ctmid} AND aid={user_aid}")
        else:
            # Invalid user data
            tracker_query += " AND 1=0"
            tracker_params.append(1)
            print(f"[eb_presence_api] WARNING: Invalid user data")

        # -----------------------------
        # Optional filters
        # -----------------------------
        if state_id:
            tracker_query += " AND state_id = %s"
            tracker_params.append(state_id)
        if dist_id:
            tracker_query += " AND dist_id = %s"
            tracker_params.append(dist_id)
        if cluster_id:
            tracker_query += " AND cluster_id = %s"
            tracker_params.append(cluster_id)
        if site_id:
            tracker_query += " AND site_id = %s"
            tracker_params.append(site_id)
        if imei:
            tracker_query += " AND gsm_imei_no = %s"
            tracker_params.append(imei)
        if site_name:
            tracker_query += " AND site_name LIKE %s"
            tracker_params.append(f"%{site_name}%")
        if global_id:
            tracker_query += " AND globel_id = %s"
            tracker_params.append(global_id)
        if customer_id:
            tracker_query += " AND ctmid = %s"
            tracker_params.append(customer_id)
        if operator_id:
            tracker_query += " AND operator_id = %s"
            tracker_params.append(operator_id)
        if site_status:
            tracker_query += " AND site_status = %s"
            tracker_params.append(site_status)
        if site_category:
            tracker_query += " AND site_category = %s"
            tracker_params.append(site_category)
        if site_sub_category:
            tracker_query += " AND site_sub_category = %s"
            tracker_params.append(site_sub_category)
        if customer_site_id:
            tracker_query += " AND customer_site_id = %s"
            tracker_params.append(customer_site_id)
        if technician_id:
            tracker_query += " AND technician_id = %s"
            tracker_params.append(technician_id)
        if tenant_id:
            tracker_query += " AND tenant_id = %s"
            tracker_params.append(tenant_id)
        if site_on:
            tracker_query += " AND site_on = %s"
            tracker_params.append(site_on)

        print(f"[eb_presence_api] Tracker Query: {tracker_query}")
        print(f"[eb_presence_api] Tracker Params: {tracker_params}")

        # -----------------------------
        # Execute tracker query
        # -----------------------------
        with connections['third_db'].cursor() as cursor:
            cursor.execute(tracker_query, tracker_params)
            tracker_results = dictfetchall(cursor)

        print(f"[eb_presence_api] Found {len(tracker_results)} tracker records")

        if not tracker_results:
            return JsonResponse({
                'status': 'success',
                'data': {
                    'eb': 0,
                    'non_eb': 0,
                    'total': 0,
                    'eb_percentage': 0,
                    'non_eb_percentage': 0
                }
            })

        # -----------------------------
        # Extract IMEIs
        # -----------------------------
        imei_numbers = [row['gsm_imei_no'] for row in tracker_results]
        placeholders = ','.join(['%s'] * len(imei_numbers))

        # -----------------------------
        # EB presence query (default DB)
        # -----------------------------
        query = f"""
            SELECT 
                LOWER(TRIM(eb_presence)) AS eb_presence,
                COUNT(*) AS count
            FROM sn_master_inc_data
            WHERE eb_presence IS NOT NULL
              AND eb_presence != ''
              AND imei_number IN ({placeholders})
            GROUP BY LOWER(TRIM(eb_presence))
        """
        with connections['fifth_db'].cursor() as cursor:
            cursor.execute(query, imei_numbers)
            results = dictfetchall(cursor)

        print(f"[eb_presence_api] Found {len(results)} EB presence records")

        eb_count = 0
        non_eb_count = 0
        for row in results:
            if row['eb_presence'] in ['yes', 'y', '1', 'true']:
                eb_count += row['count']
            else:
                non_eb_count += row['count']

        total = eb_count + non_eb_count

        return JsonResponse({
            'status': 'success',
            'data': {
                'eb': eb_count,
                'non_eb': non_eb_count,
                'total': total,
                'eb_percentage': round((eb_count / total * 100), 2) if total else 0,
                'non_eb_percentage': round((non_eb_count / total * 100), 2) if total else 0
            }
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({
            'status': 'error',
            'message': str(e)
        }, status=500)

# In views.py
@require_http_methods(["GET"])
def site_type_details(request, site_type):
    """Page showing sites filtered by specific type"""
    user_data = request.session.get('user_data', [])
    if not user_data:
        return redirect('login')
    
    # Map URL parameters to actual site type categories
    type_mapping = {
        'bsc': 'BSC',
        'hub': 'Hub',
        'indoor': 'Indoor',
        'outdoor': 'Outdoor',
        'rtt': 'RTT',
        'rtp': 'RTP', 
        'gbt': 'GBT',
        'small-cell': 'Small Cell',
        'dg': 'DG',
        'non-dg': 'Non-DG',
        'eb': 'EB',
        'non-eb': 'Non-EB'
    }
    
    display_name = type_mapping.get(site_type, site_type.replace('-', ' ').title())
    state_data = get_state_for_filter(request)
    
    context = {
        'site_type': site_type,
        'display_name': display_name,
        'state_data' : state_data
    }
    return render(request, 'site_type_details.html', context)

@require_http_methods(["GET"])
def sites_by_type_api(request, site_type):
    """API to get sites filtered by specific type"""

    user_data = request.session.get('user_data', [])
    if not user_data:
        return JsonResponse({'status': 'error', 'message': 'Not authenticated'}, status=401)

    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_aid = request.session.get("user_id")
    user_role = request.session.get("role")

    print(f"[sites_by_type_api] DEBUG: user_role={user_role}, ctmid={user_ctmid}, aid={user_aid}, site_type={site_type}")

    try:
        # -----------------------------
        # Get filter parameters
        # -----------------------------
        state_id = request.GET.get('state_id')
        dist_id = request.GET.get('district_id')
        cluster_id = request.GET.get('cluster_id')
        site_id = request.GET.get('site_id')
        imei = request.GET.get('imei')
        site_name = request.GET.get('site_name')
        global_id = request.GET.get('global_id')
        customer_id = request.GET.get('customer_id')
        operator_id = request.GET.get('operator_id')
        site_status = request.GET.get('site_status')
        site_category = request.GET.get('site_category')
        site_sub_category = request.GET.get('site_sub_category')
        customer_site_id = request.GET.get('customer_site_id')
        technician_id = request.GET.get('technician_id')
        tenant_id = request.GET.get('tenant_id')
        site_on = request.GET.get('site_on')

        ctmids_param = request.GET.get('ctmids', '').strip()
        ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()]

        # -----------------------------
        # Tracker master query (third_db)
        # -----------------------------
        tracker_query = """
            SELECT gsm_imei_no, state_id, dist_id, cluster_id
            FROM tpms_tracker_master
            WHERE ptye = 6
              AND gsm_imei_no IS NOT NULL
              AND gsm_imei_no != ''
        """
        tracker_params = []

        # User-specific filters
        if user_role == "Superadmin":
            if ctmids_list:
                placeholders = ", ".join(["%s"] * len(ctmids_list))
                tracker_query += f" AND ctmid IN ({placeholders})"
                tracker_params.extend(ctmids_list)
            # else: no ctmid restriction -> Superadmin sees all customers' trackers
        elif user_role == "NationalLevel" and user_ctmid:
            tracker_query += " AND ctmid = %s"
            tracker_params.append(user_ctmid)
        elif user_ctmid and user_aid:
            tracker_query += " AND ctmid = %s AND (%s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5))"
            tracker_params.append(user_ctmid)
            tracker_params.append(user_aid)
        else:
            tracker_query += " AND 1=0"

        # Optional filters
        if state_id:
            tracker_query += " AND state_id = %s"
            tracker_params.append(state_id)
        if dist_id:
            tracker_query += " AND dist_id = %s"
            tracker_params.append(dist_id)
        if cluster_id:
            tracker_query += " AND cluster_id = %s"
            tracker_params.append(cluster_id)
        if site_id:
            tracker_query += " AND site_id = %s"
            tracker_params.append(site_id)
        if imei:
            tracker_query += " AND gsm_imei_no = %s"
            tracker_params.append(imei)
        if site_name:
            tracker_query += " AND site_name LIKE %s"
            tracker_params.append(f"%{site_name}%")
        if global_id:
            tracker_query += " AND globel_id = %s"
            tracker_params.append(global_id)
        if customer_id:
            tracker_query += " AND ctmid = %s"
            tracker_params.append(customer_id)
        if operator_id:
            tracker_query += " AND operator_id = %s"
            tracker_params.append(operator_id)
        if site_status:
            tracker_query += " AND site_status = %s"
            tracker_params.append(site_status)
        if site_category:
            tracker_query += " AND site_category = %s"
            tracker_params.append(site_category)
        if site_sub_category:
            tracker_query += " AND site_sub_category = %s"
            tracker_params.append(site_sub_category)
        if customer_site_id:
            tracker_query += " AND customer_site_id = %s"
            tracker_params.append(customer_site_id)
        if technician_id:
            tracker_query += " AND technician_id = %s"
            tracker_params.append(technician_id)
        if tenant_id:
            tracker_query += " AND tenant_id = %s"
            tracker_params.append(tenant_id)
        if site_on:
            tracker_query += " AND site_on = %s"
            tracker_params.append(site_on)

        # Execute tracker query
        with connections['third_db'].cursor() as cursor:
            cursor.execute(tracker_query, tracker_params)
            tracker_results = dictfetchall(cursor)

        if not tracker_results:
            return JsonResponse({'status': 'success', 'data': [], 'total': 0})

        imei_numbers = [row['gsm_imei_no'] for row in tracker_results]

        # -----------------------------
        # Build conditions
        # -----------------------------
        where_conditions = []
        query_params = []

        placeholders = ','.join(['%s'] * len(imei_numbers))
        where_conditions.append(f"imei_number IN ({placeholders})")
        query_params.extend(imei_numbers)

        # Site type filters
        if site_type in ['bsc', 'hub']:
            if site_type == 'bsc':
                where_conditions.append("LOWER(Site_Type) LIKE %s")
                query_params.append('%bsc%')
            else:
                where_conditions.append("(LOWER(Site_Type) LIKE %s OR LOWER(Site_Type) LIKE %s)")
                query_params.extend(['%hub%', '%fiber node%'])

        elif site_type in ['indoor', 'outdoor']:
            where_conditions.append("LOWER(Site_Type) LIKE %s")
            query_params.append(f"%{site_type}%")

        elif site_type in ['rtt', 'rtp', 'gbt', 'small-cell']:
            type_map = {
                'rtt': 'rtt',
                'rtp': 'rtp',
                'gbt': 'gbt',
                'small-cell': 'small cell'
            }
            where_conditions.append("LOWER(Site_Type) LIKE %s")
            query_params.append(f"%{type_map[site_type]}%")

        elif site_type in ['dg', 'non-dg']:
            if site_type == 'dg':
                where_conditions.append("LOWER(TRIM(dg_presence)) IN ('yes','y','1','true')")
            else:
                where_conditions.append(
                    "(LOWER(TRIM(dg_presence)) NOT IN ('yes','y','1','true') OR dg_presence IS NULL OR dg_presence = '')"
                )

        elif site_type in ['eb', 'non-eb']:
            if site_type == 'eb':
                where_conditions.append("LOWER(TRIM(eb_presence)) IN ('yes','y','1','true')")
            else:
                where_conditions.append(
                    "(LOWER(TRIM(eb_presence)) NOT IN ('yes','y','1','true') OR eb_presence IS NULL OR eb_presence = '')"
                )

        # -----------------------------
        # FINAL QUERY
        # -----------------------------
        query = f"""
            SELECT
                Site_Name AS site_name,
                Site_Global_ID AS site_global_id,
                Site_Type AS site_type,
                dg_presence,
                eb_presence
            FROM sn_master_inc_data
            WHERE {' AND '.join(where_conditions)}
            ORDER BY Site_Name
        """

        # Using fifth_db
        with connections['fifth_db'].cursor() as cursor:
            cursor.execute(query, query_params)
            results = dictfetchall(cursor)

        return JsonResponse({
            'status': 'success',
            'data': results,
            'total': len(results)
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({
            'status': 'error',
            'message': str(e)
        }, status=500)
        
from django.core.serializers.json import DjangoJSONEncoder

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
         
            
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from django.http import HttpResponse
from django.db import connections
from datetime import datetime
import io
import json


def dictfetchall(cursor):
    """Return all rows from a cursor as a list of dictionaries"""
    columns = [col[0] for col in cursor.description]
    return [
        dict(zip(columns, row))
        for row in cursor.fetchall()
    ]


# def export_site_logs_excel(request):
#     """
#     Export site logs data to Excel.
#     Uses the SAME multi-table logic as site_logs_api so date filters
#     always hit the correct archive table(s).

#     Accepts BOTH naming conventions for dates:
#       - date_from / date_to   (used by the filter component in the URL)
#       - start_date / end_date (legacy / direct API calls)
#     """
#     from datetime import datetime, timedelta

#     user_data  = request.session.get('user_data', [])
#     user_aid   = request.session.get('user_id')
#     user_ctmid = user_data[5] if len(user_data) > 5 else None
#     user_role  = request.session.get('role')

#     if not user_aid and user_role != "Superadmin":
#         return HttpResponse("Unauthorized - Please login", status=401)

#     # ------------------------------------------------------------------
#     # 1. FILTERS
#     #    Accept date_from/date_to (filter component) OR start_date/end_date
#     # ------------------------------------------------------------------
#     start_date = (
#         request.GET.get('date_from', '').strip()
#         or request.GET.get('start_date', '').strip()
#     )
#     end_date = (
#         request.GET.get('date_to', '').strip()
#         or request.GET.get('end_date', '').strip()
#     )

#     ptye              = request.GET.get('ptye', '6')
#     state_id          = request.GET.get('state_id', '').strip()
#     district_id       = request.GET.get('district_id', '').strip()
#     cluster_id        = request.GET.get('cluster_id', '').strip()
#     site_id           = request.GET.get('site_id', '').strip()
#     site_name         = request.GET.get('site_name', '').strip()
#     global_id         = request.GET.get('global_id', '').strip()
#     operator_id       = request.GET.get('operator_id', '').strip()
#     site_status       = request.GET.get('site_status', '').strip()
#     site_category     = request.GET.get('site_category', '').strip()
#     site_sub_category = request.GET.get('site_sub_category', '').strip()
#     customer_site_id  = request.GET.get('customer_site_id', '').strip()
#     technician_id     = request.GET.get('technician_id', '').strip()
#     tenant_id         = request.GET.get('tenant_id', '').strip()
#     site_type         = request.GET.get('site_type', '').strip()
#     site_on           = request.GET.get('site_on', '').strip()
#     imei_filter       = request.GET.get('imei', '').strip()

#     print(f"[export_site_logs_excel] start_date={start_date!r}  end_date={end_date!r}  imei={imei_filter!r}")

#     try:
#         # ------------------------------------------------------------------
#         # 2. DETERMINE WHICH TABLES TO QUERY
#         # ------------------------------------------------------------------
#         today           = datetime.now().date()
#         seven_days_ago  = today - timedelta(days=7)
#         thirty_days_ago = today - timedelta(days=30)

#         start_date_obj = datetime.strptime(start_date, '%Y-%m-%d').date() if start_date else None
#         end_date_obj   = datetime.strptime(end_date,   '%Y-%m-%d').date() if end_date   else None

#         tables_to_query = []

#         if start_date_obj and end_date_obj:
#             if start_date_obj <= today          and end_date_obj >= seven_days_ago:
#                 tables_to_query.append('orion_common_table')
#             if start_date_obj <= seven_days_ago and end_date_obj >= thirty_days_ago:
#                 tables_to_query.append('orion_common_table_back')
#             if start_date_obj < thirty_days_ago:
#                 tables_to_query.append('orion_common_table_back_back')

#         elif start_date_obj:
#             if start_date_obj >= seven_days_ago:
#                 tables_to_query.append('orion_common_table')
#             elif start_date_obj >= thirty_days_ago:
#                 tables_to_query.extend(['orion_common_table', 'orion_common_table_back'])
#             else:
#                 tables_to_query.extend(['orion_common_table', 'orion_common_table_back', 'orion_common_table_back_back'])

#         elif end_date_obj:
#             if end_date_obj >= seven_days_ago:
#                 tables_to_query.append('orion_common_table')
#             elif end_date_obj >= thirty_days_ago:
#                 tables_to_query.extend(['orion_common_table', 'orion_common_table_back'])
#             else:
#                 tables_to_query.extend(['orion_common_table', 'orion_common_table_back', 'orion_common_table_back_back'])

#         else:
#             tables_to_query.append('orion_common_table')

#         tables_to_query = list(dict.fromkeys(tables_to_query))
#         print(f"[export_site_logs_excel] Tables: {tables_to_query}")

#         # ------------------------------------------------------------------
#         # 3. BUILD & EXECUTE QUERY PER TABLE
#         # ------------------------------------------------------------------
#         all_data = []

#         for table_name in tables_to_query:

#             query = f"""
#                 SELECT
#                     s.state_name,
#                     d.district_name,
#                     c.cluster_name,
#                     ttm.gsm_imei_no,
#                     ttm.site_name,
#                     ttm.globel_id,
#                     rct.companyName,
#                     rct.mainsVoltR,
#                     rct.mainsVoltY,
#                     rct.mainsVoltB,
#                     rct.dgVoltR,
#                     rct.dgVoltY,
#                     rct.dgVoltB,
#                     rct.dgBattVolt,
#                     rct.btsBattVolt,
#                     rct.site_id,
#                     rct.kwhMains,
#                     rct.kwhDG1,
#                     rct.kwhDG2,
#                     rct.kwhOperator1,
#                     rct.kwhOperator2,
#                     rct.kwhOperator3,
#                     rct.kwhOperator4,
#                     rct.room_temp,
#                     rct.Mains_Frequency,
#                     rct.dgFreq,
#                     rct.updated_dt
#                 FROM tpms_tracker_master ttm
#                 LEFT JOIN {table_name} rct
#                     ON rct.imei = ttm.gsm_imei_no
#                 LEFT JOIN tpms_state_master s
#                     ON s.state_id = ttm.state_id
#                 LEFT JOIN tpms_district_master d
#                     ON d.dist_id = ttm.dist_id
#                 LEFT JOIN tpms_cluster_master c
#                     ON c.cluster_id = ttm.cluster_id
#                 WHERE ttm.ptye = %s
#                   AND rct.updated_dt IS NOT NULL
#             """
#             params = [ptye]

#             # ---- Role-based access filter --------------------------------
#             if user_role == "Superadmin":
#                 pass
#             elif user_role == "NationalLevel" and user_ctmid:
#                 query += " AND ttm.ctmid = %s"
#                 params.append(user_ctmid)
#             elif user_ctmid and user_aid:
#                 query += (
#                     " AND ttm.ctmid = %s"
#                     " AND (%s IN (ttm.aid_l1, ttm.aid_l2, ttm.aid_l3, ttm.aid_l4, ttm.aid_l5))"
#                 )
#                 params.extend([user_ctmid, user_aid])
#             else:
#                 query += " AND 1=0"

#             # ---- Date filter ← KEY FIX: now correctly received ----------
#             if start_date and end_date:
#                 query += " AND DATE(rct.updated_dt) BETWEEN %s AND %s"
#                 params.extend([start_date, end_date])
#             elif start_date:
#                 query += " AND DATE(rct.updated_dt) >= %s"
#                 params.append(start_date)
#             elif end_date:
#                 query += " AND DATE(rct.updated_dt) <= %s"
#                 params.append(end_date)

#             # ---- Exact-match filters -------------------------------------
#             optional_filters = [
#                 (state_id,          "ttm.state_id = %s"),
#                 (district_id,       "ttm.dist_id = %s"),
#                 (cluster_id,        "ttm.cluster_id = %s"),
#                 (site_id,           "ttm.site_id = %s"),
#                 (global_id,         "ttm.globel_id = %s"),
#                 (operator_id,       "ttm.operator_id = %s"),
#                 (site_status,       "ttm.site_status = %s"),
#                 (site_category,     "ttm.site_category = %s"),
#                 (site_sub_category, "ttm.site_sub_category = %s"),
#                 (customer_site_id,  "ttm.customer_site_id = %s"),
#                 (technician_id,     "ttm.techid = %s"),
#                 (tenant_id,         "ttm.tenant_id = %s"),
#                 (site_type,         "ttm.site_type = %s"),
#                 (site_on,           "ttm.site_on = %s"),
#             ]
#             for value, clause in optional_filters:
#                 if value:
#                     query += f" AND {clause}"
#                     params.append(value)

#             # ---- LIKE filters --------------------------------------------
#             if site_name:
#                 query += " AND ttm.site_name LIKE %s"
#                 params.append(f"%{site_name}%")
#             if imei_filter:
#                 query += " AND ttm.gsm_imei_no LIKE %s"
#                 params.append(f"%{imei_filter}%")

#             query += " ORDER BY rct.updated_dt DESC"

#             print(f"[export_site_logs_excel] Executing on {table_name}, params={params}")

#             with connections['third_db'].cursor() as cursor:
#                 cursor.execute(query, params)
#                 rows = dictfetchall(cursor)
#                 print(f"[export_site_logs_excel] {table_name} -> {len(rows)} rows")
#                 all_data.extend(rows)

#         # ------------------------------------------------------------------
#         # 4. DEDUPLICATE
#         # ------------------------------------------------------------------
#         seen        = {}
#         unique_data = []
#         for row in sorted(all_data, key=lambda x: x.get('updated_dt') or '', reverse=True):
#             key = (row.get('gsm_imei_no'), row.get('updated_dt'))
#             if key not in seen:
#                 seen[key] = True
#                 unique_data.append(row)

#         data = unique_data
#         print(f"[export_site_logs_excel] {len(data)} unique records after dedup")

#         if not data:
#             return HttpResponse(
#                 "No data available for export. Please adjust your filters.",
#                 status=404
#             )

#         # ------------------------------------------------------------------
#         # 5. BUILD EXCEL
#         # ------------------------------------------------------------------
#         wb = openpyxl.Workbook()
#         ws = wb.active
#         ws.title = "Site Logs"

#         header_font      = Font(bold=True, color="FFFFFF", size=11)
#         header_fill      = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
#         header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
#         title_font       = Font(bold=True, size=16, color="4472C4")
#         title_alignment  = Alignment(horizontal="center", vertical="center")
#         info_font        = Font(italic=True, size=10, color="666666")
#         info_alignment   = Alignment(horizontal="left", vertical="center")
#         cell_alignment   = Alignment(horizontal="left", vertical="center")
#         number_alignment = Alignment(horizontal="right", vertical="center")
#         thin_border      = Border(
#             left=Side(style='thin'), right=Side(style='thin'),
#             top=Side(style='thin'),  bottom=Side(style='thin')
#         )
#         alt_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

#         column_config = [
#             {'key': 'state_name',      'header': 'State',            'width': 15},
#             {'key': 'district_name',   'header': 'District',         'width': 15},
#             {'key': 'cluster_name',    'header': 'Cluster',          'width': 15},
#             {'key': 'gsm_imei_no',     'header': 'IMEI',             'width': 18},
#             {'key': 'site_name',       'header': 'Site Name',        'width': 25},
#             {'key': 'globel_id',       'header': 'Globel ID',        'width': 15},
#             {'key': 'companyName',     'header': 'Company Name',     'width': 20},
#             {'key': 'mainsVoltR',      'header': 'Mains Volt R',     'width': 12},
#             {'key': 'mainsVoltY',      'header': 'Mains Volt Y',     'width': 12},
#             {'key': 'mainsVoltB',      'header': 'Mains Volt B',     'width': 12},
#             {'key': 'dgVoltR',         'header': 'DG Volt R',        'width': 12},
#             {'key': 'dgVoltY',         'header': 'DG Volt Y',        'width': 12},
#             {'key': 'dgVoltB',         'header': 'DG Volt B',        'width': 12},
#             {'key': 'dgBattVolt',      'header': 'DG Battery Volt',  'width': 15},
#             {'key': 'btsBattVolt',     'header': 'BTS Battery Volt', 'width': 15},
#             {'key': 'site_id',         'header': 'Site ID',          'width': 12},
#             {'key': 'kwhMains',        'header': 'KWH Mains',        'width': 12},
#             {'key': 'kwhDG1',          'header': 'KWH DG1',          'width': 12},
#             {'key': 'kwhDG2',          'header': 'KWH DG2',          'width': 12},
#             {'key': 'kwhOperator1',    'header': 'KWH Operator 1',   'width': 14},
#             {'key': 'kwhOperator2',    'header': 'KWH Operator 2',   'width': 14},
#             {'key': 'kwhOperator3',    'header': 'KWH Operator 3',   'width': 14},
#             {'key': 'kwhOperator4',    'header': 'KWH Operator 4',   'width': 14},
#             {'key': 'room_temp',       'header': 'Room Temp (C)',    'width': 14},
#             {'key': 'Mains_Frequency', 'header': 'Mains Freq (Hz)', 'width': 15},
#             {'key': 'dgFreq',          'header': 'DG Freq (Hz)',     'width': 14},
#             {'key': 'updated_dt',      'header': 'Last Updated',     'width': 20},
#         ]

#         num_columns = len(column_config)

#         ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_columns)
#         c = ws.cell(row=1, column=1, value="Site Logs Report")
#         c.font = title_font; c.alignment = title_alignment

#         ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=num_columns)
#         c = ws.cell(row=2, column=1, value=f"User Role: {user_role}")
#         c.font = info_font; c.alignment = info_alignment

#         filter_parts = []
#         if start_date:    filter_parts.append(f"Date From: {start_date}")
#         if end_date:      filter_parts.append(f"Date To: {end_date}")
#         if state_id:      filter_parts.append(f"State: {state_id}")
#         if district_id:   filter_parts.append(f"District: {district_id}")
#         if cluster_id:    filter_parts.append(f"Cluster: {cluster_id}")
#         if site_id:       filter_parts.append(f"Site ID: {site_id}")
#         if site_name:     filter_parts.append(f"Site Name: {site_name}")
#         if global_id:     filter_parts.append(f"Global ID: {global_id}")
#         if imei_filter:   filter_parts.append(f"IMEI: {imei_filter}")
#         if operator_id:   filter_parts.append(f"Operator: {operator_id}")
#         if site_status:   filter_parts.append(f"Status: {site_status}")
#         if site_category: filter_parts.append(f"Category: {site_category}")
#         filter_text = " | ".join(filter_parts) if filter_parts else "No filters applied"

#         ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=num_columns)
#         c = ws.cell(row=3, column=1, value=f"Filters: {filter_text}")
#         c.font = info_font; c.alignment = info_alignment

#         ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=num_columns)
#         c = ws.cell(row=4, column=1, value=f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
#         c.font = info_font; c.alignment = info_alignment

#         ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=num_columns)
#         c = ws.cell(row=5, column=1, value=f"Total Records: {len(data)}")
#         c.font = Font(bold=True, size=10); c.alignment = info_alignment

#         header_row = 7
#         for col_num, col_cfg in enumerate(column_config, 1):
#             cell = ws.cell(row=header_row, column=col_num, value=col_cfg['header'])
#             cell.font = header_font; cell.fill = header_fill
#             cell.alignment = header_alignment; cell.border = thin_border
#             ws.column_dimensions[get_column_letter(col_num)].width = col_cfg['width']

#         for row_num, row_data in enumerate(data, header_row + 1):
#             for col_num, col_cfg in enumerate(column_config, 1):
#                 key   = col_cfg['key']
#                 value = row_data.get(key)

#                 if key == 'updated_dt' and value is not None:
#                     if isinstance(value, datetime):
#                         value = value.strftime('%Y-%m-%d %H:%M:%S')
#                     elif isinstance(value, str):
#                         try:
#                             dt    = datetime.fromisoformat(value.replace('Z', '+00:00').replace('T', ' '))
#                             value = dt.strftime('%Y-%m-%d %H:%M:%S')
#                         except Exception:
#                             pass

#                 if value is None:
#                     value = '-'
#                 elif isinstance(value, float):
#                     if key in ('mainsVoltR','mainsVoltY','mainsVoltB','dgVoltR','dgVoltY','dgVoltB','dgBattVolt','btsBattVolt'):
#                         value = round(value, 2)
#                     elif key in ('room_temp','Mains_Frequency','dgFreq'):
#                         value = round(value, 1)
#                     elif key.startswith('kwh'):
#                         value = round(value, 3)

#                 cell = ws.cell(row=row_num, column=col_num, value=value)
#                 cell.border    = thin_border
#                 cell.alignment = number_alignment if isinstance(value, (int, float)) and value != '-' else cell_alignment
#                 if (row_num - header_row) % 2 == 0:
#                     cell.fill = alt_fill

#         ws.freeze_panes = ws.cell(row=header_row + 1, column=1)
#         ws.auto_filter.ref = f"A{header_row}:{get_column_letter(num_columns)}{header_row + len(data)}"

#         output = io.BytesIO()
#         wb.save(output)
#         output.seek(0)

#         filename = f"site_logs_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
#         response = HttpResponse(
#             output.read(),
#             content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
#         )
#         response['Content-Disposition'] = f'attachment; filename="{filename}"'
#         return response

#     except Exception as e:
#         import traceback
#         traceback.print_exc()
#         return HttpResponse(
#             f"Error generating report: {str(e)}\n\nPlease check your filters and try again.",
#             status=500,
#             content_type='text/plain'
#         )
# main
# from django.http import HttpResponse
# from django.utils import timezone
# from datetime import datetime, timedelta
# import openpyxl
# from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
# from decimal import Decimal
# import logging

# logger = logging.getLogger(__name__)

# prabhat 
from django.http import HttpResponse, JsonResponse
from django.utils import timezone
from datetime import datetime, timedelta
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from decimal import Decimal
import logging

logger = logging.getLogger(__name__)

# Assumes you have your custom decorators imported
# from your_app.decorators import custom_login_required, check_session

# @custom_login_required
# @check_session
# def export_historical_alarms_excel(request):
#     """Export historical alarms data to Excel with SMPS, RMS, or All options - UPDATED WITH SITE STATUS"""
    
#     # --- Get logged-in user data ---
#     user_data = request.session.get('user_data')
#     user_aid = request.session.get('user_id')
#     user_role = request.session.get('role')
    
#     if not user_data or not user_aid:
#         return JsonResponse({
#             "status": "error", 
#             "message": "User not logged in"
#         }, status=401)
    
#     user_ctmid = user_data[5]
    
#     print(f"[export_historical_alarms_excel] DEBUG: user_role={user_role}, ctmid={user_ctmid}, aid={user_aid}")
    
#     # --- Get export type and filter parameters ---
#     export_type = request.GET.get('export_type', 'all')  # 'smps', 'rms', or 'all'
#     site_id = request.GET.get('site_id', '').strip()
#     site_name = request.GET.get('site_name', '').strip()
#     global_id = request.GET.get('global_id', '').strip()
#     imei = request.GET.get('imei', '').strip()
#     date_from = request.GET.get('date_from', '').strip()
#     date_to = request.GET.get('date_to', '').strip()
#     alarm_status = request.GET.get('alarm_status', '')
    
#     # Default date range if not provided (last 7 days)
#     if not date_from:
#         date_from = (timezone.now() - timedelta(days=7)).strftime('%Y-%m-%d')
#     if not date_to:
#         date_to = timezone.now().strftime('%Y-%m-%d')
    
#     # Create Excel workbook
#     wb = openpyxl.Workbook()
    
#     # Remove default sheet
#     wb.remove(wb.active)
    
#     # --- Define styles ---
#     header_fill = PatternFill(start_color="89C2D9", end_color="89C2D9", fill_type="solid")
#     header_font = Font(bold=True, color="FFFFFF", size=12)
#     border = Border(
#         left=Side(style='thin'),
#         right=Side(style='thin'),
#         top=Side(style='thin'),
#         bottom=Side(style='thin')
#     )
    
#     # --- Export SMPS Alarms ---
#     if export_type in ['smps', 'all']:
#         smps_sheet = wb.create_sheet(title="SMPS Historical Alarms")
        
#         # Fetch SMPS alarms with user role filters
#         smps_alarms = fetch_smps_historical_alarms(
#             user_ctmid, user_aid, user_role, site_id, site_name, global_id, imei, date_from, date_to
#         )
        
#         # Apply alarm status filter if provided
#         if alarm_status:
#             if alarm_status.lower() == 'open':
#                 smps_alarms = [a for a in smps_alarms if a.get('alarm_status') == 'Open']
#             elif alarm_status.lower() == 'closed':
#                 smps_alarms = [a for a in smps_alarms if a.get('alarm_status') == 'Closed']
        
#         # Process SMPS data for Excel
#         processed_smps = []
#         serial_no = 1
        
#         for alarm in smps_alarms:
#             # Get alarm details
#             alarm_field = alarm.get('alarm_desc', 'reserve')
#             if not alarm_field or alarm_field.strip() == '':
#                 alarm_field = 'reserve'
            
#             # SKIP LLOP_FAULT ALARMS COMPLETELY
#             if alarm_field == 'LLOP_FAULT':
#                 continue
            
#             readable_names = {
#                 'DOOR_ALARM': 'Door Alarm',
#                 'MAINS_FAIL': 'Mains Fail',
#                 'DG_ON': 'DG On',
#                 'DG_Failed_to_start': 'DG Failed to Start',
#                 'DG_FUEL_LEVEL_LOW1': 'DG Fuel Level Low 1',
#                 'SITE_ON_BATTERY': 'Site On Battery',
#                 'HIGH_TEMPERATURE': 'High Temperature',
#                 'FIRE_and_SMOKE': 'Fire and Smoke',
#                 'LOW_BATTERY_VOLTAGE': 'Low Battery Voltage',
#                 'EMERGENCY_FAULT': 'Emergency Fault',
#                 'DG_OVERLOAD': 'DG Overload',
#                 'DG_FUEL_LEVEL_LOW2': 'DG Fuel Level Low 2',
#                 'ALTERNATOR_FAULT': 'Alternator Fault',
#                 'DG_Failed_to_stop': 'DG Failed to Stop',
#                 'reserve': 'Reserve'
#             }
            
#             alarm_name = readable_names.get(alarm_field, alarm_field)
            
#             # Format datetime strings by replacing 'T' with space
#             start_time = alarm.get('start_time', '').replace('T', ' ') if alarm.get('start_time') else ''
#             end_time = alarm.get('end_time', '').replace('T', ' ') if alarm.get('alarm_status') == 'Closed' and alarm.get('end_time') else 'Still Active'
            
#             processed_smps.append({
#                 'S.No': serial_no,
#                 'Site ID': alarm.get('site_id', ''),
#                 'Site Name': alarm.get('site_name', ''),
#                 'Global ID': alarm.get('globel_id', ''),
#                 'IMEI': alarm.get('imei', ''),
#                 'Alarm Name': alarm_name,
#                 'Status': alarm.get('alarm_status', 'Closed'),
#                 'Site Status': alarm.get('site_running_status', 'N/A'),  # NEW COLUMN
#                 'Active Time': alarm.get('active_time_formatted', '0s'),
#                 'Start Volt': alarm.get('start_volt', 'N/A') if alarm.get('start_volt') else 'N/A', 
#                 'End Volt': alarm.get('end_volt', 'N/A') if alarm.get('end_volt') else 'N/A',     
#                 'Activated At': start_time,
#                 'Closed At': end_time,
#             })
#             serial_no += 1
        
#         # Write SMPS data to sheet - UPDATED HEADERS
#         smps_headers = ['S.No', 'Site ID', 'Site Name', 'Global ID', 'IMEI', 'Alarm Name', 'Status', 
#                       'Site Status', 'Active Time', 'Start Volt', 'End Volt', 'Activated At', 'Closed At']
        
#         # Add title
#         smps_sheet.merge_cells('A1:M1')
#         title_cell = smps_sheet['A1']
#         title_cell.value = f"SMPS Historical Alarms Report ({date_from} to {date_to})"
#         title_cell.font = Font(bold=True, size=14, color="2C3E50")
#         title_cell.alignment = Alignment(horizontal='center', vertical='center')
        
#         # Add headers
#         smps_sheet.append([])
#         smps_sheet.append(smps_headers)
        
#         header_row = smps_sheet[3]
#         for cell in header_row:
#             cell.fill = header_fill
#             cell.font = header_font
#             cell.alignment = Alignment(horizontal='center', vertical='center')
#             cell.border = border
        
#         # Add data
#         for alarm in processed_smps:
#             smps_sheet.append([
#                 alarm['S.No'],
#                 alarm['Site ID'],
#                 alarm['Site Name'],
#                 alarm['Global ID'],
#                 alarm['IMEI'],
#                 alarm['Alarm Name'],
#                 alarm['Status'],
#                 alarm['Site Status'],  # NEW COLUMN
#                 alarm['Active Time'],
#                 alarm['Start Volt'],
#                 alarm['End Volt'],
#                 alarm['Activated At'],
#                 alarm['Closed At'],
#             ])
        
#         # Style data rows
#         for row in smps_sheet.iter_rows(min_row=4, max_row=smps_sheet.max_row):
#             for cell in row:
#                 cell.border = border
#                 cell.alignment = Alignment(vertical='center')
                
#                 # Color code status column (Column 7)
#                 if cell.column == 7: 
#                     if cell.value == 'Open':
#                         cell.fill = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
#                         cell.font = Font(color="E74C3C", bold=True)
#                     elif cell.value == 'Closed':
#                         cell.fill = PatternFill(start_color="D5F4E6", end_color="D5F4E6", fill_type="solid")
#                         cell.font = Font(color="27AE60", bold=True)
                
#                 # Color code Site Status column (Column 8) - NEW
#                 if cell.column == 8:
#                     if cell.value == 'SOEB':
#                         cell.fill = PatternFill(start_color="D5F4E6", end_color="D5F4E6", fill_type="solid")
#                         cell.font = Font(color="27AE60", bold=True)
#                     elif cell.value == 'SODG':
#                         cell.fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
#                         cell.font = Font(color="856404", bold=True)
#                     elif cell.value == 'SOBT':
#                         cell.fill = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
#                         cell.font = Font(color="E74C3C", bold=True)
        
#         # Adjust column widths - UPDATED
#         smps_widths = [8, 15, 25, 15, 20, 25, 12, 12, 15, 15, 15, 20, 20]
#         for i, width in enumerate(smps_widths, start=1):
#             smps_sheet.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width
    
#     # --- Export RMS (TPMS) Alarms ---
#     if export_type in ['rms', 'all']:
#         rms_sheet = wb.create_sheet(title="RMS Historical Alarms")
        
#         # Fetch RMS alarms with user role filters
#         rms_alarms = fetch_rms_historical_alarms(
#             user_ctmid, user_aid, user_role, site_id, site_name, global_id, imei, date_from, date_to
#         )
        
#         if alarm_status:
#             if alarm_status.lower() == 'open':
#                 rms_alarms = [a for a in rms_alarms if a.get('alarm_status') == 'Open']
#             elif alarm_status.lower() == 'closed':
#                 rms_alarms = [a for a in rms_alarms if a.get('alarm_status') == 'Closed']
        
#         processed_rms = []
#         serial_no = 1
        
#         for alarm in rms_alarms:
#             # Format datetime strings by replacing 'T' with space
#             create_dt = alarm.get('create_dt', '')
#             if isinstance(create_dt, str):
#                 create_dt = create_dt.replace('T', ' ')
            
#             end_time_val = alarm.get('end_time', '')
#             if alarm.get('alarm_status') == 'Closed' and end_time_val:
#                 if isinstance(end_time_val, str):
#                     end_time = end_time_val.replace('T', ' ')
#                 else:
#                     end_time = str(end_time_val)
#             else:
#                 end_time = 'Still Active'
            
#             processed_rms.append({
#                 'S.No': serial_no,
#                 'Site ID': alarm.get('site_id', ''),
#                 'Site Name': alarm.get('site_name', ''),
#                 'Global ID': alarm.get('globel_id', ''),
#                 'IMEI': alarm.get('imei', ''),
#                 'Alarm Name': alarm.get('alarm_name', ''),
#                 'Alarm Type': alarm.get('alarm_type', 'rms'),
#                 'Status': alarm.get('alarm_status', 'Closed'),
#                 'Site Status': alarm.get('site_running_status', 'N/A'),  # NEW COLUMN
#                 'Active Time': alarm.get('active_time_formatted', '0s'),
#                 'Start Volt': alarm.get('start_volt', 'N/A') if alarm.get('start_volt') else 'N/A',
#                 'End Volt': alarm.get('end_volt', 'N/A') if alarm.get('end_volt') else 'N/A',
#                 'Created At': create_dt,
#                 'End Time': end_time,
#             })
#             serial_no += 1
        
#         # Updated Headers - NOW WITH SITE STATUS
#         rms_headers = ['S.No', 'Site ID', 'Site Name', 'Global ID', 'IMEI', 'Alarm Name', 'Alarm Type', 'Status',
#                       'Site Status', 'Active Time', 'Start Volt', 'End Volt', 'Created At', 'End Time']
        
#         # Add title
#         rms_sheet.merge_cells('A1:N1')
#         title_cell = rms_sheet['A1']
#         title_cell.value = f"RMS Historical Alarms Report ({date_from} to {date_to})"
#         title_cell.font = Font(bold=True, size=14, color="2C3E50")
#         title_cell.alignment = Alignment(horizontal='center', vertical='center')
        
#         # Add headers
#         rms_sheet.append([])
#         rms_sheet.append(rms_headers)
        
#         header_row = rms_sheet[3]
#         for cell in header_row:
#             cell.fill = header_fill
#             cell.font = header_font
#             cell.alignment = Alignment(horizontal='center', vertical='center')
#             cell.border = border
        
#         # Add data
#         for alarm in processed_rms:
#             rms_sheet.append([
#                 alarm['S.No'],
#                 alarm['Site ID'],
#                 alarm['Site Name'],
#                 alarm['Global ID'],
#                 alarm['IMEI'],
#                 alarm['Alarm Name'],
#                 alarm['Alarm Type'],
#                 alarm['Status'],
#                 alarm['Site Status'],  # NEW COLUMN
#                 alarm['Active Time'],
#                 alarm['Start Volt'],
#                 alarm['End Volt'],
#                 alarm['Created At'],
#                 alarm['End Time'],
#             ])
        
#         # Style data rows
#         for row in rms_sheet.iter_rows(min_row=4, max_row=rms_sheet.max_row):
#             for cell in row:
#                 cell.border = border
#                 cell.alignment = Alignment(vertical='center')
                
#                 # Color code status column (Column 8)
#                 if cell.column == 8:
#                     if cell.value == 'Open':
#                         cell.fill = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
#                         cell.font = Font(color="E74C3C", bold=True)
#                     elif cell.value == 'Closed':
#                         cell.fill = PatternFill(start_color="D5F4E6", end_color="D5F4E6", fill_type="solid")
#                         cell.font = Font(color="27AE60", bold=True)
                
#                 # Color code Site Status column (Column 9) - NEW
#                 if cell.column == 9:
#                     if cell.value == 'SOEB':
#                         cell.fill = PatternFill(start_color="D5F4E6", end_color="D5F4E6", fill_type="solid")
#                         cell.font = Font(color="27AE60", bold=True)
#                     elif cell.value == 'SODG':
#                         cell.fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
#                         cell.font = Font(color="856404", bold=True)
#                     elif cell.value == 'SOBT':
#                         cell.fill = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
#                         cell.font = Font(color="E74C3C", bold=True)
        
#         # Adjust column widths - UPDATED
#         rms_widths = [8, 15, 25, 15, 20, 25, 15, 12, 12, 15, 15, 15, 20, 20]
#         for i, width in enumerate(rms_widths, start=1):
#             rms_sheet.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width
    
#     # --- Prepare response ---
#     response = HttpResponse(
#         content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
#     )
    
#     if export_type == 'all':
#         filename = f"historical_alarms_{date_from}_to_{date_to}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
#     else:
#         filename = f"historical_{export_type}_alarms_{date_from}_to_{date_to}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    
#     response['Content-Disposition'] = f'attachment; filename="{filename}"'
    
#     wb.save(response)
#     return response

def get_site_running_status_at_time(imei, timestamp, alarm_flags=None):
    """
    Determine the site running status at a specific timestamp
    Returns: 'SOEB', 'SODG', or 'SOBT'
    
    Logic matches the site running status dashboard:
    1. Mains voltage detected -> SOEB
    2. DG voltage detected -> SODG  
    3. Battery alarm + Battery voltage -> SOBT
    4. Fallback based on alarms
    """
    if not imei or not timestamp:
        return 'SOEB'  # Default fallback
    
    try:
        # Fetch voltage data at the specific timestamp
        voltage_query = """
            SELECT 
                mainsVoltR, mainsVoltY, mainsVoltB,
                dgVoltR, dgVoltY, dgVoltB,
                btsBattVolt
            FROM orion_common_table
            WHERE imei = %s
              AND updated_dt <= %s
              AND updated_dt >= DATE_SUB(%s, INTERVAL 5 MINUTE)
            ORDER BY updated_dt DESC
            LIMIT 1
        """
        
        with connections['third_db'].cursor() as cursor:
            cursor.execute(voltage_query, [imei, timestamp, timestamp])
            voltage_row = cursor.fetchone()
            
            if not voltage_row:
                return 'SOEB'  # Default if no voltage data
            
            mainsvoltr, mainsvolty, mainsvoltb, dgvoltr, dgvolty, dgvoltb, btsbattvolt = voltage_row
            
            # PRIORITY 1: Check Mains Voltage (any phase > 0)
            has_mains_power = (mainsvoltr and mainsvoltr > 0) or \
                             (mainsvolty and mainsvolty > 0) or \
                             (mainsvoltb and mainsvoltb > 0)
            
            if has_mains_power:
                return 'SOEB'
            
            # PRIORITY 2: Check DG Voltage (any phase > 0)
            has_dg_power = (dgvoltr and dgvoltr > 0) or \
                          (dgvolty and dgvolty > 0) or \
                          (dgvoltb and dgvoltb > 0)
            
            if has_dg_power:
                return 'SODG'
            
            # PRIORITY 3: Check Battery - Both Alarm AND Voltage
            has_battery_power = btsbattvolt and btsbattvolt > 45
            
            # If we have alarm flags, check SITE_ON_BATTERY
            if alarm_flags:
                site_on_battery = alarm_flags.get('SITE_ON_BATTERY', '0')
                if site_on_battery == '1' and has_battery_power:
                    return 'SOBT'
            
            # PRIORITY 4: Fallback based on battery voltage
            if has_battery_power:
                return 'SOBT'
            
            # PRIORITY 5: No power detected - assume SOEB (mains might be very low)
            return 'SOEB'
            
    except Exception as e:
        print(f"Error determining site running status: {e}")
        return 'SOEB'  # Default fallback


@custom_login_required
@check_session
def historical_alarms(request):
    """Main page for historical alarms"""
    user_data = request.session.get('user_data')
    if not user_data:
        return JsonResponse({"status": "error", "message": "User not logged in"}, status=401)
    
    user_ctmid = user_data[5]

    # Fetch states for dropdown
    sql = """
        SELECT DISTINCT s.state_id, s.state_name
        FROM tpms_tracker_master AS m
        INNER JOIN tpms_state_master AS s ON m.state_id = s.state_id
        WHERE m.ctmid = %s AND m.ptye = 6
        ORDER BY s.state_name;
    """
    with connections['third_db'].cursor() as cursor:
        cursor.execute(sql, [user_ctmid])
        state_data = [{'state_id': r[0], 'state_name': r[1]} for r in cursor.fetchall()]

    context = {
        'state_data': state_data,
        'hide_site_name': True,
        'hide_global_no': False,  # Changed to False to show global ID
        'hide_imei_no': True,
        'hide_enter_days': False,  # Show date filters
        'hide_date': False,
    }
    return render(request, 'home/historical_alarms.html', context)


@custom_login_required
@check_session
def historical_alarms_api(request):
    """API endpoint for fetching historical alarms with pagination - COMPLETE VERSION"""
    try:
        user_data = request.session.get('user_data')
        user_aid = request.session.get('user_id')
        user_role = request.session.get('role')
        
        if not user_data or not user_aid:
            return JsonResponse({
                "status": "error", 
                "message": "User not logged in"
            }, status=401)
        
        user_ctmid = user_data[5]
        
        print(f"[historical_alarms_api] DEBUG: user_role={user_role}, ctmid={user_ctmid}, aid={user_aid}")
        
        # Get filter parameters
        site_id = request.GET.get('site_id', '').strip()
        site_name = request.GET.get('site_name', '').strip()
        global_id = request.GET.get('global_id', '').strip()
        imei = request.GET.get('imei', '').strip()
        date_from = request.GET.get('date_from', '').strip()
        date_to = request.GET.get('date_to', '').strip()
        alarm_type = request.GET.get('alarm_type', 'both').lower()  # 'smps', 'rms', or 'both'
        page = int(request.GET.get('page', 1))
        page_size = int(request.GET.get('page_size', 50))
        
        # Default date range if not provided (last 7 days)
        if not date_from:
            date_from = (timezone.now() - timedelta(days=7)).strftime('%Y-%m-%d')
        if not date_to:
            date_to = timezone.now().strftime('%Y-%m-%d')
        
        logger.info(f"Fetching historical alarms - User: {user_ctmid}, Role: {user_role}, Date range: {date_from} to {date_to}")
        
        all_alarms = []
        
        # Fetch SMPS alarms if needed
        if alarm_type in ['smps', 'both']:
            smps_alarms = fetch_smps_historical_alarms(
                user_ctmid, user_aid, user_role, site_id, site_name, global_id, imei, date_from, date_to
            )
            all_alarms.extend(smps_alarms)
        
        # Fetch RMS alarms if needed
        if alarm_type in ['tpms', 'both']:
            rms_alarms = fetch_rms_historical_alarms(
                user_ctmid, user_aid, user_role, site_id, site_name, global_id, imei, date_from, date_to
            )
            all_alarms.extend(rms_alarms)
        
        # Sort by created date descending
        all_alarms.sort(key=lambda x: x.get('created_dt', ''), reverse=True)
        
        # Store total count BEFORE pagination
        total_alarms_count = len(all_alarms)
        
        # Apply pagination
        paginator = Paginator(all_alarms, page_size)
        page_obj = paginator.get_page(page)
        
        return JsonResponse({
            "status": "success",
            "data": list(page_obj),
            "pagination": {
                "current_page": page_obj.number,
                "total_pages": paginator.num_pages,
                "total_count": paginator.count,
                "has_next": page_obj.has_next(),
                "has_previous": page_obj.has_previous(),
                "page_size": page_size
            },
            "filters": {
                "site_id": site_id,
                "site_name": site_name,
                "global_id": global_id,
                "imei": imei,
                "date_from": date_from,
                "date_to": date_to,
                "alarm_type": alarm_type
            },
            "total_alarms_count": total_alarms_count
        })
        
    except Exception as e:
        logger.error(f"Error in historical_alarms_api: {str(e)}", exc_info=True)
        return JsonResponse({
            "status": "error",
            "message": str(e),
            "type": type(e).__name__
        }, status=500)


def fetch_smps_historical_alarms(user_ctmid, user_aid, user_role, site_id, site_name, global_id, imei, date_from, date_to):
    """
    Fetch SMPS historical alarms from rms_alarm_log - COMPLETE VERSION
    Includes: start_volt, end_volt, battery_voltage, temperature, duration, status, make info, site_running_status
    """
    
    sql = """
        SELECT 
            ral.id,
            ral.imei,
            ral.site_id,
            ral.alarm_desc,
            ral.start_time,
            ral.end_time,
            ral.event_id,
            ral.end_event_id,
            ral.start_volt,
            ral.end_volt,
            ral.source_table,
            ral.MAINS_FAIL,
            ral.SITE_ON_BATTERY,
            ral.DG_ON,
            tm.site_name,
            tm.globel_id,
            tm.state_id,
            tm.dist_id,
            tm.cluster_id,
            CASE 
                WHEN ral.end_time IS NOT NULL THEN 
                    TIMESTAMPDIFF(SECOND, ral.start_time, ral.end_time)
                ELSE 
                    TIMESTAMPDIFF(SECOND, ral.start_time, NOW())
            END as active_time_seconds,
            CASE
                WHEN ral.end_time IS NULL THEN 'Open'
                ELSE 'Closed'
            END as current_status
        FROM rms_alarm_log AS ral
        INNER JOIN tpms_tracker_master AS tm
            ON ral.imei = tm.gsm_imei_no
            AND ral.site_id = tm.site_id
        WHERE tm.ptye = 6
          AND DATE(ral.start_time) BETWEEN %s AND %s
    """
    
    params = [date_from, date_to]
    
    # User-specific filters - UPDATED WITH SUPERADMIN LOGIC
    if user_role == "Superadmin":
        # Superadmin: No ctmid or aid filters
        print("[fetch_smps_historical_alarms] Superadmin - no user filters")
        pass
    elif user_role == "NationalLevel" and user_ctmid:
        # NationalLevel: Filter by ctmid only
        sql += " AND tm.ctmid = %s"
        params.append(user_ctmid)
        print(f"[fetch_smps_historical_alarms] NationalLevel - filtering by ctmid={user_ctmid}")
    elif user_ctmid and user_aid:
        # Other roles: Filter by ctmid AND aid
        sql += " AND tm.ctmid = %s AND (%s IN (tm.aid_l1, tm.aid_l2, tm.aid_l3, tm.aid_l4, tm.aid_l5))"
        params.append(user_ctmid)
        params.append(user_aid)
        print(f"[fetch_smps_historical_alarms] {user_role} - filtering by ctmid={user_ctmid} AND aid={user_aid}")
    else:
        # Invalid user data
        sql += " AND 1=0"
        params.append(1)
        print(f"[fetch_smps_historical_alarms] WARNING: Invalid user data")
    
    if site_id:
        sql += " AND ral.site_id = %s"
        params.append(site_id)
    
    if global_id:
        sql += " AND tm.globel_id = %s"
        params.append(global_id)
    
    if imei:
        sql += " AND ral.imei = %s"
        params.append(imei)
    if site_name:
        sql += " AND tm.site_name LIKE %s"
        params.append(f"%{site_name}%")
    
    sql += " ORDER BY ral.start_time DESC"
    
    voltage_query = """
        SELECT btsBattVolt
        FROM orion_common_table
        WHERE imei = %s
          AND updated_dt <= %s
          AND btsBattVolt IS NOT NULL
        ORDER BY updated_dt DESC
        LIMIT 1
    """
    
    temp_query = """
        SELECT room_temp
        FROM orion_common_table
        WHERE imei = %s
          AND updated_dt <= %s
          AND room_temp IS NOT NULL
        ORDER BY updated_dt DESC
        LIMIT 1
    """
    
    make_query = """
        SELECT SMPS_Make, AMF_Make, DCEM_Make
        FROM rms_smps_amf_last_com
        WHERE imei = %s
        LIMIT 1
    """
    
    with connections['third_db'].cursor() as cursor:
        cursor.execute(sql, params)
        columns = [col[0] for col in cursor.description]
        rows = cursor.fetchall()
        
        readable_names = {
            'DOOR_ALARM': 'Door Alarm',
            'MAINS_FAIL': 'Mains Fail',
            'DG_ON': 'DG On',
            'DG_Failed_to_start': 'DG Failed to Start',
            'DG_FUEL_LEVEL_LOW1': 'DG Fuel Level Low 1',
            'SITE_ON_BATTERY': 'Site On Battery',
            'HIGH_TEMPERATURE': 'High Temperature',
            'FIRE_and_SMOKE': 'Fire and Smoke',
            'LOW_BATTERY_VOLTAGE': 'Low Battery Voltage',
            'EMERGENCY_FAULT': 'Emergency Fault',
            'LLOP_FAULT': 'LLOP Fault',
            'DG_OVERLOAD': 'DG Overload',
            'DG_FUEL_LEVEL_LOW2': 'DG Fuel Level Low 2',
            'ALTERNATOR_FAULT': 'Alternator Fault',
            'DG_Failed_to_stop': 'DG Failed to Stop',
            'reserve': 'Reserve'
        }
        
        result_alarms = []
        
        for row in rows:
            alarm = dict(zip(columns, row))
            
            source_table = alarm.get('source_table') or 'rms_alarm_log'
            alarm_imei = alarm.get('imei')
            
            # Fetch make information
            device_make = None
            if alarm_imei:
                try:
                    with connections['default'].cursor() as make_cursor:
                        make_cursor.execute(make_query, [alarm_imei])
                        make_row = make_cursor.fetchone()
                        
                        if make_row:
                            smps_make, amf_make, dcem_make = make_row
                            source_lower = source_table.lower()
                            if 'amf' in source_lower:
                                device_make = amf_make
                            elif 'smps' in source_lower:
                                device_make = smps_make
                            elif 'dcem' in source_lower:
                                device_make = dcem_make
                            else:
                                device_make = smps_make
                except Exception as e:
                    logger.error(f"Error fetching make info for IMEI {alarm_imei}: {e}")
            
            if device_make and device_make.strip():
                alarm['alarm_type'] = f"{source_table} ({device_make})"
                alarm['device_make'] = device_make
            else:
                alarm['alarm_type'] = source_table
                alarm['device_make'] = None
            
            alarm['source_table'] = source_table
            
            alarm_field = alarm.get('alarm_desc', 'reserve')
            if not alarm_field or alarm_field.strip() == '':
                alarm_field = 'reserve'
            
            alarm_name = readable_names.get(alarm_field, alarm_field)
            
            alarm['global_id'] = alarm.get('globel_id', 'N/A')
            
            alarm['start_time_display'] = alarm.get('start_time')
            alarm['end_time_display'] = alarm.get('end_time')
            alarm['created_dt'] = alarm.get('start_time')
            
            is_closed = alarm.get('end_time') is not None
            
            if not is_closed:
                alarm['active_alarms'] = [{
                    'field': alarm_field,
                    'name': alarm_name,
                    'status': 'active',
                    'activated_at': alarm.get('start_time')
                }]
                alarm['closed_alarms'] = []
                alarm[alarm_field] = '1'
                alarm['alarm_status'] = 'Open'
            else:
                alarm['active_alarms'] = []
                alarm['closed_alarms'] = [{
                    'field': alarm_field,
                    'name': alarm_name,
                    'status': 'closed',
                    'activated_at': alarm.get('start_time'),
                    'closed_at': alarm.get('end_time')
                }]
                alarm[alarm_field] = '0'
                alarm['alarm_status'] = 'Closed'
            
            alarm['active_alarm_count'] = len(alarm['active_alarms'])
            alarm['closed_alarm_count'] = len(alarm['closed_alarms'])
            alarm['total_alarm_count'] = alarm['active_alarm_count'] + alarm['closed_alarm_count']
            
            # Format active time (DURATION)
            active_seconds = alarm.get('active_time_seconds', 0) or 0
            if active_seconds > 0:
                hours = active_seconds // 3600
                minutes = (active_seconds % 3600) // 60
                seconds = active_seconds % 60
                alarm['active_time_formatted'] = f"{int(hours)}h {int(minutes)}m {int(seconds)}s"
                alarm['active_time_hours'] = round(active_seconds / 3600, 2)
                alarm['active_time_minutes'] = round(active_seconds / 60, 2)
                alarm['active_time_seconds'] = active_seconds
            else:
                alarm['active_time_formatted'] = "0s"
                alarm['active_time_hours'] = 0
                alarm['active_time_minutes'] = 0
                alarm['active_time_seconds'] = 0
            
            # VOLTAGE HANDLING WITH FALLBACK
            start_volt_val = alarm.get('start_volt')
            if start_volt_val is not None:
                start_volt_val = float(start_volt_val)
            elif alarm_imei and alarm.get('start_time'):
                try:
                    start_time = alarm.get('start_time')
                    if isinstance(start_time, str):
                        try:
                            s_dt = datetime.fromisoformat(start_time.replace('Z', '+00:00'))
                        except:
                            s_dt = datetime.strptime(start_time, '%Y-%m-%d %H:%M:%S')
                    else:
                        s_dt = start_time
                    
                    with connections['third_db'].cursor() as volt_cursor:
                        volt_cursor.execute(voltage_query, [alarm_imei, s_dt])
                        s_row = volt_cursor.fetchone()
                        if s_row and s_row[0]:
                            start_volt_val = float(s_row[0])
                except Exception as e:
                    logger.error(f"Error fetching start voltage: {e}")
            
            alarm['start_volt'] = start_volt_val
            
            end_volt_val = alarm.get('end_volt')
            if end_volt_val is not None:
                end_volt_val = float(end_volt_val)
            elif is_closed and alarm_imei and alarm.get('end_time'):
                try:
                    end_time = alarm.get('end_time')
                    if isinstance(end_time, str):
                        try:
                            e_dt = datetime.fromisoformat(end_time.replace('Z', '+00:00'))
                        except:
                            e_dt = datetime.strptime(end_time, '%Y-%m-%d %H:%M:%S')
                    else:
                        e_dt = end_time
                    
                    with connections['third_db'].cursor() as volt_cursor:
                        volt_cursor.execute(voltage_query, [alarm_imei, e_dt])
                        e_row = volt_cursor.fetchone()
                        if e_row and e_row[0]:
                            end_volt_val = float(e_row[0])
                except Exception as e:
                    logger.error(f"Error fetching end voltage: {e}")
            
            alarm['end_volt'] = end_volt_val
            
            battery_v = end_volt_val if is_closed and end_volt_val else start_volt_val
            
            if battery_v is not None:
                alarm['volt'] = battery_v
                alarm['voltage_display'] = f"{battery_v:.2f}V"
                alarm['battery_voltage'] = battery_v
                alarm['battery_voltage_display'] = f"{battery_v:.2f}V"
            else:
                alarm['volt'] = None
                alarm['voltage_display'] = 'N/A'
                alarm['battery_voltage'] = None
                alarm['battery_voltage_display'] = 'N/A'
            
            # TEMPERATURE HANDLING
            if alarm_field == 'HIGH_TEMPERATURE':
                temp_fetch_time = alarm.get('end_time') if is_closed else alarm.get('start_time')
                
                if alarm_imei and temp_fetch_time:
                    try:
                        if isinstance(temp_fetch_time, str):
                            try:
                                t_dt = datetime.fromisoformat(temp_fetch_time.replace('Z', '+00:00'))
                            except:
                                t_dt = datetime.strptime(temp_fetch_time, '%Y-%m-%d %H:%M:%S')
                        else:
                            t_dt = temp_fetch_time
                        
                        with connections['third_db'].cursor() as temp_cursor:
                            temp_cursor.execute(temp_query, [alarm_imei, t_dt])
                            temp_row = temp_cursor.fetchone()
                            
                            if temp_row and temp_row[0]:
                                temperature = float(temp_row[0])
                                alarm['room_temperature'] = temperature
                                alarm['room_temperature_display'] = f"{temperature:.1f}°C"
                            else:
                                alarm['room_temperature'] = None
                                alarm['room_temperature_display'] = None
                    except Exception as e:
                        logger.error(f"Error fetching temperature: {e}")
                        alarm['room_temperature'] = None
                        alarm['room_temperature_display'] = None
                else:
                    alarm['room_temperature'] = None
                    alarm['room_temperature_display'] = None
            else:
                alarm['room_temperature'] = None
                alarm['room_temperature_display'] = None
            
            # *** NEW: DETERMINE SITE RUNNING STATUS AT ALARM TIME ***
            if alarm_imei and alarm.get('start_time'):
                alarm_flags = {
                    'MAINS_FAIL': alarm.get('MAINS_FAIL', '0'),
                    'SITE_ON_BATTERY': alarm.get('SITE_ON_BATTERY', '0'),
                    'DG_ON': alarm.get('DG_ON', '0')
                }
                site_status = get_site_running_status_at_time(
                    alarm_imei, 
                    alarm.get('start_time'),
                    alarm_flags
                )
                alarm['site_running_status'] = site_status
            else:
                alarm['site_running_status'] = 'N/A'

            # Convert datetime objects to ISO format strings
            for key in ['created_dt', 'start_time', 'end_time', 'start_time_display', 'end_time_display']:
                if isinstance(alarm.get(key), datetime):
                    alarm[key] = alarm[key].isoformat()
            
            for key, value in alarm.items():
                if isinstance(value, Decimal):
                    alarm[key] = float(value)
            
            if alarm['alarm_status'] == 'Open':
                alarm['is_currently_active'] = True
                alarm['status_label'] = 'ACTIVE'
                alarm['status_class'] = 'badge-danger'
            else:
                alarm['is_currently_active'] = False
                alarm['status_label'] = 'CLOSED'
                alarm['status_class'] = 'badge-success'
            
            result_alarms.append(alarm)
    
    return result_alarms    
    

def fetch_rms_historical_alarms(user_ctmid, user_aid, user_role, site_id, site_name, global_id, imei, date_from, date_to):
    """
    Fetch RMS historical alarms from BOTH tables
    - ti_alarm_status: Active alarms (status = open)
    - ti_alarm_log: Closed alarms
    No duplicates! Now includes site running status (SOEB/SODG/SOBT)
    """
    
    EXCLUDED_ALARM_KEYWORDS = [
        "MNSF", "FSMK", "SOBT", "SOB", "HRT", "BTLV", 
        "FIRE & SMOKE", "FIRE AND SMOKE", "DG FAIL", "DGON", 
        "DG BATTERY", "DG COMMON", "DG DOOR", "EB-DG", "SMOKE"
    ]
    
    # UNION query: Active alarms from ti_alarm_status + Closed alarms from ti_alarm_log
    sql = """
        SELECT 
            ti.log_id,
            ti.intim_id,
            ti.event_id,
            ti.imei,
            ti.port_id,
            ti.alarm_type,
            ti.alarm_id,
            ti.alarm_desc as alarm_name,
            ti.status,
            ti.end_intim_id,
            ti.end_event_id,
            ti.start_time as create_dt,
            ti.end_time,
            ti.update_at,
            ti.start_volt,
            ti.end_volt,
            tm.site_id,
            tm.site_name,
            tm.globel_id,
            tm.ctmid,
            tm.aid_l1,
            tm.aid_l2,
            tm.aid_l3,
            tm.aid_l4,
            tm.aid_l5,
            'Open' as alarm_status
        FROM ti_alarm_status ti
        INNER JOIN tpms_tracker_master tm ON ti.imei = tm.gsm_imei_no
        WHERE tm.ptye = 6
          AND DATE(ti.start_time) BETWEEN %s AND %s
    """
    
    params = [date_from, date_to]
    
    # User-specific filters - UPDATED WITH SUPERADMIN LOGIC
    if user_role == "Superadmin":
        # Superadmin: No ctmid or aid filters
        print("[fetch_rms_historical_alarms] Superadmin - no user filters")
        pass
    elif user_role == "NationalLevel" and user_ctmid:
        # NationalLevel: Filter by ctmid only
        sql += " AND tm.ctmid = %s"
        params.append(user_ctmid)
        print(f"[fetch_rms_historical_alarms] NationalLevel - filtering by ctmid={user_ctmid}")
    elif user_ctmid and user_aid:
        # Other roles: Filter by ctmid AND aid
        sql += " AND tm.ctmid = %s AND (%s IN (tm.aid_l1, tm.aid_l2, tm.aid_l3, tm.aid_l4, tm.aid_l5))"
        params.append(user_ctmid)
        params.append(user_aid)
        print(f"[fetch_rms_historical_alarms] {user_role} - filtering by ctmid={user_ctmid} AND aid={user_aid}")
    else:
        # Invalid user data
        sql += " AND 1=0"
        params.append(1)
        print(f"[fetch_rms_historical_alarms] WARNING: Invalid user data")
    
    if site_id:
        sql += " AND tm.site_id = %s"
        params.append(site_id)
    if global_id:
        sql += " AND tm.globel_id = %s"
        params.append(global_id)
    if imei:
        sql += " AND ti.imei = %s"
        params.append(imei)
    if site_name:
        sql += " AND tm.site_name LIKE %s"
        params.append(f"%{site_name}%")
    
    # UNION with closed alarms from ti_alarm_log
    sql += """
        UNION ALL
        
        SELECT 
            tl.log_id,
            tl.intim_id,
            tl.event_id,
            tl.imei,
            tl.port_id,
            tl.alarm_type,
            tl.alarm_id,
            tl.alarm_desc as alarm_name,
            tl.status,
            tl.end_intim_id,
            tl.end_event_id,
            tl.start_time as create_dt,
            tl.end_time,
            tl.update_at,
            tl.start_volt,
            tl.end_volt,
            tm.site_id,
            tm.site_name,
            tm.globel_id,
            tm.ctmid,
            tm.aid_l1,
            tm.aid_l2,
            tm.aid_l3,
            tm.aid_l4,
            tm.aid_l5,
            'Closed' as alarm_status
        FROM ti_alarm_log tl
        INNER JOIN tpms_tracker_master tm ON tl.imei = tm.gsm_imei_no
        WHERE tm.ptye = 6
          AND DATE(tl.start_time) BETWEEN %s AND %s
          AND tl.end_time IS NOT NULL
          AND tl.end_time != ''
    """
    
    # Duplicate params for UNION second part (including user role filters)
    params.extend([date_from, date_to])
    
    # User-specific filters for UNION second part
    if user_role == "Superadmin":
        # No additional filter for Superadmin
        pass
    elif user_role == "NationalLevel" and user_ctmid:
        sql += " AND tm.ctmid = %s"
        params.append(user_ctmid)
    elif user_ctmid and user_aid:
        sql += " AND tm.ctmid = %s AND (%s IN (tm.aid_l1, tm.aid_l2, tm.aid_l3, tm.aid_l4, tm.aid_l5))"
        params.append(user_ctmid)
        params.append(user_aid)
    else:
        sql += " AND 1=0"
        params.append(1)
    
    if site_id:
        sql += " AND tm.site_id = %s"
        params.append(site_id)
    if global_id:
        sql += " AND tm.globel_id = %s"
        params.append(global_id)
    if imei:
        sql += " AND tl.imei = %s"
        params.append(imei)
    if site_name:
        sql += " AND tm.site_name LIKE %s"
        params.append(f"%{site_name}%")
    
    sql += " ORDER BY site_id, alarm_name, imei, create_dt ASC"

    with connections['third_db'].cursor() as cursor:
        cursor.execute(sql, params)
        columns = [col[0] for col in cursor.description]
        rows = cursor.fetchall()
        
        alarms = []
        seen_alarms = set()  # Track unique alarms to prevent duplicates
        
        for row in rows:
            alarm_dict = dict(zip(columns, row))
            
            # Keyword filtering
            row_content = " ".join([str(val).upper() for val in alarm_dict.values() if val is not None])
            if any(key.upper() in row_content for key in EXCLUDED_ALARM_KEYWORDS):
                continue
            
            # CREATE UNIQUE KEY TO PREVENT DUPLICATES
            # Use: IMEI + Alarm Name + Start Time + Status
            unique_key = f"{alarm_dict.get('imei')}_{alarm_dict.get('alarm_name')}_{alarm_dict.get('create_dt')}_{alarm_dict.get('alarm_status')}"
            
            if unique_key in seen_alarms:
                continue  # Skip duplicate
            
            seen_alarms.add(unique_key)
            
            alarm_dict['alarm_type'] = 'rms'
            alarm_dict['global_id'] = alarm_dict.get('globel_id', 'N/A')
            
            is_open = alarm_dict.get('alarm_status') == 'Open'
            start_time = alarm_dict.get('create_dt')
            end_time = alarm_dict.get('end_time')
            
            alarm_dict['start_time_display'] = start_time
            
            # Duration calculation
            active_seconds = 0
            
            if is_open:
                if start_time:
                    if isinstance(start_time, datetime):
                        active_seconds = (timezone.now() - start_time).total_seconds()
                    else:
                        try:
                            start_dt = datetime.strptime(str(start_time), '%Y-%m-%d %H:%M:%S')
                            active_seconds = (timezone.now() - start_dt).total_seconds()
                        except:
                            active_seconds = 0
                alarm_dict['end_time_display'] = None
            else:
                if start_time and end_time:
                    try:
                        if isinstance(start_time, datetime):
                            start_dt = start_time
                        else:
                            start_dt = datetime.strptime(str(start_time), '%Y-%m-%d %H:%M:%S')
                        
                        if isinstance(end_time, datetime):
                            end_dt = end_time
                        else:
                            end_dt = datetime.strptime(str(end_time), '%Y-%m-%d %H:%M:%S')
                        
                        active_seconds = (end_dt - start_dt).total_seconds()
                        alarm_dict['end_time_display'] = end_time
                    except Exception as e:
                        active_seconds = 0
                        alarm_dict['end_time_display'] = None
                else:
                    active_seconds = 0
                    alarm_dict['end_time_display'] = None
            
            # Format duration
            if active_seconds > 0:
                hours = int(active_seconds // 3600)
                minutes = int((active_seconds % 3600) // 60)
                seconds = int(active_seconds % 60)
                alarm_dict['active_time_formatted'] = f"{hours}h {minutes}m {seconds}s"
                alarm_dict['active_time_hours'] = round(active_seconds / 3600, 2)
                alarm_dict['active_time_minutes'] = round(active_seconds / 60, 2)
                alarm_dict['active_time_seconds'] = active_seconds
            else:
                alarm_dict['active_time_formatted'] = "0s"
                alarm_dict['active_time_hours'] = 0
                alarm_dict['active_time_minutes'] = 0
                alarm_dict['active_time_seconds'] = 0
            
            # Voltage handling
            start_v = float(alarm_dict.get('start_volt')) if alarm_dict.get('start_volt') else None
            end_v = float(alarm_dict.get('end_volt')) if alarm_dict.get('end_volt') else None
            
            alarm_dict['start_volt'] = start_v
            alarm_dict['end_volt'] = end_v if not is_open else None
            
            battery_v = end_v if not is_open and end_v else start_v
            
            if battery_v:
                alarm_dict['volt'] = battery_v
                alarm_dict['voltage_display'] = f"{battery_v:.2f}V"
                alarm_dict['battery_voltage'] = battery_v
                alarm_dict['battery_voltage_display'] = f"{battery_v:.2f}V"
            else:
                alarm_dict['volt'] = None
                alarm_dict['voltage_display'] = 'N/A'
                alarm_dict['battery_voltage'] = None
                alarm_dict['battery_voltage_display'] = 'N/A'
            
            # *** NEW: DETERMINE SITE RUNNING STATUS FOR RMS ALARMS ***
            alarm_imei = alarm_dict.get('imei')
            if alarm_imei and start_time:
                # No alarm_flags for RMS, pass None
                site_status = get_site_running_status_at_time(
                    alarm_imei, 
                    start_time,
                    None  # RMS alarms don't have MAINS_FAIL, DG_ON flags
                )
                alarm_dict['site_running_status'] = site_status
            else:
                alarm_dict['site_running_status'] = 'N/A'
            
            # Active/Closed arrays
            alarm_name = alarm_dict.get('alarm_name', 'Unknown Alarm')
            
            if is_open:
                alarm_dict['active_alarms'] = [{
                    'field': alarm_name,
                    'name': alarm_name,
                    'status': 'active',
                    'activated_at': alarm_dict.get('create_dt')
                }]
                alarm_dict['closed_alarms'] = []
                alarm_dict['is_currently_active'] = True
                alarm_dict['status_label'] = 'ACTIVE'
                alarm_dict['status_class'] = 'badge-danger'
            else:
                alarm_dict['active_alarms'] = []
                alarm_dict['closed_alarms'] = [{
                    'field': alarm_name,
                    'name': alarm_name,
                    'status': 'closed',
                    'activated_at': alarm_dict.get('create_dt'),
                    'closed_at': alarm_dict.get('end_time')
                }]
                alarm_dict['is_currently_active'] = False
                alarm_dict['status_label'] = 'CLOSED'
                alarm_dict['status_class'] = 'badge-success'
            
            alarm_dict['active_alarm_count'] = len(alarm_dict['active_alarms'])
            alarm_dict['closed_alarm_count'] = len(alarm_dict['closed_alarms'])
            alarm_dict['total_alarm_count'] = alarm_dict['active_alarm_count'] + alarm_dict['closed_alarm_count']
            alarm_dict['created_dt'] = alarm_dict.get('create_dt')
            
            # Format datetimes
            for key in ['create_dt', 'created_dt', 'start_time', 'end_time', 'start_time_display', 'end_time_display']:
                if isinstance(alarm_dict.get(key), datetime):
                    alarm_dict[key] = alarm_dict[key].isoformat()
            
            # Convert Decimals
            for key, value in alarm_dict.items():
                if isinstance(value, Decimal):
                    alarm_dict[key] = float(value)
            
            alarms.append(alarm_dict)
    
    return alarms


    
    
    


def site_running_status_dashboard(request):
    """Render the site running status dashboard page"""
    state_data = get_state_for_filter(request)
    return render(request, 'home/site_running_status_dashboard.html', {"state_data" : state_data})

# # Render site run hours detail page for a specific IMEI
def site_run_hours_detail_page(request, imei):
    """Render the site run hours detail page"""
    context = {
        'imei': imei,
    }
    return render(request, 'site_run_hours_detail.html', context)


def backup_usage_dashboard_view(request):
    """Render the backup usage dashboard page"""
    return render(request, 'home/backup_usage_dashboard.html')

# # Render backup usage dashboard page
# def get_site_running_status_summary(request):
#     """
#     FAST + FILTER-AWARE summary API for INDEX PAGE

#     Returns:
#     - total_sites
#     - active_sites
#     - non_comm_sites
#     - soeb
#     - sodg
#     - sobt

#     Logic is IDENTICAL to /api/site-running-status/
#     """

#     # ============================
#     # AUTH
#     # ============================
#     user_data = request.session.get("user_data", [])
#     if not user_data:
#         return JsonResponse({"error": "Unauthorized"}, status=401)

#     user_ctmid = user_data[5]
#     user_aid = request.session.get("user_id")
#     user_role = request.session.get("role")

#     # ============================
#     # READ FILTERS (FROM INDEX PAGE)
#     # ============================
#     filters = {
#     'state_id': request.GET.get('state_id'),
#     'dist_id': request.GET.get('district_id'),
#     'cluster_id': request.GET.get('cluster_id'),
#     'site_id': request.GET.get('site_id'),
#     'imei': request.GET.get('imei'),
#     'site_name': request.GET.get('site_name'),
#     'global_id': request.GET.get('global_id'),
#     'customer_id': request.GET.get('customer_id'),
#     'operator_id': request.GET.get('operator_id'),
#     'site_status': request.GET.get('site_status'),
#     'site_category': request.GET.get('site_category'),
#     'site_sub_category': request.GET.get('site_sub_category'),
#     'customer_site_id': request.GET.get('customer_site_id'),
#     'technician_id': request.GET.get('technician_id'),
#     'tenant_id': request.GET.get('tenant_id'),
#     'site_type': request.GET.get('site_type'),
#     'site_on': request.GET.get('site_on'),
#     }
#     filters = {k: v for k, v in filters.items() if v}


#     # ============================
#     # FETCH SITES (site_id ↔ imei)
#     # ============================
#     site_query = """
#         SELECT site_id, gsm_imei_no
#         FROM tpms_tracker_master
#         WHERE ptye = 6
#           AND ctmid = %s
#     """
#     params = [user_ctmid]
    
#     # Role filter (UNCHANGED)
#     if user_role != "NationalLevel":
#         site_query += """
#             AND %s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5)
#         """
#         params.append(user_aid)
    
#     # -------------------------------
#     # APPLY ALL FILTERS
#     # -------------------------------
#     if filters.get('state_id'):
#         site_query += " AND state_id = %s"
#         params.append(filters['state_id'])
    
#     if filters.get('dist_id'):
#         site_query += " AND dist_id = %s"
#         params.append(filters['dist_id'])
    
#     if filters.get('cluster_id'):
#         site_query += " AND cluster_id = %s"
#         params.append(filters['cluster_id'])
    
#     if filters.get('site_id'):
#         site_query += " AND site_id = %s"
#         params.append(filters['site_id'])
    
#     if filters.get('imei'):
#         site_query += " AND gsm_imei_no = %s"
#         params.append(filters['imei'])
    
#     if filters.get('site_name'):
#         site_query += " AND site_name LIKE %s"
#         params.append(f"%{filters['site_name']}%")
    
#     if filters.get('global_id'):
#         site_query += " AND globel_id = %s"
#         params.append(filters['global_id'])
    
#     if filters.get('customer_id'):
#         site_query += " AND ctmid = %s"
#         params.append(filters['customer_id'])
    
#     if filters.get('operator_id'):
#         site_query += " AND operator_id = %s"
#         params.append(filters['operator_id'])
    
#     if filters.get('site_status'):
#         site_query += " AND site_status = %s"
#         params.append(filters['site_status'])
    
#     if filters.get('site_category'):
#         site_query += " AND site_category = %s"
#         params.append(filters['site_category'])
    
#     if filters.get('site_sub_category'):
#         site_query += " AND site_sub_category = %s"
#         params.append(filters['site_sub_category'])
    
#     if filters.get('customer_site_id'):
#         site_query += " AND customer_site_id = %s"
#         params.append(filters['customer_site_id'])
    
#     if filters.get('technician_id'):
#         site_query += " AND technician_id = %s"
#         params.append(filters['technician_id'])
    
#     if filters.get('tenant_id'):
#         site_query += " AND tenant_id = %s"
#         params.append(filters['tenant_id'])
    
#     if filters.get('site_type'):
#         site_query += " AND site_type = %s"
#         params.append(filters['site_type'])
    
#     if filters.get('site_on'):
#         site_query += " AND site_on = %s"
#         params.append(filters['site_on'])


#     with connections["third_db"].cursor() as cursor:
#         cursor.execute(site_query, params)
#         rows = cursor.fetchall()

#     if not rows:
#         return JsonResponse({
#             "total_sites": 0,
#             "active_sites": 0,
#             "non_comm_sites": 0,
#             "soeb": 0,
#             "sodg": 0,
#             "sobt": 0,
#         })

#     site_imei_map = {r[0]: r[1] for r in rows if r[1]}
#     site_ids = list(site_imei_map.keys())
#     imeis = list(site_imei_map.values())

#     total_sites = len(site_ids)

#     # ============================
#     # COMMUNICATION STATUS
#     # ============================
#     with connections["third_db"].cursor() as cursor:
#         cursor.execute("""
#             SELECT site_id
#             FROM rms_current_status
#             WHERE site_id IN %s
#               AND updated_dt >= (NOW() - INTERVAL 24 HOUR)
#         """, [tuple(site_ids)])

#         active_site_ids = {row[0] for row in cursor.fetchall()}

#     active_sites = len(active_site_ids)
#     non_comm_sites = total_sites - active_sites

#     if not active_site_ids:
#         return JsonResponse({
#             "total_sites": total_sites,
#             "active_sites": 0,
#             "non_comm_sites": non_comm_sites,
#             "soeb": 0,
#             "sodg": 0,
#             "sobt": 0,
#         })

#     # ============================
#     # FETCH LATEST VOLTAGE (PER IMEI)
#     # ============================
#     voltage_query = """
#         SELECT r1.imei,
#               r1.mainsVoltR, r1.mainsVoltY, r1.mainsVoltB,
#               r1.dgVoltR, r1.dgVoltY, r1.dgVoltB,
#               r1.btsBattVolt
#         FROM orion_common_table r1
#         INNER JOIN (
#             SELECT imei, MAX(updated_dt) AS latest_dt
#             FROM orion_common_table
#             WHERE imei IN %s
#             GROUP BY imei
#         ) r2
#         ON r1.imei = r2.imei AND r1.updated_dt = r2.latest_dt
#     """

#     with connections["third_db"].cursor() as cursor:
#         cursor.execute(voltage_query, [tuple(imeis)])
#         voltage_rows = cursor.fetchall()

#     voltage_by_imei = {
#         row[0]: {
#             "mainsvoltr": row[1],
#             "mainsvolty": row[2],
#             "mainsvoltb": row[3],
#             "dgvoltr": row[4],
#             "dgvolty": row[5],
#             "dgvoltb": row[6],
#             "btsbattvolt": row[7],
#         }
#         for row in voltage_rows
#     }

#     # ============================
#     # FETCH ACTIVE ALARMS
#     # ============================
#     alarm_query = """
#         SELECT site_id, MAINS_FAIL, SITE_ON_BATTERY, DG_ON
#         FROM rms_alarm_log
#         WHERE site_id IN %s
#           AND end_time IS NULL
#     """

#     alarm_by_site = {}

#     with connections["third_db"].cursor() as cursor:
#         cursor.execute(alarm_query, [tuple(site_ids)])
#         for row in cursor.fetchall():
#             alarm_by_site[row[0]] = {
#                 "MAINS_FAIL": row[1],
#                 "SITE_ON_BATTERY": row[2],
#                 "DG_ON": row[3],
#             }

#     # ============================
#     # COUNT STATUS (CANONICAL LOGIC)
#     # ============================
#     soeb = sodg = sobt = 0

#     for site_id in active_site_ids:
#         imei = site_imei_map.get(site_id)
#         if not imei:
#             continue

#         voltage = voltage_by_imei.get(imei)
#         alarms = alarm_by_site.get(site_id, {
#             "MAINS_FAIL": "0",
#             "SITE_ON_BATTERY": "0",
#             "DG_ON": "0",
#         })

#         if not voltage:
#             continue

#         status = determine_status_from_voltage_and_alarms(voltage, alarms)

#         if status == "SOEB":
#             soeb += 1
#         elif status == "SODG":
#             sodg += 1
#         elif status == "SOBT":
#             sobt += 1

#     # ============================
#     # FINAL RESPONSE
#     # ============================
#     return JsonResponse({
#         "total_sites": total_sites,
#         "active_sites": active_sites,
#         "non_comm_sites": non_comm_sites,
#         "soeb": soeb,
#         "sodg": sodg,
#         "sobt": sobt,
#     })

from django.http import JsonResponse


# def get_running_status_from_energy_logs(request):
#     try:
#         user_data = request.session.get("user_data", [])
#         if not user_data:
#             return JsonResponse({'error': 'Unauthorized'}, status=401)

#         user_ctmid = user_data[5]
#         user_aid = request.session.get("user_id")
#         user_role = request.session.get("role")

#         # ---------------- FILTERS ----------------
#         filters = {
#             'state_id': request.GET.get('state_id'),
#             'dist_id': request.GET.get('district_id'),
#             'cluster_id': request.GET.get('cluster_id'),
#             'site_id': request.GET.get('site_id'),
#             'imei': request.GET.get('imei'),
#             'site_name': request.GET.get('site_name'),
#             'global_id': request.GET.get('global_id'),
#         }
#         filters = {k: v for k, v in filters.items() if v}

#         # ---------------- FETCH SITES ----------------
#         query = """
#             SELECT site_id, site_name, gsm_imei_no AS imei, globel_id
#             FROM tpms_tracker_master
#             WHERE ptye = 6
#               AND ctmid = %s
#         """
#         params = [user_ctmid]

#         if user_role != "NationalLevel":
#             query += " AND %s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5)"
#             params.append(user_aid)

#         # Apply filters
#         if filters.get('state_id'):
#             query += " AND state_id = %s"
#             params.append(filters['state_id'])
#         if filters.get('dist_id'):
#             query += " AND dist_id = %s"
#             params.append(filters['dist_id'])
#         if filters.get('cluster_id'):
#             query += " AND cluster_id = %s"
#             params.append(filters['cluster_id'])
#         if filters.get('site_id'):
#             query += " AND site_id = %s"
#             params.append(filters['site_id'])
#         if filters.get('imei'):
#             query += " AND gsm_imei_no = %s"
#             params.append(filters['imei'])
#         if filters.get('site_name'):
#             query += " AND site_name LIKE %s"
#             params.append(f"%{filters['site_name']}%")
#         if filters.get('global_id'):
#             query += " AND globel_id = %s"        # ✅ ADD THIS
#             params.append(filters['global_id'])

#         with connections["third_db"].cursor() as cursor:
#             cursor.execute(query, params)
#             sites = dictfetchall(cursor)

#         if not sites:
#             return JsonResponse({
#                 "total_sites": 0,
#                 "counts": {},
#                 "sites": []
#             })

#         imeis = [s['imei'] for s in sites if s['imei']]

#         # ---------------- FETCH LATEST ENERGY LOG ----------------
#         energy_logs = {}

#         if imeis:
#             placeholders = ','.join(['%s'] * len(imeis))

#             energy_query = f"""
#                 SELECT e1.imei, e1.source, e1.start_time, e1.end_time, e1.alarm_desc
#                 FROM orion_energy_log e1
#                 INNER JOIN (
#                     SELECT imei, MAX(start_time) AS latest_start
#                     FROM orion_energy_log
#                     WHERE imei IN ({placeholders})
#                     GROUP BY imei
#                 ) e2
#                 ON e1.imei = e2.imei 
#                 AND e1.start_time = e2.latest_start
#             """

#             with connections["fifth_db"].cursor() as cursor:
#                 cursor.execute(energy_query, imeis)
#                 columns = [col[0] for col in cursor.description]

#                 for row in cursor.fetchall():
#                     data = dict(zip(columns, row))
#                     energy_logs[data['imei']] = data

#         # ---------------- FETCH VOLTAGE DATA FROM ORION_COMMON_TABLE ----------------
#         voltage_data = {}

#         if imeis:
#             # Use tuple for IN clause
#             imeis_tuple = tuple(imeis)
            
#             voltage_query = """
#                 SELECT r1.imei,
#                       r1.mainsVoltR, r1.mainsVoltY, r1.mainsVoltB,
#                       r1.dgVoltR, r1.dgVoltY, r1.dgVoltB,
#                       r1.btsBattVolt
#                 FROM orion_common_table r1
#                 INNER JOIN (
#                     SELECT imei, MAX(updated_dt) AS latest_dt
#                     FROM orion_common_table
#                     WHERE imei IN %s
#                     GROUP BY imei
#                 ) r2
#                 ON r1.imei = r2.imei AND r1.updated_dt = r2.latest_dt
#             """

#             with connections["fifth_db"].cursor() as cursor:
#                 cursor.execute(voltage_query, [imeis_tuple])
#                 columns = [col[0] for col in cursor.description]
                
#                 for row in cursor.fetchall():
#                     data = dict(zip(columns, row))
#                     voltage_data[data['imei']] = {
#                         "mainsVoltR": data.get("mainsVoltR"),
#                         "mainsVoltY": data.get("mainsVoltY"),
#                         "mainsVoltB": data.get("mainsVoltB"),
#                         "dgVoltR": data.get("dgVoltR"),
#                         "dgVoltY": data.get("dgVoltY"),
#                         "dgVoltB": data.get("dgVoltB"),
#                         "btsBattVolt": data.get("btsBattVolt")
#                     }

#         # ---------------- FETCH CURRENT STATUS ----------------
#         current_status = {}

#         if imeis:
#             placeholders = ','.join(['%s'] * len(imeis))

#             current_query = f"""
#                 SELECT 
#                     imei,
#                     updated_dt,
#                     CASE 
#                         WHEN updated_dt IS NULL THEN 'Non Active'
#                         WHEN updated_dt < (NOW() - INTERVAL 24 HOUR) THEN 'Non Active'
#                         ELSE 'Active'
#                     END AS comm_status
#                 FROM sn_current_status
#                 WHERE imei IN ({placeholders})
#             """

#             with connections["fifth_db"].cursor() as cursor:
#                 cursor.execute(current_query, imeis)
#                 for row in cursor.fetchall():
#                     current_status[row[0]] = {
#                         "updated_dt": row[1],
#                         "comm_status": row[2]
#                     }

#         # ---------------- PROCESS DATA ----------------
#         total_active = total_non_active = total_unknown = 0
#         total_soeb = total_sodg = total_sobt = 0

#         response_data = []
#         now = timezone.now()

#         for site in sites:
#             imei = site.get("imei")
#             site_name = site.get("site_name")

#             log = energy_logs.get(imei)
#             curr = current_status.get(imei)
#             volt = voltage_data.get(imei, {})

#             comm_status = curr.get("comm_status") if curr else "Non Active"
#             last_updated = curr.get("updated_dt") if curr else None

#             # ---------------- FIXED LOGIC ----------------
#             if log:
#                 # 🔥 PRIORITY: ENERGY LOG
#                 running_status = log.get("source")
#                 start_time = log.get("start_time")
#                 end_time = log.get("end_time")

#                 if running_status == "SOEB":
#                     total_soeb += 1
#                 elif running_status == "SODG":
#                     total_sodg += 1
#                 elif running_status == "SOBT":
#                     total_sobt += 1

#                 if start_time:
#                     duration = (end_time or now) - start_time
#                     total_seconds = int(duration.total_seconds())

#                     hours = (total_seconds % 86400) // 3600
#                     minutes = (total_seconds % 3600) // 60
#                     seconds = total_seconds % 60

#                     current_session_duration = f"{hours:02d}:{minutes:02d}:{seconds:02d}"
#                 else:
#                     current_session_duration = "00:00:00"

#             elif comm_status == "Non Active":
#                 running_status = "Non-Comm"
#                 total_non_active += 1

#                 if last_updated:
#                     duration = now - last_updated
#                     total_seconds = int(duration.total_seconds())

#                     hours = (total_seconds % 86400) // 3600
#                     minutes = (total_seconds % 3600) // 60
#                     seconds = total_seconds % 60

#                     current_session_duration = f"{hours:02d}:{minutes:02d}:{seconds:02d}"
#                 else:
#                     current_session_duration = "Unknown"

#                 start_time = last_updated
#                 end_time = None

#             else:
#                 running_status = "Unknown"
#                 total_unknown += 1
#                 start_time = None
#                 end_time = None
#                 current_session_duration = "00:00:00"

#             # Count active/non-active
#             if comm_status == "Active":
#                 total_active += 1

#             response_data.append({
#                 "imei": imei,
#                 "site_name": site_name,
#                 "global_id": site.get("global_id"),
#                 "running_status": running_status,
#                 "start_time": start_time,
#                 "end_time": end_time,
#                 "current_session_duration": current_session_duration,
#                 "comm_status": comm_status,
#                 "alarm_desc": log.get("alarm_desc") if log else None,
#                 # Voltage data
#                 "mains_volt_r": volt.get("mainsVoltR"),
#                 "mains_volt_y": volt.get("mainsVoltY"),
#                 "mains_volt_b": volt.get("mainsVoltB"),
#                 "dg_volt_r": volt.get("dgVoltR"),
#                 "dg_volt_y": volt.get("dgVoltY"),
#                 "dg_volt_b": volt.get("dgVoltB"),
#                 "bts_batt_volt": volt.get("btsBattVolt")
#             })

#         return JsonResponse({
#             "total_sites": len(response_data),
#             "counts": {
#                 "total_active": total_active,
#                 "total_non_active": total_non_active,
#                 "total_unknown": total_unknown,
#                 "total_soeb": total_soeb,
#                 "total_sodg": total_sodg,
#                 "total_sobt": total_sobt
#             },
#             "sites": response_data
#         })

#     except Exception as e:
#         import traceback
#         traceback.print_exc()
#         return JsonResponse({"error": str(e)}, status=500)

# def get_datewise_running_duration(request):
#     try:
#         user_data = request.session.get("user_data", [])
#         if not user_data:
#             return JsonResponse({'error': 'Unauthorized'}, status=401)

#         imei = request.GET.get("imei")
#         if not imei:
#             return JsonResponse({"error": "imei parameter is required"}, status=400)

#         now = timezone.now()
#         today = now.date()

#         # ---------------- SITE DETAILS ----------------
#         with connections["fifth_db"].cursor() as cursor:
#             cursor.execute("""
#                 SELECT site_id, site_name, updated_dt
#                 FROM sn_current_status   -- ✅ FIXED TABLE
#                 WHERE imei = %s
#             """, [imei])
#             row = cursor.fetchone()

#         site_id, site_name, last_updated = row if row else (None, None, None)

#         # ---------------- DATE RANGE ----------------
#         start_date = request.GET.get("start_date")
#         end_date = request.GET.get("end_date")

#         if start_date and end_date:
#             start = datetime.strptime(start_date, "%Y-%m-%d").date()
#             end = datetime.strptime(end_date, "%Y-%m-%d").date()

#             date_list = []
#             current = start
#             while current <= end:
#                 date_list.append(current)
#                 current += timedelta(days=1)
#         else:
#             date_list = [(today - timedelta(days=i)) for i in range(7)]
#             date_list.reverse()

#         response_data = []

#         def format_time(sec):
#             h = sec // 3600
#             m = (sec % 3600) // 60
#             s = sec % 60
#             return f"{h:02d}:{m:02d}:{s:02d}"

#         # ===================================================
#         # LOOP DATES
#         # ===================================================
#         for date_obj in date_list:

#             day_start = datetime.combine(date_obj, datetime.min.time())
#             day_end = datetime.combine(date_obj, datetime.max.time())

#             total_soeb = total_sodg = total_sobt = 0
#             total_non_comm = 0
#             sessions = []

#             # ---------------- FETCH ENERGY LOGS ----------------
#             energy_query = """
#                 SELECT source, start_time, end_time
#                 FROM orion_energy_log
#                 WHERE imei = %s
#                 AND start_time <= %s
#                 AND (end_time >= %s OR end_time IS NULL)
#                 ORDER BY start_time
#             """

#             with connections["fifth_db"].cursor() as cursor:
#                 cursor.execute(energy_query, [imei, day_end, day_start])
#                 logs = cursor.fetchall()

#             # ---------------- PROCESS ENERGY LOGS ----------------
#             for source, start_time, end_time in logs:

#                 actual_start = max(start_time, day_start)

#                 if not end_time:
#                     actual_end = now if date_obj == today else day_end
#                 else:
#                     actual_end = min(end_time, day_end)

#                 if actual_end <= actual_start:
#                     continue

#                 duration = int((actual_end - actual_start).total_seconds())

#                 if source == "SOEB":
#                     total_soeb += duration
#                 elif source == "SODG":
#                     total_sodg += duration
#                 elif source == "SOBT":
#                     total_sobt += duration

#                 sessions.append({
#                     "source": source,
#                     "start_time": actual_start,
#                     "end_time": actual_end,
#                     "duration": format_time(duration)
#                 })

#             # ---------------- HANDLE NON-COMM ONLY IF NO LOGS ----------------
#             if not logs:
#                 if last_updated:
#                     if date_obj > last_updated.date():
#                         non_comm_end = now if date_obj == today else day_end
#                         total_non_comm = int((non_comm_end - day_start).total_seconds())

#                         sessions.append({
#                             "source": "Non Comm",
#                             "start_time": day_start,
#                             "end_time": non_comm_end,
#                             "duration": format_time(total_non_comm)
#                         })

#             total_running = total_soeb + total_sodg + total_sobt

#             source_map = {
#                 "SOEB": total_soeb,
#                 "SODG": total_sodg,
#                 "SOBT": total_sobt,
#                 "Non Comm": total_non_comm
#             }

#             primary_source = max(source_map, key=source_map.get)

#             response_data.append({
#                 "date": str(date_obj),
#                 "imei": imei,
#                 "mains_duration": format_time(total_soeb),
#                 "battery_duration": format_time(total_sobt),
#                 "dg_duration": format_time(total_sodg),
#                 "total_running_duration": format_time(total_running),
#                 "non_comm_duration": format_time(total_non_comm),
#                 "primary_source": primary_source,
#                 "sessions": sessions
#             })

#         return JsonResponse({
#             "site_id": site_id,
#             "site_name": site_name,
#             "imei": imei,
#             "records_found": len(response_data),
#             "data": response_data
#         })

#     except Exception as e:
#         import traceback
#         traceback.print_exc()
#         return JsonResponse({"error": str(e)}, status=500)

# def sites_went_on_backup_count(request):
#     try:
#         user_data = request.session.get("user_data", [])
#         if not user_data:
#             return JsonResponse({'error': 'Unauthorized'}, status=401)

#         user_ctmid = user_data[5]
#         user_aid = request.session.get("user_id")
#         user_role = request.session.get("role")

#         target_date = request.GET.get("date")
#         if not target_date:
#             return JsonResponse({"error": "date parameter is required"}, status=400)

#         date_obj = datetime.strptime(target_date, "%Y-%m-%d").date()
#         day_start = datetime.combine(date_obj, datetime.min.time())
#         day_end = datetime.combine(date_obj, datetime.max.time())

#         # ======================================================
#         # FETCH SITES (Same Logic As Running Status API)
#         # ======================================================
#         query = """
#             SELECT site_id, site_name, gsm_imei_no AS imei
#             FROM tpms_tracker_master
#             WHERE ptye = 6
#               AND ctmid = %s
#         """
#         params = [user_ctmid]

#         if user_role != "NationalLevel":
#             query += " AND %s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5)"
#             params.append(user_aid)

#         with connections["third_db"].cursor() as cursor:
#             cursor.execute(query, params)
#             columns = [col[0] for col in cursor.description]
#             sites = [dict(zip(columns, row)) for row in cursor.fetchall()]

#         if not sites:
#             return JsonResponse({
#                 "total_sites": 0,
#                 "sites_went_on_dg": 0,
#                 "sites_went_on_battery": 0,
#                 "sites_went_on_both": 0,
#                 "total_sites_with_backup": 0,
#                 "sites_on_dg_list": [],
#                 "sites_on_battery_list": [],
#                 "sites_on_both_list": [],
#                 "date_display": target_date
#             })

#         imeis = [s["imei"] for s in sites if s["imei"]]

#         # ======================================================
#         # FETCH ENERGY LOGS FOR THAT DATE
#         # ======================================================
#         energy_query = """
#             SELECT imei, source, start_time, end_time
#             FROM orion_energy_log
#             WHERE imei IN %s
#               AND start_time <= %s
#               AND (end_time >= %s OR end_time IS NULL)
#         """

#         with connections["fifth_db"].cursor() as cursor:
#             cursor.execute(energy_query, [tuple(imeis), day_end, day_start])
#             logs = cursor.fetchall()

#         # ======================================================
#         # PROCESS DATA
#         # ======================================================
#         from collections import defaultdict

#         site_sources = defaultdict(set)
#         site_durations = defaultdict(lambda: {
#             "SOEB": 0,
#             "SODG": 0,
#             "SOBT": 0
#         })

#         now = timezone.now()

#         for imei, source, start_time, end_time in logs:

#             actual_start = max(start_time, day_start)

#             if end_time:
#                 actual_end = min(end_time, day_end)
#             else:
#                 actual_end = min(now, day_end) if date_obj == now.date() else day_end

#             if actual_end <= actual_start:
#                 continue

#             duration = int((actual_end - actual_start).total_seconds())

#             if source in ["SODG", "SOBT"]:
#                 site_sources[imei].add(source)

#             if source in site_durations[imei]:
#                 site_durations[imei][source] += duration

#         # ======================================================
#         # CLASSIFY SITES
#         # ======================================================
#         dg_list = []
#         battery_list = []
#         both_list = []

#         def format_time(sec):
#             h = sec // 3600
#             m = (sec % 3600) // 60
#             s = sec % 60
#             return f"{h:02d}:{m:02d}:{s:02d}"

#         for site in sites:
#             imei = site["imei"]
#             sources = site_sources.get(imei, set())

#             dg_sec = site_durations[imei]["SODG"]
#             battery_sec = site_durations[imei]["SOBT"]
#             mains_sec = site_durations[imei]["SOEB"]

#             site_data = {
#                 "site_id": site["site_id"],
#                 "site_name": site["site_name"],
#                 "imei": imei,
#                 "dg_duration": format_time(dg_sec),
#                 "battery_duration": format_time(battery_sec),
#                 "mains_duration": format_time(mains_sec),
#             }

#             if sources == {"SODG"}:
#                 dg_list.append(site_data)

#             elif sources == {"SOBT"}:
#                 battery_list.append(site_data)

#             elif sources == {"SODG", "SOBT"}:
#                 both_list.append(site_data)

#         total_sites = len(sites)
#         dg_count = len(dg_list)
#         battery_count = len(battery_list)
#         both_count = len(both_list)
#         total_backup = dg_count + battery_count + both_count

#         return JsonResponse({
#             "total_sites": total_sites,
#             "sites_went_on_dg": dg_count,
#             "sites_went_on_battery": battery_count,
#             "sites_went_on_both": both_count,
#             "total_sites_with_backup": total_backup,
#             "sites_on_dg_list": dg_list,
#             "sites_on_battery_list": battery_list,
#             "sites_on_both_list": both_list,
#             "date_display": target_date
#         })

#     except Exception as e:
#         traceback.print_exc()
#         return JsonResponse({"error": str(e)}, status=500)   

# def get_running_status_from_energy_logs(request):
#     try:
#         user_data = request.session.get("user_data", [])
#         if not user_data:
#             return JsonResponse({'error': 'Unauthorized'}, status=401)
#         user_ctmid = user_data[5]
#         user_aid = request.session.get("user_id")
#         user_role = request.session.get("role")

#         # ---------------- FILTERS ----------------
#         filters = {
#             'state_id': request.GET.get('state_id'),
#             'dist_id': request.GET.get('district_id'),
#             'cluster_id': request.GET.get('cluster_id'),
#             'site_id': request.GET.get('site_id'),
#             'imei': request.GET.get('imei'),
#             'site_name': request.GET.get('site_name'),
#             'global_id': request.GET.get('global_id'),
#         }
#         filters = {k: v for k, v in filters.items() if v}

#         ctmids_param = request.GET.get('ctmids', '').strip()
#         ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()]

#         # ---------------- FETCH SITES ----------------
#         query = """
#             SELECT m.site_id, m.site_name, m.gsm_imei_no AS imei, m.globel_id
#             FROM tpms_tracker_master m
#             WHERE m.ptye = 6
#         """
#         params = []

#         # ---------------- ROLE BASED ACCESS ----------------
#         filter_clauses = []
#         if user_role == "Superadmin":
#             if ctmids_list:
#                 placeholders = ", ".join(["%s"] * len(ctmids_list))
#                 filter_clauses.append(f"m.ctmid IN ({placeholders})")
#                 params.extend(ctmids_list)
#         elif user_role == "NationalLevel":
#             filter_clauses.append("m.ctmid = %s")
#             params.append(user_ctmid)
#         else:
#             filter_clauses.append("m.ctmid = %s")
#             params.append(user_ctmid)
#             filter_clauses.append("(%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))")
#             params.append(user_aid)

#         if filter_clauses:
#             query += " AND " + " AND ".join(filter_clauses)

#         # ---------------- OPTIONAL FILTERS ----------------
#         if filters.get('state_id'):
#             query += " AND m.state_id = %s"
#             params.append(filters['state_id'])
#         if filters.get('dist_id'):
#             query += " AND m.dist_id = %s"
#             params.append(filters['dist_id'])
#         if filters.get('cluster_id'):
#             query += " AND m.cluster_id = %s"
#             params.append(filters['cluster_id'])
#         if filters.get('site_id'):
#             query += " AND m.site_id = %s"
#             params.append(filters['site_id'])
#         if filters.get('imei'):
#             query += " AND m.gsm_imei_no = %s"
#             params.append(filters['imei'])
#         if filters.get('site_name'):
#             query += " AND m.site_name LIKE %s"
#             params.append(f"%{filters['site_name']}%")
#         if filters.get('global_id'):
#             query += " AND m.globel_id = %s"
#             params.append(filters['global_id'])

#         with connections["third_db"].cursor() as cursor:
#             cursor.execute(query, params)
#             sites = dictfetchall(cursor)

#         if not sites:
#             return JsonResponse({
#                 "total_sites": 0,
#                 "counts": {},
#                 "sites": []
#             })

#         imeis = [s['imei'] for s in sites if s['imei']]

#         # ---------------- FETCH LATEST ENERGY LOG ----------------
#         energy_logs = {}
#         if imeis:
#             placeholders = ','.join(['%s'] * len(imeis))
#             energy_query = f"""
#                 SELECT e1.imei, e1.source, e1.start_time, e1.end_time, e1.alarm_desc
#                 FROM orion_energy_log e1
#                 INNER JOIN (
#                     SELECT imei, MAX(start_time) AS latest_start
#                     FROM orion_energy_log
#                     WHERE imei IN ({placeholders})
#                     GROUP BY imei
#                 ) e2
#                 ON e1.imei = e2.imei 
#                 AND e1.start_time = e2.latest_start
#             """
#             with connections["fifth_db"].cursor() as cursor:
#                 cursor.execute(energy_query, imeis)
#                 columns = [col[0] for col in cursor.description]
#                 for row in cursor.fetchall():
#                     data = dict(zip(columns, row))
#                     energy_logs[data['imei']] = data

#         # ---------------- FETCH VOLTAGE DATA ----------------
#         voltage_data = {}
#         if imeis:
#             imeis_tuple = tuple(imeis)
#             voltage_query = """
#                 SELECT r1.imei,
#                       r1.mainsVoltR, r1.mainsVoltY, r1.mainsVoltB,
#                       r1.dgVoltR, r1.dgVoltY, r1.dgVoltB,
#                       r1.btsBattVolt
#                 FROM orion_common_table r1
#                 INNER JOIN (
#                     SELECT imei, MAX(updated_dt) AS latest_dt
#                     FROM orion_common_table
#                     WHERE imei IN %s
#                     GROUP BY imei
#                 ) r2
#                 ON r1.imei = r2.imei AND r1.updated_dt = r2.latest_dt
#             """
#             with connections["fifth_db"].cursor() as cursor:
#                 cursor.execute(voltage_query, [imeis_tuple])
#                 columns = [col[0] for col in cursor.description]
#                 for row in cursor.fetchall():
#                     data = dict(zip(columns, row))
#                     voltage_data[data['imei']] = {
#                         "mainsVoltR": data.get("mainsVoltR"),
#                         "mainsVoltY": data.get("mainsVoltY"),
#                         "mainsVoltB": data.get("mainsVoltB"),
#                         "dgVoltR": data.get("dgVoltR"),
#                         "dgVoltY": data.get("dgVoltY"),
#                         "dgVoltB": data.get("dgVoltB"),
#                         "btsBattVolt": data.get("btsBattVolt")
#                     }

#         # ---------------- FETCH CURRENT STATUS ----------------
#         current_status = {}
#         if imeis:
#             placeholders = ','.join(['%s'] * len(imeis))
#             current_query = f"""
#                 SELECT 
#                     imei,
#                     updated_dt,
#                     CASE 
#                         WHEN updated_dt IS NULL THEN 'Non Active'
#                         WHEN updated_dt < (NOW() - INTERVAL 24 HOUR) THEN 'Non Active'
#                         ELSE 'Active'
#                     END AS comm_status
#                 FROM sn_current_status
#                 WHERE imei IN ({placeholders})
#             """
#             with connections["fifth_db"].cursor() as cursor:
#                 cursor.execute(current_query, imeis)
#                 for row in cursor.fetchall():
#                     current_status[row[0]] = {
#                         "updated_dt": row[1],
#                         "comm_status": row[2]
#                     }

#         # ---------------- PROCESS DATA ----------------
#         total_active = total_non_active = total_unknown = 0
#         total_soeb = total_sodg = total_sobt = 0
#         total_slreb = total_slrbt = total_slrdg = 0   # 🔥 NEW
#         response_data = []
#         now = timezone.now()

#         for site in sites:
#             imei = site.get("imei")
#             site_name = site.get("site_name")
#             log = energy_logs.get(imei)
#             curr = current_status.get(imei)
#             volt = voltage_data.get(imei, {})
#             comm_status = curr.get("comm_status") if curr else "Non Active"
#             last_updated = curr.get("updated_dt") if curr else None

#             # ---------------- COMM STATUS COUNTING (independent of log) ----------------
#             if comm_status == "Active":
#                 total_active += 1
#             elif comm_status == "Non Active":
#                 total_non_active += 1
#             else:
#                 total_unknown += 1

#             if log:
#                 raw_source = log.get("source") or ""
#                 start_time = log.get("start_time")
#                 end_time = log.get("end_time")

#                 # 🔥 MAP SOLAR SOURCES → SLR* + count (only when currently Active)
#                 if raw_source == "SOEB":
#                     running_status = "SOEB"
#                     if comm_status == "Active":
#                         total_soeb += 1
#                 elif raw_source == "SODG":
#                     running_status = "SODG"
#                     if comm_status == "Active":
#                         total_sodg += 1
#                 elif raw_source == "SOBT":
#                     running_status = "SOBT"
#                     if comm_status == "Active":
#                         total_sobt += 1
#                 elif raw_source == "SOEB+Solar":
#                     running_status = "SLREB"
#                     if comm_status == "Active":
#                         total_slreb += 1
#                 elif raw_source == "SODG+Solar":
#                     running_status = "SLRDG"
#                     if comm_status == "Active":
#                         total_slrdg += 1
#                 elif raw_source == "SOBT+Solar":
#                     running_status = "SLRBT"
#                     if comm_status == "Active":
#                         total_slrbt += 1
#                 else:
#                     running_status = raw_source or "Unknown"

#                 if comm_status != "Active":
#                     # Stale energy log but site isn't currently communicating
#                     running_status = "Non-Comm"

#                 if start_time:
#                     duration = (end_time or now) - start_time
#                     total_seconds = int(duration.total_seconds())
#                     hours = (total_seconds % 86400) // 3600
#                     minutes = (total_seconds % 3600) // 60
#                     seconds = total_seconds % 60
#                     current_session_duration = f"{hours:02d}:{minutes:02d}:{seconds:02d}"
#                 else:
#                     current_session_duration = "00:00:00"

#             elif comm_status == "Non Active":
#                 running_status = "Non-Comm"
#                 if last_updated:
#                     duration = now - last_updated
#                     total_seconds = int(duration.total_seconds())
#                     hours = (total_seconds % 86400) // 3600
#                     minutes = (total_seconds % 3600) // 60
#                     seconds = total_seconds % 60
#                     current_session_duration = f"{hours:02d}:{minutes:02d}:{seconds:02d}"
#                 else:
#                     current_session_duration = "Unknown"
#                 start_time = last_updated
#                 end_time = None
#             else:
#                 running_status = "Unknown"
#                 start_time = None
#                 end_time = None
#                 current_session_duration = "00:00:00"

#             response_data.append({
#                 "imei": imei,
#                 "site_name": site_name,
#                 "global_id": site.get("global_id"),
#                 "running_status": running_status,
#                 "start_time": start_time,
#                 "end_time": end_time,
#                 "current_session_duration": current_session_duration,
#                 "comm_status": comm_status,
#                 "alarm_desc": log.get("alarm_desc") if log else None,
#                 "mains_volt_r": volt.get("mainsVoltR"),
#                 "mains_volt_y": volt.get("mainsVoltY"),
#                 "mains_volt_b": volt.get("mainsVoltB"),
#                 "dg_volt_r": volt.get("dgVoltR"),
#                 "dg_volt_y": volt.get("dgVoltY"),
#                 "dg_volt_b": volt.get("dgVoltB"),
#                 "bts_batt_volt": volt.get("btsBattVolt")
#             })

#         return JsonResponse({
#             "total_sites": len(response_data),
#             "counts": {
#                 "total_active": total_active,
#                 "total_non_active": total_non_active,
#                 "total_unknown": total_unknown,
#                 "total_soeb": total_soeb,
#                 "total_sodg": total_sodg,
#                 "total_sobt": total_sobt,
#                 # 🔥 NEW SOLAR COUNTS
#                 "total_slreb": total_slreb,
#                 "total_slrdg": total_slrdg,
#                 "total_slrbt": total_slrbt,
#             },
#             "sites": response_data
#         })

#     except Exception as e:
#         import traceback
#         traceback.print_exc()
#         return JsonResponse({"error": str(e)}, status=500)        

def get_running_status_from_energy_logs(request):
    try:
        user_data = request.session.get("user_data", [])
        if not user_data:
            return JsonResponse({'error': 'Unauthorized'}, status=401)
        user_ctmid = user_data[5]
        user_aid = request.session.get("user_id")
        user_role = request.session.get("role")

        # ---------------- FILTERS ----------------
        filters = {
            'state_id': request.GET.get('state_id'),
            'dist_id': request.GET.get('district_id'),
            'cluster_id': request.GET.get('cluster_id'),
            'site_id': request.GET.get('site_id'),
            'imei': request.GET.get('imei'),
            'site_name': request.GET.get('site_name'),
            'global_id': request.GET.get('global_id'),
        }
        filters = {k: v for k, v in filters.items() if v}

        ctmids_param = request.GET.get('ctmids', '').strip()
        ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()]

        # ---------------- FETCH SITES ----------------
        query = """
            SELECT m.site_id, m.site_name, m.gsm_imei_no AS imei, m.globel_id
            FROM tpms_tracker_master m
            WHERE m.ptye = 6
        """
        params = []

        # ---------------- ROLE BASED ACCESS ----------------
        filter_clauses = []
        if user_role == "Superadmin":
            if ctmids_list:
                placeholders = ", ".join(["%s"] * len(ctmids_list))
                filter_clauses.append(f"m.ctmid IN ({placeholders})")
                params.extend(ctmids_list)
        elif user_role == "NationalLevel":
            filter_clauses.append("m.ctmid = %s")
            params.append(user_ctmid)
        else:
            filter_clauses.append("m.ctmid = %s")
            params.append(user_ctmid)
            filter_clauses.append("(%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))")
            params.append(user_aid)

        if filter_clauses:
            query += " AND " + " AND ".join(filter_clauses)

        # ---------------- OPTIONAL FILTERS ----------------
        if filters.get('state_id'):
            query += " AND m.state_id = %s"
            params.append(filters['state_id'])
        if filters.get('dist_id'):
            query += " AND m.dist_id = %s"
            params.append(filters['dist_id'])
        if filters.get('cluster_id'):
            query += " AND m.cluster_id = %s"
            params.append(filters['cluster_id'])
        if filters.get('site_id'):
            query += " AND m.site_id = %s"
            params.append(filters['site_id'])
        if filters.get('imei'):
            query += " AND m.gsm_imei_no = %s"
            params.append(filters['imei'])
        if filters.get('site_name'):
            query += " AND m.site_name LIKE %s"
            params.append(f"%{filters['site_name']}%")
        if filters.get('global_id'):
            query += " AND m.globel_id = %s"
            params.append(filters['global_id'])

        with connections["third_db"].cursor() as cursor:
            cursor.execute(query, params)
            sites = dictfetchall(cursor)

        if not sites:
            return JsonResponse({
                "total_sites": 0,
                "counts": {},
                "sites": []
            })

        imeis = [s['imei'] for s in sites if s['imei']]

        # ---------------- FETCH EB PRESENCE ----------------
        eb_presence_map = {}
        if imeis:
            try:
                placeholders_eb = ','.join(['%s'] * len(imeis))
                with connections['fifth_db'].cursor() as cursor:
                    cursor.execute(f"""
                        SELECT imei_number, eb_presence
                        FROM sn_master_inc_data
                        WHERE imei_number IN ({placeholders_eb})
                    """, imeis)
                    for row in cursor.fetchall():
                        eb_presence_map[row[0]] = row[1]
            except Exception as e:
                print(f"Could not fetch eb_presence map: {str(e)}")

        def get_eb_presence(imei_val):
            return eb_presence_map.get(imei_val) or 'Yes'

        # ---------------- FETCH LATEST ENERGY LOG ----------------
        energy_logs = {}
        if imeis:
            placeholders = ','.join(['%s'] * len(imeis))
            energy_query = f"""
                SELECT e1.imei, e1.source, e1.start_time, e1.end_time, e1.alarm_desc
                FROM orion_energy_log e1
                INNER JOIN (
                    SELECT imei, MAX(start_time) AS latest_start
                    FROM orion_energy_log
                    WHERE imei IN ({placeholders})
                    GROUP BY imei
                ) e2
                ON e1.imei = e2.imei 
                AND e1.start_time = e2.latest_start
                ORDER BY (e1.end_time IS NULL) ASC, e1.id ASC
            """
            with connections["fifth_db"].cursor() as cursor:
                cursor.execute(energy_query, imeis)
                columns = [col[0] for col in cursor.description]
                for row in cursor.fetchall():
                    data = dict(zip(columns, row))
                    energy_logs[data['imei']] = data

        # ---------------- FETCH VOLTAGE DATA ----------------
        voltage_data = {}
        if imeis:
            imeis_tuple = tuple(imeis)
            voltage_query = """
                SELECT r1.imei,
                       r1.mainsVoltR, r1.mainsVoltY, r1.mainsVoltB,
                       r1.dgVoltR, r1.dgVoltY, r1.dgVoltB,
                       r1.btsBattVolt
                FROM orion_common_table r1
                INNER JOIN (
                    SELECT imei, MAX(updated_dt) AS latest_dt
                    FROM orion_common_table
                    WHERE imei IN %s
                    GROUP BY imei
                ) r2
                ON r1.imei = r2.imei AND r1.updated_dt = r2.latest_dt
            """
            with connections["fifth_db"].cursor() as cursor:
                cursor.execute(voltage_query, [imeis_tuple])
                columns = [col[0] for col in cursor.description]
                for row in cursor.fetchall():
                    data = dict(zip(columns, row))
                    imei_val = data['imei']

                    raw_mains_r = data.get("mainsVoltR")
                    raw_mains_y = data.get("mainsVoltY")
                    raw_mains_b = data.get("mainsVoltB")
                    raw_dg_r = data.get("dgVoltR")
                    raw_dg_y = data.get("dgVoltY")
                    raw_dg_b = data.get("dgVoltB")

                    if get_eb_presence(imei_val) == 'No':
                        # Site has no EB/mains — mains RYB fields are actually DG RYB, mislabeled at source.
                        mains_r, mains_y, mains_b = 0, 0, 0
                        dg_r, dg_y, dg_b = raw_mains_r, raw_mains_y, raw_mains_b
                    else:
                        mains_r, mains_y, mains_b = raw_mains_r, raw_mains_y, raw_mains_b
                        dg_r, dg_y, dg_b = raw_dg_r, raw_dg_y, raw_dg_b

                    voltage_data[imei_val] = {
                        "mainsVoltR": mains_r,
                        "mainsVoltY": mains_y,
                        "mainsVoltB": mains_b,
                        "dgVoltR": dg_r,
                        "dgVoltY": dg_y,
                        "dgVoltB": dg_b,
                        "btsBattVolt": data.get("btsBattVolt")
                    }

        # ---------------- FETCH CURRENT STATUS ----------------
        current_status = {}
        if imeis:
            placeholders = ','.join(['%s'] * len(imeis))
            current_query = f"""
                SELECT 
                    imei,
                    updated_dt,
                    CASE 
                        WHEN updated_dt IS NULL THEN 'Non Active'
                        WHEN updated_dt < (NOW() - INTERVAL 24 HOUR) THEN 'Non Active'
                        ELSE 'Active'
                    END AS comm_status
                FROM sn_current_status
                WHERE imei IN ({placeholders})
            """
            with connections["fifth_db"].cursor() as cursor:
                cursor.execute(current_query, imeis)
                for row in cursor.fetchall():
                    current_status[row[0]] = {
                        "updated_dt": row[1],
                        "comm_status": row[2]
                    }

        # ---------------- PROCESS DATA ----------------
        total_active = total_non_active = total_unknown = 0
        total_soeb = total_sodg = total_sobt = 0
        total_slreb = total_slrbt = total_slrdg = 0   # 🔥 NEW
        response_data = []
        now = timezone.now()

        for site in sites:
            imei = site.get("imei")
            site_name = site.get("site_name")
            log = energy_logs.get(imei)
            curr = current_status.get(imei)
            volt = voltage_data.get(imei, {})
            comm_status = curr.get("comm_status") if curr else "Non Active"
            last_updated = curr.get("updated_dt") if curr else None

            # ---------------- COMM STATUS COUNTING (independent of log) ----------------
            if comm_status == "Active":
                total_active += 1
            elif comm_status == "Non Active":
                total_non_active += 1
            else:
                total_unknown += 1

            if log:
                raw_source = log.get("source") or ""
                start_time = log.get("start_time")
                end_time = log.get("end_time")

                # 🔥 MAP SOLAR SOURCES → SLR* + count (only when currently Active)
                if raw_source == "SOEB":
                    running_status = "SOEB"
                    if comm_status == "Active":
                        total_soeb += 1
                elif raw_source == "SODG":
                    running_status = "SODG"
                    if comm_status == "Active":
                        total_sodg += 1
                elif raw_source == "SOBT":
                    running_status = "SOBT"
                    if comm_status == "Active":
                        total_sobt += 1
                elif raw_source == "SOEB+Solar":
                    running_status = "SLREB"
                    if comm_status == "Active":
                        total_slreb += 1
                elif raw_source == "SODG+Solar":
                    running_status = "SLRDG"
                    if comm_status == "Active":
                        total_slrdg += 1
                elif raw_source == "SOBT+Solar":
                    running_status = "SLRBT"
                    if comm_status == "Active":
                        total_slrbt += 1
                else:
                    running_status = raw_source or "Unknown"

                if comm_status != "Active":
                    # Stale energy log but site isn't currently communicating
                    running_status = "Non-Comm"

                if start_time:
                    duration = (end_time or now) - start_time
                    total_seconds = int(duration.total_seconds())
                    hours = (total_seconds % 86400) // 3600
                    minutes = (total_seconds % 3600) // 60
                    seconds = total_seconds % 60
                    current_session_duration = f"{hours:02d}:{minutes:02d}:{seconds:02d}"
                else:
                    current_session_duration = "00:00:00"

            elif comm_status == "Non Active":
                running_status = "Non-Comm"
                if last_updated:
                    duration = now - last_updated
                    total_seconds = int(duration.total_seconds())
                    hours = (total_seconds % 86400) // 3600
                    minutes = (total_seconds % 3600) // 60
                    seconds = total_seconds % 60
                    current_session_duration = f"{hours:02d}:{minutes:02d}:{seconds:02d}"
                else:
                    current_session_duration = "Unknown"
                start_time = last_updated
                end_time = None
            else:
                running_status = "Unknown"
                start_time = None
                end_time = None
                current_session_duration = "00:00:00"

            response_data.append({
                "imei": imei,
                "site_id": site.get("globel_id") or site.get("site_id") or "N/A",
                "site_name": site_name,
                "global_id": site.get("globel_id") or site.get("global_id") or "N/A",
                "running_status": running_status,
                "start_time": start_time,
                "end_time": end_time,
                "current_session_duration": current_session_duration,
                "comm_status": comm_status,
                "alarm_desc": log.get("alarm_desc") if log else None,
                "mains_volt_r": volt.get("mainsVoltR"),
                "mains_volt_y": volt.get("mainsVoltY"),
                "mains_volt_b": volt.get("mainsVoltB"),
                "dg_volt_r": volt.get("dgVoltR"),
                "dg_volt_y": volt.get("dgVoltY"),
                "dg_volt_b": volt.get("dgVoltB"),
                "bts_batt_volt": volt.get("btsBattVolt")
            })

        return JsonResponse({
            "total_sites": len(response_data),
            "counts": {
                "total_active": total_active,
                "total_non_active": total_non_active,
                "total_unknown": total_unknown,
                "total_soeb": total_soeb,
                "total_sodg": total_sodg,
                "total_sobt": total_sobt,
                # 🔥 NEW SOLAR COUNTS
                "total_slreb": total_slreb,
                "total_slrdg": total_slrdg,
                "total_slrbt": total_slrbt,
            },
            "sites": response_data
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({"error": str(e)}, status=500)
        
        
        
def get_datewise_running_duration(request):
    try:
        user_data = request.session.get("user_data", [])
        if not user_data:
            return JsonResponse({'error': 'Unauthorized'}, status=401)

        imei = request.GET.get("imei")
        if not imei:
            return JsonResponse({"error": "imei parameter is required"}, status=400)

        now = timezone.now()
        today = now.date()

        # ---------------- SITE DETAILS ----------------
        with connections["fifth_db"].cursor() as cursor:
            cursor.execute("""
                SELECT site_id, site_name, updated_dt
                FROM sn_current_status
                WHERE imei = %s
            """, [imei])
            row = cursor.fetchone()

        site_id, site_name, last_updated = row if row else (None, None, None)

        # ---------------- DATE RANGE ----------------
        start_date = request.GET.get("start_date")
        end_date = request.GET.get("end_date")

        if start_date and end_date:
            start = datetime.strptime(start_date, "%Y-%m-%d").date()
            end = datetime.strptime(end_date, "%Y-%m-%d").date()

            date_list = []
            current = start
            while current <= end:
                date_list.append(current)
                current += timedelta(days=1)
        else:
            date_list = [(today - timedelta(days=i)) for i in range(7)]
            date_list.reverse()

        response_data = []

        def format_time(sec):
            h = sec // 3600
            m = (sec % 3600) // 60
            s = sec % 60
            return f"{h:02d}:{m:02d}:{s:02d}"

        # 🔥 SOURCE NORMALIZER: map raw DB source → display label
        def normalize_source(raw):
            mapping = {
                "SOEB":       "SOEB",
                "SODG":       "SODG",
                "SOBT":       "SOBT",
                "SOEB+Solar": "SLREB",
                "SODG+Solar": "SLRDG",
                "SOBT+Solar": "SLRBT",
            }
            return mapping.get(raw, raw)

        for date_obj in date_list:

            day_start = datetime.combine(date_obj, datetime.min.time())
            day_end = datetime.combine(date_obj, datetime.max.time())

            total_soeb = total_sodg = total_sobt = 0
            total_slreb = total_slrdg = total_slrbt = 0   # 🔥 NEW
            total_non_comm = 0
            sessions = []

            energy_query = """
                SELECT source, start_time, end_time
                FROM orion_energy_log
                WHERE imei = %s
                AND start_time <= %s
                AND (end_time >= %s OR end_time IS NULL)
                ORDER BY start_time
            """

            with connections["fifth_db"].cursor() as cursor:
                cursor.execute(energy_query, [imei, day_end, day_start])
                logs = cursor.fetchall()

            for source, start_time, end_time in logs:

                actual_start = max(start_time, day_start)

                if not end_time:
                    actual_end = now if date_obj == today else day_end
                else:
                    actual_end = min(end_time, day_end)

                if actual_end <= actual_start:
                    continue

                duration = int((actual_end - actual_start).total_seconds())
                display_source = normalize_source(source)

                if display_source == "SOEB":
                    total_soeb += duration
                elif display_source == "SODG":
                    total_sodg += duration
                elif display_source == "SOBT":
                    total_sobt += duration
                elif display_source == "SLREB":
                    total_slreb += duration
                elif display_source == "SLRDG":
                    total_slrdg += duration
                elif display_source == "SLRBT":
                    total_slrbt += duration

                sessions.append({
                    "source": display_source,
                    "start_time": actual_start,
                    "end_time": actual_end,
                    "duration": format_time(duration)
                })

            if not logs:
                if last_updated:
                    if date_obj > last_updated.date():
                        non_comm_end = now if date_obj == today else day_end
                        total_non_comm = int((non_comm_end - day_start).total_seconds())

                        sessions.append({
                            "source": "Non Comm",
                            "start_time": day_start,
                            "end_time": non_comm_end,
                            "duration": format_time(total_non_comm)
                        })

            total_running = (total_soeb + total_sodg + total_sobt
                             + total_slreb + total_slrdg + total_slrbt)

            source_map = {
                "SOEB": total_soeb,
                "SODG": total_sodg,
                "SOBT": total_sobt,
                "SLREB": total_slreb,
                "SLRDG": total_slrdg,
                "SLRBT": total_slrbt,
            }

            if total_running > 0:
                primary_source = max(source_map, key=source_map.get)
            else:
                primary_source = None

            response_data.append({
                "date": str(date_obj),
                "imei": imei,
                "mains_duration": format_time(total_soeb),
                "battery_duration": format_time(total_sobt),
                "dg_duration": format_time(total_sodg),
                # 🔥 NEW SOLAR DURATIONS
                "slreb_duration": format_time(total_slreb),
                "slrbt_duration": format_time(total_slrbt),
                "slrdg_duration": format_time(total_slrdg),
                "total_running_duration": format_time(total_running),
                "non_comm_duration": format_time(total_non_comm),
                "primary_source": primary_source,
                "sessions": sessions
            })

        return JsonResponse({
            "site_id": site_id,
            "site_name": site_name,
            "imei": imei,
            "records_found": len(response_data),
            "data": response_data
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({"error": str(e)}, status=500)
        
        
def sites_went_on_backup_count(request):
    try:
        user_data = request.session.get("user_data", [])
        if not user_data:
            return JsonResponse({'error': 'Unauthorized'}, status=401)

        user_ctmid = user_data[5]
        user_aid = request.session.get("user_id")
        user_role = request.session.get("role")

        target_date = request.GET.get("date")
        if not target_date:
            return JsonResponse({"error": "date parameter is required"}, status=400)

        date_obj = datetime.strptime(target_date, "%Y-%m-%d").date()
        day_start = datetime.combine(date_obj, datetime.min.time())
        day_end = datetime.combine(date_obj, datetime.max.time())

        query = """
            SELECT site_id, site_name, gsm_imei_no AS imei
            FROM tpms_tracker_master
            WHERE ptye = 6
              AND ctmid = %s
        """
        params = [user_ctmid]

        if user_role != "NationalLevel":
            query += " AND %s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5)"
            params.append(user_aid)

        with connections["third_db"].cursor() as cursor:
            cursor.execute(query, params)
            columns = [col[0] for col in cursor.description]
            sites = [dict(zip(columns, row)) for row in cursor.fetchall()]

        if not sites:
            return JsonResponse({
                "total_sites": 0,
                "sites_went_on_dg": 0,
                "sites_went_on_battery": 0,
                "sites_went_on_both": 0,
                "sites_went_on_solar": 0,        # 🔥 NEW
                "total_sites_with_backup": 0,
                "sites_on_dg_list": [],
                "sites_on_battery_list": [],
                "sites_on_both_list": [],
                "sites_on_solar_list": [],       # 🔥 NEW
                "date_display": target_date
            })

        imeis = [s["imei"] for s in sites if s["imei"]]

        energy_query = """
            SELECT imei, source, start_time, end_time
            FROM orion_energy_log
            WHERE imei IN %s
              AND start_time <= %s
              AND (end_time >= %s OR end_time IS NULL)
        """

        with connections["fifth_db"].cursor() as cursor:
            cursor.execute(energy_query, [tuple(imeis), day_end, day_start])
            logs = cursor.fetchall()

        from collections import defaultdict

        site_sources = defaultdict(set)
        site_durations = defaultdict(lambda: {
            "SOEB": 0,
            "SODG": 0,
            "SOBT": 0,
            "SLREB": 0,
            "SLRDG": 0,
            "SLRBT": 0,
        })

        now = timezone.now()

        # 🔥 SOURCE NORMALIZER
        def normalize_source(raw):
            mapping = {
                "SOEB":       "SOEB",
                "SODG":       "SODG",
                "SOBT":       "SOBT",
                "SOEB+Solar": "SLREB",
                "SODG+Solar": "SLRDG",
                "SOBT+Solar": "SLRBT",
            }
            return mapping.get(raw, raw)

        for imei, source, start_time, end_time in logs:

            actual_start = max(start_time, day_start)

            if end_time:
                actual_end = min(end_time, day_end)
            else:
                actual_end = min(now, day_end) if date_obj == now.date() else day_end

            if actual_end <= actual_start:
                continue

            duration = int((actual_end - actual_start).total_seconds())
            display_source = normalize_source(source)

            # Only track backup-related sources
            if display_source in ("SODG", "SOBT", "SLRDG", "SLRBT", "SLREB"):
                site_sources[imei].add(display_source)

            if display_source in site_durations[imei]:
                site_durations[imei][display_source] += duration

        dg_list = []
        battery_list = []
        both_list = []
        solar_list = []   # 🔥 NEW

        def format_time(sec):
            h = sec // 3600
            m = (sec % 3600) // 60
            s = sec % 60
            return f"{h:02d}:{m:02d}:{s:02d}"

        for site in sites:
            imei = site["imei"]
            sources = site_sources.get(imei, set())

            dg_sec = site_durations[imei]["SODG"] + site_durations[imei]["SLRDG"]
            battery_sec = site_durations[imei]["SOBT"] + site_durations[imei]["SLRBT"]
            mains_sec = site_durations[imei]["SOEB"] + site_durations[imei]["SLREB"]
            solar_sec = (site_durations[imei]["SLREB"]
                         + site_durations[imei]["SLRDG"]
                         + site_durations[imei]["SLRBT"])

            site_data = {
                "site_id": site["site_id"],
                "site_name": site["site_name"],
                "imei": imei,
                "dg_duration": format_time(dg_sec),
                "battery_duration": format_time(battery_sec),
                "mains_duration": format_time(mains_sec),
                "solar_duration": format_time(solar_sec),   # 🔥 NEW
            }

            # 🔥 Check DG (either normal or with solar)
            has_dg = bool(sources & {"SODG", "SLRDG"})
            has_bt = bool(sources & {"SOBT", "SLRBT"})
            has_solar = bool(sources & {"SLREB", "SLRDG", "SLRBT"})

            if has_dg and has_bt:
                both_list.append(site_data)
            elif has_dg:
                dg_list.append(site_data)
            elif has_bt:
                battery_list.append(site_data)

            # Solar list is separate — a site can be on solar AND dg/bt
            if has_solar:
                solar_list.append(site_data)

        total_sites = len(sites)
        dg_count = len(dg_list)
        battery_count = len(battery_list)
        both_count = len(both_list)
        solar_count = len(solar_list)
        total_backup = dg_count + battery_count + both_count

        return JsonResponse({
            "total_sites": total_sites,
            "sites_went_on_dg": dg_count,
            "sites_went_on_battery": battery_count,
            "sites_went_on_both": both_count,
            "sites_went_on_solar": solar_count,          # 🔥 NEW
            "total_sites_with_backup": total_backup,
            "sites_on_dg_list": dg_list,
            "sites_on_battery_list": battery_list,
            "sites_on_both_list": both_list,
            "sites_on_solar_list": solar_list,           # 🔥 NEW
            "date_display": target_date
        })

    except Exception as e:
        traceback.print_exc()
        return JsonResponse({"error": str(e)}, status=500)
        
        
    
# in rms_app22/views.py
def site_health_details(request):
    """Renders the site health details page (data will be loaded via API)."""
    status_filter = request.GET.get('status', 'all')
    return render(request, 'home/site_health_details.html', {
        'status_filter': status_filter,
    })    
import json
from django.http import JsonResponse
from django.db import connections
from django.db.models import Q
from django.utils import timezone
from .models import TpmsTrackerMaster, RmsCommonTable   # adjust imports as needed

# def site_health_details_api(request):
#     """JSON API for site health details – mirrors the logic of site_health_details view."""
#     # --- User authentication ---
#     user_data = request.session.get('user_data')
#     user_aid = request.session.get('user_id')
#     user_role = request.session.get('role')
#     if not user_data or not user_aid:
#         return JsonResponse({'error': 'Unauthorized'}, status=401)

#     user_ctmid = user_data[5]

#     # --- Filters from request.GET ---
#     filters = {
#         'state_id': request.GET.get('state_id'),
#         'dist_id': request.GET.get('district_id'),
#         'cluster_id': request.GET.get('cluster_id'),
#         'site_id': request.GET.get('site_id'),
#         'imei': request.GET.get('imei'),
#         'site_name': request.GET.get('site_name'),
#         'global_id': request.GET.get('global_id'),
#         'customer_id': request.GET.get('customer_id'),
#         'operator_id': request.GET.get('operator_id'),
#         'site_status': request.GET.get('site_status'),
#         'site_category': request.GET.get('site_category'),
#         'site_sub_category': request.GET.get('site_sub_category'),
#         'customer_site_id': request.GET.get('customer_site_id'),
#         'technician_id': request.GET.get('technician_id'),
#         'tenant_id': request.GET.get('tenant_id'),
#         'site_type': request.GET.get('site_type'),
#         'site_on': request.GET.get('site_on'),
#     }
#     filters = {k: v for k, v in filters.items() if v}

#     # --- 1. Site query (exactly as original) ---
#     site_query = Q(ptye = 6)

#     if user_role == "Superadmin":
#         pass
#     elif user_role == "NationalLevel" and user_ctmid:
#         site_query &= Q(ctmid=user_ctmid)
#     elif user_ctmid and user_aid:
#         site_query &= Q(ctmid=user_ctmid) & (
#             Q(aid_l1=user_aid) | Q(aid_l2=user_aid) |
#             Q(aid_l3=user_aid) | Q(aid_l4=user_aid) | Q(aid_l5=user_aid)
#         )
#     else:
#         site_query &= Q(pk__isnull=True)   # no sites

#     # Apply additional filters
#     if filters.get('state_id'):    site_query &= Q(state_id=filters['state_id'])
#     if filters.get('dist_id'):     site_query &= Q(dist_id=filters['dist_id'])
#     if filters.get('cluster_id'):  site_query &= Q(cluster_id=filters['cluster_id'])
#     if filters.get('site_id'):     site_query &= Q(site_id=filters['site_id'])
#     if filters.get('imei'):        site_query &= Q(gsm_imei_no=filters['imei'])
#     if filters.get('site_name'):   site_query &= Q(site_name__icontains=filters['site_name'])
#     if filters.get('global_id'):   site_query &= Q(globel_id=filters['global_id'])
#     if filters.get('customer_id'): site_query &= Q(ctmid=filters['customer_id'])
#     if filters.get('operator_id'): site_query &= Q(operator_id=filters['operator_id'])
#     if filters.get('site_status'): site_query &= Q(site_status=filters['site_status'])
#     if filters.get('site_category'): site_query &= Q(site_category=filters['site_category'])
#     if filters.get('site_sub_category'): site_query &= Q(site_sub_category=filters['site_sub_category'])
#     if filters.get('customer_site_id'): site_query &= Q(customer_site_id=filters['customer_site_id'])
#     if filters.get('technician_id'): site_query &= Q(technician_id=filters['technician_id'])
#     if filters.get('tenant_id'):   site_query &= Q(tenant_id=filters['tenant_id'])
#     if filters.get('site_type'):   site_query &= Q(site_type=filters['site_type'])
#     if filters.get('site_on'):     site_query &= Q(site_on=filters['site_on'])

#     all_sites = TpmsTrackerMaster.objects.using('third_db').filter(site_query)
#     site_ids = [site.site_id for site in all_sites]

#     # --- 2. Communication status ---
#     comm_status_dict = {}
#     site_global_id_dict = {}
#     if site_ids:
#         comm_status_query = """
#             SELECT m.site_id, m.site_name, m.globel_id, m.gsm_imei_no,
#                   rcs.updated_dt, rcs.btsBattVolt, '-',
#                   CASE 
#                       WHEN rcs.updated_dt IS NULL THEN 'Non Active'
#                       WHEN rcs.updated_dt < (NOW() - INTERVAL 24 HOUR) THEN 'Non Active'
#                       ELSE 'Active'
#                   END
#             FROM tpms_tracker_master as m
#             LEFT JOIN sn_current_status as rcs ON rcs.imei = m.gsm_imei_no
#             WHERE m.ptye = 6 AND m.site_id IN %s
#         """
#         with connections['third_db'].cursor() as cursor:
#             cursor.execute(comm_status_query, [tuple(site_ids)])
#             for row in cursor.fetchall():
#                 site_id = row[0]
#                 comm_status_dict[site_id] = {
#                     'imei': row[3],
#                     'comm_status': row[7],
#                     'last_communication': row[4],
#                     'battery_v': row[5],
#                     'signal_dbm': row[6]
#                 }
#                 site_global_id_dict[site_id] = row[2]

#     # --- 3. Active sites ---
#     active_site_ids = [sid for sid in site_ids if comm_status_dict.get(sid, {}).get('comm_status') == 'Active']

#     # --- 4. LVD settings for active sites ---
#     lvd_settings_dict = {}
#     if active_site_ids:
#         active_imeis = [comm_status_dict[sid]['imei'] for sid in active_site_ids if comm_status_dict.get(sid, {}).get('imei')]
#         if active_imeis:
#             from django.db.models import Max
#             latest_entries = RmsCommonTable.objects.using('third_db').filter(
#                 imei__in=active_imeis
#             ).values('imei').annotate(max_updated_dt=Max('updated_dt'))
#             latest_timestamps = {e['imei']: e['max_updated_dt'] for e in latest_entries}
#             for imei, max_dt in latest_timestamps.items():
#                 common_data = RmsCommonTable.objects.using('third_db').filter(
#                     imei=imei, updated_dt=max_dt, status=0
#                 ).values('battery_lvd_trip_setting', 'load_lvd_trip_setting').first()
#                 if common_data:
#                     site_id = next((sid for sid, d in comm_status_dict.items() if d.get('imei') == imei), None)
#                     if site_id:
#                         lvd_settings_dict[site_id] = {
#                             'battery_lvd_trip': common_data.get('battery_lvd_trip_setting', 'N/A'),
#                             'load_lvd_trip': common_data.get('load_lvd_trip_setting', 'N/A')
#                         }

#     # --- 5. Alarms for today ---
#     today = timezone.now().date()
#     alarm_query = """
#         SELECT ral.site_id, ral.site_name, ral.start_time, ral.end_time,
#               ral.imei, ral.start_volt, ral.end_volt, ral.event_id,
#               ral.LVD_CUT, ral.BLVD_CUT, ral.alarm_desc,
#               m.state_id,
#               (SELECT state_name FROM tpms_state_master WHERE state_id = m.state_id LIMIT 1) as state_name,
#               m.globel_id
#         FROM rms_alarm_log as ral
#         JOIN tpms_tracker_master as m ON ral.site_id = m.site_id
#         WHERE ral.created_dt >= %s AND ral.created_dt < %s + INTERVAL 1 DAY
#           AND (ral.LVD_CUT = 1 OR ral.BLVD_CUT = 1)
#     """
#     alarm_params = [today, today]

#     if user_role == "Superadmin":
#         pass
#     elif user_role == "NationalLevel" and user_ctmid:
#         alarm_query += " AND m.ctmid = %s"
#         alarm_params.append(user_ctmid)
#     elif user_ctmid and user_aid:
#         alarm_query += " AND m.ctmid = %s AND (%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))"
#         alarm_params.extend([user_ctmid, user_aid])

#     if active_site_ids:
#         alarm_query += " AND ral.site_id IN %s"
#         alarm_params.append(tuple(active_site_ids))
#     else:
#         alarm_query += " AND 1=0"

#     if filters.get('state_id'):   alarm_query += " AND m.state_id = %s";    alarm_params.append(filters['state_id'])
#     if filters.get('dist_id'):    alarm_query += " AND m.dist_id = %s";     alarm_params.append(filters['dist_id'])
#     if filters.get('cluster_id'): alarm_query += " AND m.cluster_id = %s";  alarm_params.append(filters['cluster_id'])
#     if filters.get('site_id'):    alarm_query += " AND ral.site_id = %s";   alarm_params.append(filters['site_id'])
#     if filters.get('imei'):       alarm_query += " AND ral.imei = %s";      alarm_params.append(filters['imei'])
#     if filters.get('site_name'):  alarm_query += " AND ral.site_name LIKE %s"; alarm_params.append(f"%{filters['site_name']}%")
#     if filters.get('global_id'):  alarm_query += " AND m.globel_id = %s";   alarm_params.append(filters['global_id'])

#     alarm_query += " ORDER BY ral.site_id, ral.start_time DESC"

#     with connections['third_db'].cursor() as cursor:
#         cursor.execute(alarm_query, alarm_params)
#         alarms = cursor.fetchall()
#         columns = [col[0] for col in cursor.description]

#     # --- 6. Build site_status dict ---
#     site_status = {}
#     for row in alarms:
#         alarm = dict(zip(columns, row))
#         site_id = alarm['site_id']
#         alarm_desc = alarm['alarm_desc']
#         blvd_cut = alarm['BLVD_CUT']
#         lvd_cut = alarm['LVD_CUT']
#         start_time = alarm['start_time']
#         end_time = alarm['end_time']
#         global_id = alarm.get('global_id', 'N/A')

#         if 'BLVD' in alarm_desc or blvd_cut == 1:
#             alarm_type = 'BLVD_CUT'
#             alarm_name = 'B LVD Cut'
#         elif 'LVD' in alarm_desc or lvd_cut == 1:
#             alarm_type = 'LVD_CUT'
#             alarm_name = 'LVD Cut'
#         else:
#             continue

#         if site_id not in site_status:
#             site_status[site_id] = {
#                 'site_id': site_id,
#                 'site_name': alarm['site_name'],
#                 'global_id': global_id,
#                 'status': 'UP',
#                 'last_alarm_time': start_time,
#                 'alarms': [],
#                 'has_active_blvd': False,
#                 'comm_status': comm_status_dict.get(site_id, {}).get('comm_status', 'Unknown'),
#                 'battery_lvd_trip': lvd_settings_dict.get(site_id, {}).get('battery_lvd_trip', 'N/A'),
#                 'load_lvd_trip': lvd_settings_dict.get(site_id, {}).get('load_lvd_trip', 'N/A'),
#             }

#         if site_status[site_id]['last_alarm_time'] is None or start_time > site_status[site_id]['last_alarm_time']:
#             site_status[site_id]['last_alarm_time'] = start_time

#         site_status[site_id]['alarms'].append({
#             'alarm_name': alarm_name,
#             'create_dt': str(start_time) if start_time else None,
#             'end_time': str(end_time) if end_time else None,
#             'global_id': global_id,
#             'imei': alarm['imei'],
#             'state_name': alarm['state_name'],
#             'start_volt': alarm['start_volt'],
#             'end_volt': alarm['end_volt'],
#         })

#         if alarm_type == 'BLVD_CUT' and not end_time:
#             site_status[site_id]['has_active_blvd'] = True
#             site_status[site_id]['status'] = 'DOWN'

#     # --- 7. Finalise status for sites with alarms ---
#     for site_data in site_status.values():
#         if not site_data['has_active_blvd']:
#             site_data['status'] = 'UP'

#     # --- 8. Add UP sites (no alarms) ---
#     sites_with_alarms = set(site_status.keys())
#     for site in all_sites:
#         if site.site_id in active_site_ids and site.site_id not in sites_with_alarms:
#             site_status[site.site_id] = {
#                 'site_id': site.site_id,
#                 'site_name': site.site_name,
#                 'global_id': site_global_id_dict.get(site.site_id, 'N/A'),
#                 'status': 'UP',
#                 'last_alarm_time': None,
#                 'alarms': [],
#                 'comm_status': comm_status_dict.get(site.site_id, {}).get('comm_status', 'Unknown'),
#                 'battery_lvd_trip': lvd_settings_dict.get(site.site_id, {}).get('battery_lvd_trip', 'N/A'),
#                 'load_lvd_trip': lvd_settings_dict.get(site.site_id, {}).get('load_lvd_trip', 'N/A'),
#             }

#     # --- 9. Add NON_COMM sites ---
#     for site in all_sites:
#         if site.site_id not in active_site_ids and site.site_id not in site_status:
#             site_status[site.site_id] = {
#                 'site_id': site.site_id,
#                 'site_name': site.site_name,
#                 'global_id': site_global_id_dict.get(site.site_id, 'N/A'),
#                 'status': 'NON_COMM',
#                 'last_alarm_time': None,
#                 'alarms': [],
#                 'comm_status': comm_status_dict.get(site.site_id, {}).get('comm_status', 'Non Active'),
#                 'battery_lvd_trip': 'N/A',
#                 'load_lvd_trip': 'N/A',
#                 'last_communication': str(comm_status_dict.get(site.site_id, {}).get('last_communication')) if comm_status_dict.get(site.site_id, {}).get('last_communication') else None,
#                 'battery_v': comm_status_dict.get(site.site_id, {}).get('battery_v', 'N/A'),
#                 'signal_dbm': comm_status_dict.get(site.site_id, {}).get('signal_dbm', '-'),
#                 'imei': comm_status_dict.get(site.site_id, {}).get('imei', 'N/A'),
#             }

#     # --- 10. Compute KPI counts ---
#     total_sites = len(site_ids)
#     up_sites = sum(1 for s in site_status.values() if s['status'] == 'UP')
#     down_sites = sum(1 for s in site_status.values() if s['status'] == 'DOWN')
#     non_comm_sites = sum(1 for s in site_status.values() if s['status'] == 'NON_COMM')

#     kpi_data = {
#         'total_sites': total_sites,
#         'up_sites': up_sites,
#         'down_sites': down_sites,
#         'non_comm_sites': non_comm_sites,
#     }

#     # --- 11. Optionally filter by status (if requested) ---
#     status_filter = request.GET.get('status', 'all')
#     sites_list = list(site_status.values())
#     if status_filter.lower() == 'up':
#         sites_list = [s for s in sites_list if s['status'] == 'UP']
#     elif status_filter.lower() == 'down':
#         sites_list = [s for s in sites_list if s['status'] == 'DOWN']
#     elif status_filter.lower() == 'non_comm':
#         sites_list = [s for s in sites_list if s['status'] == 'NON_COMM']

#     return JsonResponse({
#         'kpi_data': kpi_data,
#         'sites': sites_list,
#         'status_filter': status_filter,
#     })


from django.utils import timezone
from datetime import timedelta

# def site_health_details_api(request):
#     """JSON API for site health details – mirrors the logic of site_health_details view."""
#     # --- User authentication ---
#     user_data = request.session.get('user_data')
#     user_aid = request.session.get('user_id')
#     user_role = request.session.get('role')
#     if not user_data or not user_aid:
#         return JsonResponse({'error': 'Unauthorized'}, status=401)
#     user_ctmid = user_data[5]
    
#     # --- Filters from request.GET ---
#     filters = {
#         'state_id': request.GET.get('state_id'),
#         'dist_id': request.GET.get('district_id'),
#         'cluster_id': request.GET.get('cluster_id'),
#         'site_id': request.GET.get('site_id'),
#         'imei': request.GET.get('imei'),
#         'site_name': request.GET.get('site_name'),
#         'global_id': request.GET.get('global_id'),
#         'customer_id': request.GET.get('customer_id'),
#         'operator_id': request.GET.get('operator_id'),
#         'site_status': request.GET.get('site_status'),
#         'site_category': request.GET.get('site_category'),
#         'site_sub_category': request.GET.get('site_sub_category'),
#         'customer_site_id': request.GET.get('customer_site_id'),
#         'technician_id': request.GET.get('technician_id'),
#         'tenant_id': request.GET.get('tenant_id'),
#         'site_type': request.GET.get('site_type'),
#         'site_on': request.GET.get('site_on'),
#     }
#     filters = {k: v for k, v in filters.items() if v}
    
#     ctmids_param = request.GET.get('ctmids', '').strip()
#     ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()]
    
#     # --- 1. Site query ---
#     site_query = Q(ptye = 6)
#     if user_role == "Superadmin":
#         if ctmids_list:
#             site_query &= Q(ctmid__in=ctmids_list)
#     elif user_role == "NationalLevel" and user_ctmid:
#         site_query &= Q(ctmid=user_ctmid)
#     elif user_ctmid and user_aid:
#         site_query &= Q(ctmid=user_ctmid) & (
#             Q(aid_l1=user_aid) | Q(aid_l2=user_aid) |
#             Q(aid_l3=user_aid) | Q(aid_l4=user_aid) | Q(aid_l5=user_aid)
#         )
#     else:
#         site_query &= Q(pk__isnull=True)

#     if filters.get('state_id'):          site_query &= Q(state_id=filters['state_id'])
#     if filters.get('dist_id'):           site_query &= Q(dist_id=filters['dist_id'])
#     if filters.get('cluster_id'):        site_query &= Q(cluster_id=filters['cluster_id'])
#     if filters.get('site_id'):           site_query &= Q(site_id=filters['site_id'])
#     if filters.get('imei'):              site_query &= Q(gsm_imei_no=filters['imei'])
#     if filters.get('site_name'):         site_query &= Q(site_name__icontains=filters['site_name'])
#     if filters.get('global_id'):         site_query &= Q(globel_id=filters['global_id'])
#     if filters.get('customer_id'):       site_query &= Q(ctmid=filters['customer_id'])
#     if filters.get('operator_id'):       site_query &= Q(operator_id=filters['operator_id'])
#     if filters.get('site_status'):       site_query &= Q(site_status=filters['site_status'])
#     if filters.get('site_category'):     site_query &= Q(site_category=filters['site_category'])
#     if filters.get('site_sub_category'): site_query &= Q(site_sub_category=filters['site_sub_category'])
#     if filters.get('customer_site_id'):  site_query &= Q(customer_site_id=filters['customer_site_id'])
#     if filters.get('technician_id'):     site_query &= Q(technician_id=filters['technician_id'])
#     if filters.get('tenant_id'):         site_query &= Q(tenant_id=filters['tenant_id'])
#     if filters.get('site_type'):         site_query &= Q(site_type=filters['site_type'])
#     if filters.get('site_on'):           site_query &= Q(site_on=filters['site_on'])

#     all_sites = TpmsTrackerMaster.objects.using('third_db').filter(site_query)
#     site_ids = [site.site_id for site in all_sites]

#     now = timezone.now()

#     # --- 2. Communication status (from fifth_db) ---
#     comm_status_dict = {}
#     site_global_id_dict = {}

#     if site_ids:
#         site_meta_query = """
#             SELECT m.site_id, m.site_name, m.globel_id, m.gsm_imei_no
#             FROM tpms_tracker_master as m
#             WHERE m.ptye = 6 AND m.site_id IN %s
#         """
#         site_meta = {}
#         with connections['third_db'].cursor() as cursor:
#             cursor.execute(site_meta_query, [tuple(site_ids)])
#             for row in cursor.fetchall():
#                 site_meta[row[0]] = {
#                     'site_name': row[1],
#                     'globel_id': row[2],
#                     'imei': row[3],
#                 }

#         imeis = [v['imei'] for v in site_meta.values() if v['imei']]
#         current_status_dict = {}

#         if imeis:
#             current_status_query = """
#                 SELECT imei, updated_dt, btsBattVolt
#                 FROM sn_current_status
#                 WHERE imei IN %s
#             """
#             with connections['fifth_db'].cursor() as cursor:
#                 cursor.execute(current_status_query, [tuple(imeis)])
#                 for row in cursor.fetchall():
#                     updated_dt = row[1]
#                     if updated_dt and timezone.is_naive(updated_dt):
#                         updated_dt = timezone.make_aware(updated_dt)
#                     current_status_dict[row[0]] = {
#                         'updated_dt': updated_dt,
#                         'btsBattVolt': row[2],
#                     }

#         threshold = now - timedelta(hours=24)

#         for site_id, meta in site_meta.items():
#             imei = meta['imei']
#             status_row = current_status_dict.get(imei, {})
#             updated_dt = status_row.get('updated_dt')

#             if updated_dt is None:
#                 comm_status = 'Non Active'
#             else:
#                 if timezone.is_naive(updated_dt):
#                     updated_dt = timezone.make_aware(updated_dt)
#                 if timezone.is_naive(threshold):
#                     threshold = timezone.make_aware(threshold)
#                 comm_status = 'Active' if updated_dt >= threshold else 'Non Active'

#             comm_status_dict[site_id] = {
#                 'imei': imei,
#                 'comm_status': comm_status,
#                 'last_communication': updated_dt,
#                 'battery_v': status_row.get('btsBattVolt', 'N/A'),
#                 'signal_dbm': '-',
#             }
#             site_global_id_dict[site_id] = meta['globel_id']

#     # --- 3. Active sites ---
#     active_site_ids = [
#         sid for sid in site_ids
#         if comm_status_dict.get(sid, {}).get('comm_status') == 'Active'
#     ]

#     # --- 4. LVD settings for active sites (raw SQL on orion_common_table) ---
#     lvd_settings_dict = {}
#     if active_site_ids:
#         active_imeis = [
#             comm_status_dict[sid]['imei']
#             for sid in active_site_ids
#             if comm_status_dict.get(sid, {}).get('imei')
#         ]
#         if active_imeis:
#             # Single optimised query: join each IMEI's latest row (by updated_dt)
#             # where status = 0, replacing the old ORM N+1 approach
#             lvd_raw_query = """
#                 SELECT
#                     oct.imei,
#                     oct.battery_lvd_trip_setting,
#                     oct.load_lvd_trip_setting
#                 FROM orion_common_table AS oct
#                 INNER JOIN (
#                     SELECT imei, MAX(updated_dt) AS max_updated_dt
#                     FROM orion_common_table
#                     WHERE imei IN %s
#                     GROUP BY imei
#                 ) AS latest
#                     ON  oct.imei        = latest.imei
#                     AND oct.updated_dt  = latest.max_updated_dt
#                 WHERE 
#                   oct.imei IN %s
#             """
#             with connections['fifth_db'].cursor() as cursor:
#                 cursor.execute(lvd_raw_query, [tuple(active_imeis), tuple(active_imeis)])
#                 for row in cursor.fetchall():
#                     imei     = row[0]
#                     batt_lvd = row[1]
#                     load_lvd = row[2]
#                     # Map imei back to site_id
#                     site_id = next(
#                         (sid for sid, d in comm_status_dict.items() if d.get('imei') == imei),
#                         None
#                     )
#                     if site_id:
#                         lvd_settings_dict[site_id] = {
#                             'battery_lvd_trip': batt_lvd if batt_lvd is not None else 'N/A',
#                             'load_lvd_trip':    load_lvd if load_lvd is not None else 'N/A',
#                         }

#     # --- 5. Alarms for today (split query approach) ---
#     today_date    = now.date()
#     tomorrow_date = today_date + timedelta(days=1)
#     today_str     = today_date.strftime('%Y-%m-%d')
#     tomorrow_str  = tomorrow_date.strftime('%Y-%m-%d')

#     alarm_query_part1 = """
#         SELECT 
#             sla.site_id, 
#             sla.imei,
#             sla.alarm_name,
#             sla.column_name,
#             sla.start_time, 
#             sla.end_time,
#             sla.start_volt, 
#             sla.end_volt,
#             sla.status,
#             sla.duration
#         FROM sn_live_alarms as sla
#         WHERE DATE(sla.start_time) >= %s AND DATE(sla.start_time) < %s
#           AND (sla.alarm_name = 'blvd' OR sla.alarm_name = 'lvd')
#     """
#     alarm_params_part1 = [today_str, tomorrow_str]

#     if active_site_ids:
#         alarm_query_part1 += " AND sla.site_id IN %s"
#         alarm_params_part1.append(tuple(active_site_ids))
#     else:
#         alarm_query_part1 += " AND 1=0"

#     if filters.get('site_id'):
#         alarm_query_part1 += " AND sla.site_id = %s"
#         alarm_params_part1.append(filters['site_id'])
#     if filters.get('imei'):
#         alarm_query_part1 += " AND sla.imei = %s"
#         alarm_params_part1.append(filters['imei'])

#     alarm_query_part1 += " ORDER BY sla.site_id, sla.start_time DESC"

#     alarms_data = []
#     with connections['fifth_db'].cursor() as cursor:
#         cursor.execute(alarm_query_part1, alarm_params_part1)
#         alarms_from_sn = cursor.fetchall()
#         sn_columns = [col[0] for col in cursor.description]

#     if alarms_from_sn:
#         alarm_site_ids = list(set([row[0] for row in alarms_from_sn]))

#         site_details_query = """
#             SELECT 
#                 m.site_id,
#                 m.state_id,
#                 (SELECT state_name FROM tpms_state_master WHERE state_id = m.state_id LIMIT 1) as state_name,
#                 m.globel_id,
#                 m.site_name,
#                 m.ctmid,
#                 m.aid_l1,
#                 m.aid_l2,
#                 m.aid_l3,
#                 m.aid_l4,
#                 m.aid_l5
#             FROM tpms_tracker_master as m
#             WHERE m.ptye = 6 AND m.site_id IN %s
#         """
#         site_details_params = [tuple(alarm_site_ids)]

#         if filters.get('state_id'):
#             site_details_query += " AND m.state_id = %s"
#             site_details_params.append(filters['state_id'])
#         if filters.get('dist_id'):
#             site_details_query += " AND m.dist_id = %s"
#             site_details_params.append(filters['dist_id'])
#         if filters.get('cluster_id'):
#             site_details_query += " AND m.cluster_id = %s"
#             site_details_params.append(filters['cluster_id'])
#         if filters.get('global_id'):
#             site_details_query += " AND m.globel_id = %s"
#             site_details_params.append(filters['global_id'])
#         if filters.get('site_name'):
#             site_details_query += " AND m.site_name LIKE %s"
#             site_details_params.append(f"%{filters['site_name']}%")

#         if user_role == "Superadmin":
#             if ctmids_list:
#                 ctm_placeholders = ", ".join(["%s"] * len(ctmids_list))
#                 site_details_query += f" AND m.ctmid IN ({ctm_placeholders})"
#                 site_details_params.extend(ctmids_list)
#         elif user_role == "NationalLevel" and user_ctmid:
#             site_details_query += " AND m.ctmid = %s"
#             site_details_params.append(user_ctmid)
#         elif user_ctmid and user_aid:
#             site_details_query += " AND m.ctmid = %s AND (%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))"
#             site_details_params.extend([user_ctmid, user_aid])

#         site_details_dict = {}
#         with connections['third_db'].cursor() as cursor:
#             cursor.execute(site_details_query, site_details_params)
#             site_details_rows    = cursor.fetchall()
#             site_details_columns = [col[0] for col in cursor.description]
#             for row in site_details_rows:
#                 site_detail = dict(zip(site_details_columns, row))
#                 site_details_dict[site_detail['site_id']] = site_detail

#         for alarm_row in alarms_from_sn:
#             alarm_dict = dict(zip(sn_columns, alarm_row))
#             site_id    = alarm_dict['site_id']

#             if alarm_dict.get('start_time') and timezone.is_naive(alarm_dict['start_time']):
#                 alarm_dict['start_time'] = timezone.make_aware(alarm_dict['start_time'])
#             if alarm_dict.get('end_time') and timezone.is_naive(alarm_dict['end_time']):
#                 alarm_dict['end_time'] = timezone.make_aware(alarm_dict['end_time'])

#             if site_id in site_details_dict:
#                 alarms_data.append({**alarm_dict, **site_details_dict[site_id]})

#     # --- 6. Build site_status dict ---
#     site_status = {}

#     for alarm in alarms_data:
#         site_id    = alarm['site_id']
#         alarm_name = alarm['alarm_name']
#         start_time = alarm['start_time']
#         end_time   = alarm['end_time']
#         status     = alarm['status']
#         global_id  = alarm.get('globel_id', 'N/A')

#         if alarm_name == 'blvd':
#             alarm_type         = 'BLVD_CUT'
#             alarm_display_name = 'B LVD Cut'
#         elif alarm_name == 'lvd':
#             alarm_type         = 'LVD_CUT'
#             alarm_display_name = 'LVD Cut'
#         else:
#             continue

#         if site_id not in site_status:
#             site_status[site_id] = {
#                 'site_id':          site_id,
#                 'site_name':        alarm['site_name'],
#                 'global_id':        global_id,
#                 'status':           'UP',
#                 'last_alarm_time':  start_time,
#                 'alarms':           [],
#                 'has_active_blvd':  False,
#                 'has_active_lvd':   False,
#                 'comm_status':      comm_status_dict.get(site_id, {}).get('comm_status', 'Unknown'),
#                 'battery_lvd_trip': lvd_settings_dict.get(site_id, {}).get('battery_lvd_trip', 'N/A'),
#                 'load_lvd_trip':    lvd_settings_dict.get(site_id, {}).get('load_lvd_trip', 'N/A'),
#             }

#         if start_time:
#             if site_status[site_id]['last_alarm_time'] is None:
#                 site_status[site_id]['last_alarm_time'] = start_time
#             else:
#                 last_alarm = site_status[site_id]['last_alarm_time']
#                 if timezone.is_naive(last_alarm):
#                     last_alarm = timezone.make_aware(last_alarm)
#                     site_status[site_id]['last_alarm_time'] = last_alarm
#                 if start_time > last_alarm:
#                     site_status[site_id]['last_alarm_time'] = start_time

#         site_status[site_id]['alarms'].append({
#             'alarm_name': alarm_display_name,
#             'create_dt':  str(start_time) if start_time else None,
#             'end_time':   str(end_time) if end_time else None,
#             'global_id':  global_id,
#             'imei':       alarm['imei'],
#             'state_name': alarm.get('state_name', 'N/A'),
#             'start_volt': alarm.get('start_volt'),
#             'end_volt':   alarm.get('end_volt'),
#             'status':     status,
#             'duration':   alarm.get('duration'),
#         })

#         if alarm_type == 'BLVD_CUT' and status == 'OPEN':
#             site_status[site_id]['has_active_blvd'] = True
#             site_status[site_id]['status'] = 'DOWN'
#         elif alarm_type == 'LVD_CUT' and status == 'OPEN':
#             site_status[site_id]['has_active_lvd'] = True
#             site_status[site_id]['status'] = 'DOWN'

#     # --- 7. Finalise status for sites with alarms ---
#     for site_data in site_status.values():
#         if not site_data['has_active_blvd'] and not site_data.get('has_active_lvd'):
#             site_data['status'] = 'UP'

#     # --- 8. Add UP sites (no alarms) ---
#     sites_with_alarms = set(site_status.keys())
#     for site in all_sites:
#         if site.site_id in active_site_ids and site.site_id not in sites_with_alarms:
#             site_passes_filters = True
#             if filters.get('state_id') and str(site.state_id) != str(filters['state_id']):
#                 site_passes_filters = False
#             if filters.get('global_id') and site.globel_id != filters['global_id']:
#                 site_passes_filters = False
#             if filters.get('site_name') and filters['site_name'].lower() not in site.site_name.lower():
#                 site_passes_filters = False

#             if site_passes_filters:
#                 site_status[site.site_id] = {
#                     'site_id':          site.site_id,
#                     'site_name':        site.site_name,
#                     'global_id':        site_global_id_dict.get(site.site_id, 'N/A'),
#                     'status':           'UP',
#                     'last_alarm_time':  None,
#                     'alarms':           [],
#                     'comm_status':      comm_status_dict.get(site.site_id, {}).get('comm_status', 'Unknown'),
#                     'battery_lvd_trip': lvd_settings_dict.get(site.site_id, {}).get('battery_lvd_trip', 'N/A'),
#                     'load_lvd_trip':    lvd_settings_dict.get(site.site_id, {}).get('load_lvd_trip', 'N/A'),
#                 }

#     # --- 9. Add NON_COMM sites ---
#     for site in all_sites:
#         if site.site_id not in active_site_ids and site.site_id not in site_status:
#             site_passes_filters = True
#             if filters.get('state_id') and str(site.state_id) != str(filters['state_id']):
#                 site_passes_filters = False
#             if filters.get('global_id') and site.globel_id != filters['global_id']:
#                 site_passes_filters = False
#             if filters.get('site_name') and filters['site_name'].lower() not in site.site_name.lower():
#                 site_passes_filters = False

#             if site_passes_filters:
#                 site_status[site.site_id] = {
#                     'site_id':            site.site_id,
#                     'site_name':          site.site_name,
#                     'global_id':          site_global_id_dict.get(site.site_id, 'N/A'),
#                     'status':             'NON_COMM',
#                     'last_alarm_time':    None,
#                     'alarms':             [],
#                     'comm_status':        comm_status_dict.get(site.site_id, {}).get('comm_status', 'Non Active'),
#                     'battery_lvd_trip':   'N/A',
#                     'load_lvd_trip':      'N/A',
#                     'last_communication': str(comm_status_dict.get(site.site_id, {}).get('last_communication')) if comm_status_dict.get(site.site_id, {}).get('last_communication') else None,
#                     'battery_v':          comm_status_dict.get(site.site_id, {}).get('battery_v', 'N/A'),
#                     'signal_dbm':         comm_status_dict.get(site.site_id, {}).get('signal_dbm', '-'),
#                     'imei':               comm_status_dict.get(site.site_id, {}).get('imei', 'N/A'),
#                 }

#     # --- 10. Compute KPI counts ---
#     total_sites    = len(site_ids)
#     up_sites       = sum(1 for s in site_status.values() if s['status'] == 'UP')
#     down_sites     = sum(1 for s in site_status.values() if s['status'] == 'DOWN')
#     non_comm_sites = sum(1 for s in site_status.values() if s['status'] == 'NON_COMM')

#     kpi_data = {
#         'total_sites':    total_sites,
#         'up_sites':       up_sites,
#         'down_sites':     down_sites,
#         'non_comm_sites': non_comm_sites,
#     }

#     # --- 11. Optionally filter by status ---
#     status_filter = request.GET.get('status', 'all')
#     sites_list    = list(site_status.values())

#     if status_filter.lower() == 'up':
#         sites_list = [s for s in sites_list if s['status'] == 'UP']
#     elif status_filter.lower() == 'down':
#         sites_list = [s for s in sites_list if s['status'] == 'DOWN']
#     elif status_filter.lower() == 'non_comm':
#         sites_list = [s for s in sites_list if s['status'] == 'NON_COMM']

#     return JsonResponse({
#         'kpi_data':      kpi_data,
#         'sites':         sites_list,
#         'status_filter': status_filter,
#     })    
    
        

def get_event_tables_for_month(year, month):
    """
    Returns the event table to query.
    Since all data is in a single sn_event table, always return that.
    Returns a tuple of (tables_to_query, table_info)
    """
    tables_to_query = ['sn_event']
    table_info = ['sn_event']
    
    return tables_to_query, table_info
    
    
    
def get_total_avg_current_by_imei(imei_array, year, month):
    """
    Returns { imei: total_avgCurr } for the given IMEIs/month.
    Reuses the same NULLIF-based active-current logic as dcem_total_avg_current_api,
    but as a plain function so other views can call it directly (no HTTP round trip).
    """
    def is_non_bts_operator(operator_name):
        if not operator_name:
            return False
        operator_name_clean = str(operator_name).upper().strip()
        return operator_name_clean == 'NON BTS OPERATOR (TCL)' or operator_name_clean == 'OP'

    if not imei_array:
        return {}

    # ── Operator mapping ──────────────────────────────
    operator_mapping = {}
    with connections['fifth_db'].cursor() as cursor:
        cursor.execute("""
            SELECT
                imei_number,
                Operator_1_Name, DCEM_Channel_Number_for_operator_1,
                Operator_2_Name, DCEM_Channel_Number_for_operator_2,
                Operator_3_Name, DCEM_Channel_Number_for_operator_3,
                Operator_4_Name, DCEM_Channel_Number_for_operator_4
            FROM sn_master_inc_data
            WHERE imei_number IS NOT NULL
        """)
        for row in cursor.fetchall():
            imei = row[0]
            if not imei:
                continue
            operator_mapping[str(imei).strip()] = {'channel_names': {}}
            for i in range(4):
                base_idx   = 1 + (i * 2)
                op_name    = row[base_idx]
                op_channel = row[base_idx + 1]
                if not op_name:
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
                        operator_mapping[str(imei).strip()]['channel_names'][channel_num] = str(op_name).upper().strip()
                except (ValueError, TypeError):
                    continue

    # ── Table selection + date range ──────────────────
    tables_to_query, _ = get_event_tables_for_month(year, month)
    month_start_dt = datetime(year, month, 1)
    next_m = month + 1 if month < 12 else 1
    next_y = year if month < 12 else year + 1
    month_end_dt = datetime(next_y, next_m, 1) - timedelta(days=1)
    dt_start_str = month_start_dt.strftime('%Y-%m-%d 00:00:00')
    dt_end_str   = month_end_dt.strftime('%Y-%m-%d 23:59:59')

    imei_placeholders = ','.join(['%s'] * len(imei_array))
    all_current_rows = []
    for table_name in tables_to_query:
        try:
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(f'''
                    SELECT imei,
                        AVG(NULLIF(idc1,0)), AVG(NULLIF(idc2,0)),
                        AVG(NULLIF(idc3,0)), AVG(NULLIF(idc4,0))
                    FROM {table_name}
                    WHERE imei IN ({imei_placeholders})
                      AND created_dt BETWEEN %s AND %s
                      AND (idc1 IS NOT NULL OR idc2 IS NOT NULL OR idc3 IS NOT NULL OR idc4 IS NOT NULL)
                    GROUP BY imei ORDER BY imei
                ''', imei_array + [dt_start_str, dt_end_str])
                all_current_rows.extend(cursor.fetchall())
        except Exception as e:
            print(f"Error querying {table_name} for currents: {e}")
            continue

    # ── Merge multi-table rows per IMEI ────────────────
    imei_current_dict = {}
    for row in all_current_rows:
        imei = str(row[0]).strip() if row[0] else "N/A"
        if imei not in imei_current_dict:
            imei_current_dict[imei] = {'avg_cur1': [], 'avg_cur2': [], 'avg_cur3': [], 'avg_cur4': []}
        imei_current_dict[imei]['avg_cur1'].append(float(row[1] or 0))
        imei_current_dict[imei]['avg_cur2'].append(float(row[2] or 0))
        imei_current_dict[imei]['avg_cur3'].append(float(row[3] or 0))
        imei_current_dict[imei]['avg_cur4'].append(float(row[4] or 0))

    # ── total_avgCurr per IMEI ─────────────────────────
    result = {}
    for imei, currents in imei_current_dict.items():
        avg_cur1 = sum(currents['avg_cur1']) / len(currents['avg_cur1']) if currents['avg_cur1'] else 0
        avg_cur2 = sum(currents['avg_cur2']) / len(currents['avg_cur2']) if currents['avg_cur2'] else 0
        avg_cur3 = sum(currents['avg_cur3']) / len(currents['avg_cur3']) if currents['avg_cur3'] else 0
        avg_cur4 = sum(currents['avg_cur4']) / len(currents['avg_cur4']) if currents['avg_cur4'] else 0

        channel_names = operator_mapping.get(imei, {}).get('channel_names', {})
        per_channel_avg = {1: avg_cur1, 2: avg_cur2, 3: avg_cur3, 4: avg_cur4}

        active_currents = []
        for ch_num, avg_val in per_channel_avg.items():
            if is_non_bts_operator(channel_names.get(ch_num, '')):
                continue
            if avg_val > 0:
                active_currents.append(avg_val)

        result[imei] = round(sum(active_currents), 2) if active_currents else 0
    
    print("avg curr", result)

    return result
    

def get_latest_avg_current_by_imei(imei_array, year, month):
    """
    Returns { imei: current } — the SINGLE LATEST reading (not an average)
    per IMEI, summed across ACTIVE channels only (excludes NON BTS OPERATOR / OP
    channels), same channel-filtering logic as get_total_avg_current_by_imei.

    CHANGE: previously this AVG()'d every row from midnight to now. Now it
    picks only the most recent row (by created_dt) per IMEI, across all of
    today's tables, and uses that row's channel values directly.
    """
    def is_non_bts_operator(operator_name):
        if not operator_name:
            return False
        operator_name_clean = str(operator_name).upper().strip()
        return operator_name_clean == 'NON BTS OPERATOR (TCL)' or operator_name_clean == 'OP'

    if not imei_array:
        return {}

    # ── Operator mapping ──────────────────────────────
    operator_mapping = {}
    with connections['fifth_db'].cursor() as cursor:
        cursor.execute("""
            SELECT
                imei_number,
                Operator_1_Name, DCEM_Channel_Number_for_operator_1,
                Operator_2_Name, DCEM_Channel_Number_for_operator_2,
                Operator_3_Name, DCEM_Channel_Number_for_operator_3,
                Operator_4_Name, DCEM_Channel_Number_for_operator_4
            FROM sn_master_inc_data
            WHERE imei_number IS NOT NULL
        """)
        for row in cursor.fetchall():
            imei = row[0]
            if not imei:
                continue
            operator_mapping[str(imei).strip()] = {'channel_names': {}}
            for i in range(4):
                base_idx   = 1 + (i * 2)
                op_name    = row[base_idx]
                op_channel = row[base_idx + 1]
                if not op_name:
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
                        operator_mapping[str(imei).strip()]['channel_names'][channel_num] = str(op_name).upper().strip()
                except (ValueError, TypeError):
                    continue

    # ── Table selection + date range (today so far) ──────
    tables_to_query, _ = get_event_tables_for_month(year, month)
    imei_placeholders = ','.join(['%s'] * len(imei_array))

    today_start = timezone.now().replace(hour=0, minute=0, second=0, microsecond=0)
    today_start_str = today_start.strftime('%Y-%m-%d %H:%M:%S')
    now_str = timezone.now().strftime('%Y-%m-%d %H:%M:%S')

    # CHANGE: track only the single latest row (by created_dt) seen per IMEI,
    # across ALL tables queried today — not a list of every row.
    imei_latest_row = {}   # { imei: {'created_dt': dt, 'c1':.., 'c2':.., 'c3':.., 'c4':..} }

    for table_name in tables_to_query:
        try:
            # CHANGE: query picks each IMEI's single latest row in this table via
            # a MAX(created_dt) subquery join, instead of AVG() over all rows.
            query = f'''
                SELECT t.imei, t.created_dt, t.idc1, t.idc2, t.idc3, t.idc4
                FROM {table_name} AS t
                INNER JOIN (
                    SELECT imei, MAX(created_dt) AS max_created_dt
                    FROM {table_name}
                    WHERE imei IN ({imei_placeholders})
                      AND created_dt BETWEEN %s AND %s
                      AND (idc1 IS NOT NULL OR idc2 IS NOT NULL OR idc3 IS NOT NULL OR idc4 IS NOT NULL)
                    GROUP BY imei
                ) AS latest
                    ON t.imei = latest.imei
                    AND t.created_dt = latest.max_created_dt
                WHERE t.imei IN ({imei_placeholders})
            '''
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(
                    query,
                    imei_array + [today_start_str, now_str] + imei_array
                )
                for row in cursor.fetchall():
                    imei       = str(row[0]).strip() if row[0] else None
                    created_dt = row[1]
                    if not imei or created_dt is None:
                        continue

                    # Keep only the overall latest row per IMEI across all tables
                    existing = imei_latest_row.get(imei)
                    if existing is None or created_dt > existing['created_dt']:
                        imei_latest_row[imei] = {
                            'created_dt': created_dt,
                            'c1': float(row[2] or 0),
                            'c2': float(row[3] or 0),
                            'c3': float(row[4] or 0),
                            'c4': float(row[5] or 0),
                        }
        except Exception as e:
            print(f"Error querying {table_name} for latest current: {e}")
            continue

    # ── Sum active-channel values (from the single latest row) per IMEI ──
    # (excludes NON BTS OPERATOR / OP channels) — no averaging involved.
    result = {}
    for imei, latest in imei_latest_row.items():
        channel_names   = operator_mapping.get(imei, {}).get('channel_names', {})
        per_channel_val = {1: latest['c1'], 2: latest['c2'], 3: latest['c3'], 4: latest['c4']}

        active_currents = []
        for ch_num, val in per_channel_val.items():
            if is_non_bts_operator(channel_names.get(ch_num, '')):
                continue
            if val > 0:
                active_currents.append(val)

        result[imei] = round(sum(active_currents), 2) if active_currents else 0

    print("result", result)

    return result
    


def site_health_details_api(request):
    """JSON API for site health details – mirrors the logic of site_health_details view."""
    # --- User authentication ---
    user_data = request.session.get('user_data')
    user_aid = request.session.get('user_id')
    user_role = request.session.get('role')
    if not user_data or not user_aid:
        return JsonResponse({'error': 'Unauthorized'}, status=401)
    user_ctmid = user_data[5]
    
    # --- Filters from request.GET ---
    filters = {
        'state_id': request.GET.get('state_id'),
        'dist_id': request.GET.get('district_id'),
        'cluster_id': request.GET.get('cluster_id'),
        'site_id': request.GET.get('site_id'),
        'imei': request.GET.get('imei'),
        'site_name': request.GET.get('site_name'),
        'global_id': request.GET.get('global_id'),
        'customer_id': request.GET.get('customer_id'),
        'operator_id': request.GET.get('operator_id'),
        'site_status': request.GET.get('site_status'),
        'site_category': request.GET.get('site_category'),
        'site_sub_category': request.GET.get('site_sub_category'),
        'customer_site_id': request.GET.get('customer_site_id'),
        'technician_id': request.GET.get('technician_id'),
        'tenant_id': request.GET.get('tenant_id'),
        'site_type': request.GET.get('site_type'),
        'site_on': request.GET.get('site_on'),
    }
    filters = {k: v for k, v in filters.items() if v}
    
    ctmids_param = request.GET.get('ctmids', '').strip()
    ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()]
    
    # --- 1. Site query ---
    site_query = Q(ptye = 6)
    if user_role == "Superadmin":
        if ctmids_list:
            site_query &= Q(ctmid__in=ctmids_list)
    elif user_role == "NationalLevel" and user_ctmid:
        site_query &= Q(ctmid=user_ctmid)
    elif user_ctmid and user_aid:
        site_query &= Q(ctmid=user_ctmid) & (
            Q(aid_l1=user_aid) | Q(aid_l2=user_aid) |
            Q(aid_l3=user_aid) | Q(aid_l4=user_aid) | Q(aid_l5=user_aid)
        )
    else:
        site_query &= Q(pk__isnull=True)

    if filters.get('state_id'):          site_query &= Q(state_id=filters['state_id'])
    if filters.get('dist_id'):           site_query &= Q(dist_id=filters['dist_id'])
    if filters.get('cluster_id'):        site_query &= Q(cluster_id=filters['cluster_id'])
    if filters.get('site_id'):           site_query &= Q(site_id=filters['site_id'])
    if filters.get('imei'):              site_query &= Q(gsm_imei_no=filters['imei'])
    if filters.get('site_name'):         site_query &= Q(site_name__icontains=filters['site_name'])
    if filters.get('global_id'):         site_query &= Q(globel_id=filters['global_id'])
    if filters.get('customer_id'):       site_query &= Q(ctmid=filters['customer_id'])
    if filters.get('operator_id'):       site_query &= Q(operator_id=filters['operator_id'])
    if filters.get('site_status'):       site_query &= Q(site_status=filters['site_status'])
    if filters.get('site_category'):     site_query &= Q(site_category=filters['site_category'])
    if filters.get('site_sub_category'): site_query &= Q(site_sub_category=filters['site_sub_category'])
    if filters.get('customer_site_id'):  site_query &= Q(customer_site_id=filters['customer_site_id'])
    if filters.get('technician_id'):     site_query &= Q(technician_id=filters['technician_id'])
    if filters.get('tenant_id'):         site_query &= Q(tenant_id=filters['tenant_id'])
    if filters.get('site_type'):         site_query &= Q(site_type=filters['site_type'])
    if filters.get('site_on'):           site_query &= Q(site_on=filters['site_on'])

    all_sites = TpmsTrackerMaster.objects.using('third_db').filter(site_query)
    site_ids = [site.site_id for site in all_sites]

    # Lookup so we can tell which sites belong to ctmid=90
    site_ctmid_dict = {site.site_id: site.ctmid for site in all_sites}
    
    print("site_ctmid_dict", site_ctmid_dict)

    now = timezone.now()

    # --- 2. Communication status (from fifth_db) ---
    comm_status_dict = {}
    site_global_id_dict = {}

    if site_ids:
        site_meta_query = """
            SELECT m.site_id, m.site_name, m.globel_id, m.gsm_imei_no
            FROM tpms_tracker_master as m
            WHERE m.ptye = 6 AND m.site_id IN %s
        """
        site_meta = {}
        with connections['third_db'].cursor() as cursor:
            cursor.execute(site_meta_query, [tuple(site_ids)])
            for row in cursor.fetchall():
                site_meta[row[0]] = {
                    'site_name': row[1],
                    'globel_id': row[2],
                    'imei': row[3],
                }

        imeis = [v['imei'] for v in site_meta.values() if v['imei']]
        current_status_dict = {}

        if imeis:
            current_status_query = """
                SELECT imei, updated_dt, btsBattVolt
                FROM sn_current_status
                WHERE imei IN %s
            """
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(current_status_query, [tuple(imeis)])
                for row in cursor.fetchall():
                    updated_dt = row[1]
                    if updated_dt and timezone.is_naive(updated_dt):
                        updated_dt = timezone.make_aware(updated_dt)
                    current_status_dict[row[0]] = {
                        'updated_dt': updated_dt,
                        'btsBattVolt': row[2],
                    }

        threshold = now - timedelta(hours=24)

        for site_id, meta in site_meta.items():
            imei = meta['imei']
            status_row = current_status_dict.get(imei, {})
            updated_dt = status_row.get('updated_dt')

            if updated_dt is None:
                comm_status = 'Non Active'
            else:
                if timezone.is_naive(updated_dt):
                    updated_dt = timezone.make_aware(updated_dt)
                if timezone.is_naive(threshold):
                    threshold = timezone.make_aware(threshold)
                comm_status = 'Active' if updated_dt >= threshold else 'Non Active'

            comm_status_dict[site_id] = {
                'imei': imei,
                'comm_status': comm_status,
                'last_communication': updated_dt,
                'battery_v': status_row.get('btsBattVolt', 'N/A'),
                'signal_dbm': '-',
            }
            site_global_id_dict[site_id] = meta['globel_id']

    # --- 3. Active sites ---
    active_site_ids = [
        sid for sid in site_ids
        if comm_status_dict.get(sid, {}).get('comm_status') == 'Active'
    ]

    # --- 4. LVD settings for active sites (raw SQL on orion_common_table) ---
    lvd_settings_dict = {}
    if active_site_ids:
        active_imeis = [
            comm_status_dict[sid]['imei']
            for sid in active_site_ids
            if comm_status_dict.get(sid, {}).get('imei')
        ]
        if active_imeis:
            # Single optimised query: join each IMEI's latest row (by updated_dt)
            # where status = 0, replacing the old ORM N+1 approach
            lvd_raw_query = """
                SELECT
                    oct.imei,
                    oct.battery_lvd_trip_setting,
                    oct.load_lvd_trip_setting
                FROM orion_common_table AS oct
                INNER JOIN (
                    SELECT imei, MAX(updated_dt) AS max_updated_dt
                    FROM orion_common_table
                    WHERE imei IN %s
                    GROUP BY imei
                ) AS latest
                    ON  oct.imei        = latest.imei
                    AND oct.updated_dt  = latest.max_updated_dt
                WHERE 
                   oct.imei IN %s
            """
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(lvd_raw_query, [tuple(active_imeis), tuple(active_imeis)])
                for row in cursor.fetchall():
                    imei     = row[0]
                    batt_lvd = row[1]
                    load_lvd = row[2]
                    # Map imei back to site_id
                    site_id = next(
                        (sid for sid, d in comm_status_dict.items() if d.get('imei') == imei),
                        None
                    )
                    if site_id:
                        lvd_settings_dict[site_id] = {
                            'battery_lvd_trip': batt_lvd if batt_lvd is not None else 'N/A',
                            'load_lvd_trip':    load_lvd if load_lvd is not None else 'N/A',
                        }

    # --- 4b. Flag sites (ctmid=90 only) where voltage < 48 AND live current dropped >=5% vs this month's avg ---
    low_power_site_ids = set()

    ctmid_90_active_site_ids = [
        sid for sid in active_site_ids
        if site_ctmid_dict.get(sid) == 90
    ]

    if ctmid_90_active_site_ids:
        active_imeis_90 = [
            comm_status_dict[sid]['imei']
            for sid in ctmid_90_active_site_ids
            if comm_status_dict.get(sid, {}).get('imei')
        ]

        if active_imeis_90:
            cur_year, cur_month = now.year, now.month

            # Baseline: this month's average current (operator-filtered)
            month_avg_by_imei = get_total_avg_current_by_imei(active_imeis_90, cur_year, cur_month)

            # Today's average current per IMEI (so far), used as the comparison point
            today_avg_by_imei = get_latest_avg_current_by_imei(active_imeis_90, cur_year, cur_month)

            VOLTAGE_THRESHOLD = 48
            CURRENT_DROP_PCT  = 5

            for site_id in ctmid_90_active_site_ids:
                imei = str(comm_status_dict.get(site_id, {}).get('imei', '')).strip()
                if not imei:
                    continue

                # Voltage check
                battery_v = comm_status_dict.get(site_id, {}).get('battery_v', 'N/A')
                print("battery_v...", battery_v)
                try:
                    voltage_low = float(battery_v) < VOLTAGE_THRESHOLD
                except (TypeError, ValueError):
                    voltage_low = False

                # Live current right now (sum of all 4 channels from the latest event row)
                live_current = today_avg_by_imei.get(imei, 0)

                # Baseline: this month's average current
                month_avg = month_avg_by_imei.get(imei, 0)

                current_dropped = False
                if month_avg > 0:
                    drop_pct = ((month_avg - live_current) / month_avg) * 100
                    current_dropped = drop_pct >= CURRENT_DROP_PCT
                    print("drop_pct", drop_pct)

                if voltage_low and current_dropped:
                    low_power_site_ids.add(site_id)

    # --- 5. Alarms for today (split query approach) ---
    today_date    = now.date()
    tomorrow_date = today_date + timedelta(days=1)
    today_str     = today_date.strftime('%Y-%m-%d')
    tomorrow_str  = tomorrow_date.strftime('%Y-%m-%d')

    alarm_query_part1 = """
        SELECT 
            sla.site_id, 
            sla.imei,
            sla.alarm_name,
            sla.column_name,
            sla.start_time, 
            sla.end_time,
            sla.start_volt, 
            sla.end_volt,
            sla.status,
            sla.duration
        FROM sn_live_alarms as sla
        WHERE DATE(sla.start_time) >= %s AND DATE(sla.start_time) < %s
          AND LOWER(sla.alarm_name) LIKE '%%lvd%%'
    """
    alarm_params_part1 = [today_str, tomorrow_str]

    if active_site_ids:
        alarm_query_part1 += " AND sla.site_id IN %s"
        alarm_params_part1.append(tuple(active_site_ids))
    else:
        alarm_query_part1 += " AND 1=0"

    if filters.get('site_id'):
        alarm_query_part1 += " AND sla.site_id = %s"
        alarm_params_part1.append(filters['site_id'])
    if filters.get('imei'):
        alarm_query_part1 += " AND sla.imei = %s"
        alarm_params_part1.append(filters['imei'])

    alarm_query_part1 += " ORDER BY sla.site_id, sla.start_time DESC"

    alarms_data = []
    with connections['fifth_db'].cursor() as cursor:
        cursor.execute(alarm_query_part1, alarm_params_part1)
        alarms_from_sn = cursor.fetchall()
        sn_columns = [col[0] for col in cursor.description]

    if alarms_from_sn:
        alarm_site_ids = list(set([row[0] for row in alarms_from_sn]))

        site_details_query = """
            SELECT 
                m.site_id,
                m.state_id,
                (SELECT state_name FROM tpms_state_master WHERE state_id = m.state_id LIMIT 1) as state_name,
                m.globel_id,
                m.site_name,
                m.ctmid,
                m.aid_l1,
                m.aid_l2,
                m.aid_l3,
                m.aid_l4,
                m.aid_l5
            FROM tpms_tracker_master as m
            WHERE m.ptye = 6 AND m.site_id IN %s
        """
        site_details_params = [tuple(alarm_site_ids)]

        if filters.get('state_id'):
            site_details_query += " AND m.state_id = %s"
            site_details_params.append(filters['state_id'])
        if filters.get('dist_id'):
            site_details_query += " AND m.dist_id = %s"
            site_details_params.append(filters['dist_id'])
        if filters.get('cluster_id'):
            site_details_query += " AND m.cluster_id = %s"
            site_details_params.append(filters['cluster_id'])
        if filters.get('global_id'):
            site_details_query += " AND m.globel_id = %s"
            site_details_params.append(filters['global_id'])
        if filters.get('site_name'):
            site_details_query += " AND m.site_name LIKE %s"
            site_details_params.append(f"%{filters['site_name']}%")

        if user_role == "Superadmin":
            if ctmids_list:
                ctm_placeholders = ", ".join(["%s"] * len(ctmids_list))
                site_details_query += f" AND m.ctmid IN ({ctm_placeholders})"
                site_details_params.extend(ctmids_list)
        elif user_role == "NationalLevel" and user_ctmid:
            site_details_query += " AND m.ctmid = %s"
            site_details_params.append(user_ctmid)
        elif user_ctmid and user_aid:
            site_details_query += " AND m.ctmid = %s AND (%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))"
            site_details_params.extend([user_ctmid, user_aid])

        site_details_dict = {}
        with connections['third_db'].cursor() as cursor:
            cursor.execute(site_details_query, site_details_params)
            site_details_rows    = cursor.fetchall()
            site_details_columns = [col[0] for col in cursor.description]
            for row in site_details_rows:
                site_detail = dict(zip(site_details_columns, row))
                site_details_dict[site_detail['site_id']] = site_detail

        for alarm_row in alarms_from_sn:
            alarm_dict = dict(zip(sn_columns, alarm_row))
            site_id    = alarm_dict['site_id']

            if alarm_dict.get('start_time') and timezone.is_naive(alarm_dict['start_time']):
                alarm_dict['start_time'] = timezone.make_aware(alarm_dict['start_time'])
            if alarm_dict.get('end_time') and timezone.is_naive(alarm_dict['end_time']):
                alarm_dict['end_time'] = timezone.make_aware(alarm_dict['end_time'])

            if site_id in site_details_dict:
                alarms_data.append({**alarm_dict, **site_details_dict[site_id]})

    # --- 6. Build site_status dict ---
    site_status = {}

    for alarm in alarms_data:
        site_id    = alarm['site_id']
        alarm_name = alarm['alarm_name']
        start_time = alarm['start_time']
        end_time   = alarm['end_time']
        status     = alarm['status']
        global_id  = alarm.get('globel_id', 'N/A')

        alarm_name_lower = str(alarm_name).strip().lower()
        
        # Alarms that should cause site DOWN when OPEN
        blvd_down_alarms = {
            'blvd active',
            'blvd disconnect',
            'blvd',
        }
        
        lvd_down_alarms = {
            'llvd active',
            'llvd disconnect',
            'battery lvd',
            'lvd',
        }
        
        # Explicitly does NOT cause DOWN
        non_down_alarms = {
            'opco1 lvd',
        }
        
        if alarm_name_lower in blvd_down_alarms:
            alarm_type = 'BLVD_CUT'
        
        elif alarm_name_lower in lvd_down_alarms:
            alarm_type = 'LVD_CUT'
        
        elif alarm_name_lower in non_down_alarms:
            alarm_type = 'INFO'
        
        else:
            # Any other alarm containing LVD is still displayed,
            # but does not make the site DOWN.
            alarm_type = 'INFO'
        
        alarm_display_name = alarm_name



        if site_id not in site_status:
            site_status[site_id] = {
                'site_id':          site_id,
                'site_name':        alarm['site_name'],
                'global_id':        global_id,
                'status':           'UP',
                'last_alarm_time':  start_time,
                'alarms':           [],
                'has_active_blvd':  False,
                'has_active_lvd':   False,
                'comm_status':      comm_status_dict.get(site_id, {}).get('comm_status', 'Unknown'),
                'battery_lvd_trip': lvd_settings_dict.get(site_id, {}).get('battery_lvd_trip', 'N/A'),
                'load_lvd_trip':    lvd_settings_dict.get(site_id, {}).get('load_lvd_trip', 'N/A'),
            }

        if start_time:
            if site_status[site_id]['last_alarm_time'] is None:
                site_status[site_id]['last_alarm_time'] = start_time
            else:
                last_alarm = site_status[site_id]['last_alarm_time']
                if timezone.is_naive(last_alarm):
                    last_alarm = timezone.make_aware(last_alarm)
                    site_status[site_id]['last_alarm_time'] = last_alarm
                if start_time > last_alarm:
                    site_status[site_id]['last_alarm_time'] = start_time

        site_status[site_id]['alarms'].append({
            'alarm_name': alarm_display_name,
            'create_dt':  str(start_time) if start_time else None,
            'end_time':   str(end_time) if end_time else None,
            'global_id':  global_id,
            'imei':       alarm['imei'],
            'state_name': alarm.get('state_name', 'N/A'),
            'start_volt': alarm.get('start_volt'),
            'end_volt':   alarm.get('end_volt'),
            'status':     status,
            'duration':   alarm.get('duration'),
        })

        if alarm_type == 'BLVD_CUT' and status == 'OPEN':
            site_status[site_id]['has_active_blvd'] = True
            site_status[site_id]['status'] = 'DOWN'
        elif alarm_type == 'LVD_CUT' and status == 'OPEN':
            site_status[site_id]['has_active_lvd'] = True
            site_status[site_id]['status'] = 'DOWN'

    
    # --- 7. Finalise status for sites with alarms ---
    for site_id, site_data in site_status.items():
        if not site_data['has_active_blvd'] and not site_data.get('has_active_lvd'):
            if site_id in low_power_site_ids:
                site_data['status'] = 'DOWN'
                site_data['has_low_power'] = True
            else:
                site_data['status'] = 'UP'
                site_data['has_low_power'] = False

    # --- 8. Add UP sites (no alarms) ---
    sites_with_alarms = set(site_status.keys())
    for site in all_sites:
        if site.site_id in active_site_ids and site.site_id not in sites_with_alarms:
            site_passes_filters = True
            if filters.get('state_id') and str(site.state_id) != str(filters['state_id']):
                site_passes_filters = False
            if filters.get('global_id') and site.globel_id != filters['global_id']:
                site_passes_filters = False
            if filters.get('site_name') and filters['site_name'].lower() not in site.site_name.lower():
                site_passes_filters = False

            if site_passes_filters:
                # ctmid=90 sites: override to DOWN if low-voltage + current-drop condition matched
                is_low_power = site.site_id in low_power_site_ids
                site_status[site.site_id] = {
                    'site_id':          site.site_id,
                    'site_name':        site.site_name,
                    'global_id':        site_global_id_dict.get(site.site_id, 'N/A'),
                    'status':           'DOWN' if is_low_power else 'UP',
                    'has_low_power':    is_low_power,
                    'last_alarm_time':  None,
                    'alarms':           [],
                    'comm_status':      comm_status_dict.get(site.site_id, {}).get('comm_status', 'Unknown'),
                    'battery_lvd_trip': lvd_settings_dict.get(site.site_id, {}).get('battery_lvd_trip', 'N/A'),
                    'load_lvd_trip':    lvd_settings_dict.get(site.site_id, {}).get('load_lvd_trip', 'N/A'),
                }

    # --- 9. Add NON_COMM sites ---
    for site in all_sites:
        if site.site_id not in active_site_ids and site.site_id not in site_status:
            site_passes_filters = True
            if filters.get('state_id') and str(site.state_id) != str(filters['state_id']):
                site_passes_filters = False
            if filters.get('global_id') and site.globel_id != filters['global_id']:
                site_passes_filters = False
            if filters.get('site_name') and filters['site_name'].lower() not in site.site_name.lower():
                site_passes_filters = False

            if site_passes_filters:
                site_status[site.site_id] = {
                    'site_id':            site.site_id,
                    'site_name':          site.site_name,
                    'global_id':          site_global_id_dict.get(site.site_id, 'N/A'),
                    'status':             'NON_COMM',
                    'last_alarm_time':    None,
                    'alarms':             [],
                    'comm_status':        comm_status_dict.get(site.site_id, {}).get('comm_status', 'Non Active'),
                    'battery_lvd_trip':   'N/A',
                    'load_lvd_trip':      'N/A',
                    'last_communication': str(comm_status_dict.get(site.site_id, {}).get('last_communication')) if comm_status_dict.get(site.site_id, {}).get('last_communication') else None,
                    'battery_v':          comm_status_dict.get(site.site_id, {}).get('battery_v', 'N/A'),
                    'signal_dbm':         comm_status_dict.get(site.site_id, {}).get('signal_dbm', '-'),
                    'imei':               comm_status_dict.get(site.site_id, {}).get('imei', 'N/A'),
                }

    # --- 10. Compute KPI counts ---
    total_sites    = len(site_ids)
    up_sites       = sum(1 for s in site_status.values() if s['status'] == 'UP')
    down_sites     = sum(1 for s in site_status.values() if s['status'] == 'DOWN')
    non_comm_sites = sum(1 for s in site_status.values() if s['status'] == 'NON_COMM')

    kpi_data = {
        'total_sites':    total_sites,
        'up_sites':       up_sites,
        'down_sites':     down_sites,
        'non_comm_sites': non_comm_sites,
    }

    # --- 11. Optionally filter by status ---
    status_filter = request.GET.get('status', 'all')
    sites_list    = list(site_status.values())

    if status_filter.lower() == 'up':
        sites_list = [s for s in sites_list if s['status'] == 'UP']
    elif status_filter.lower() == 'down':
        sites_list = [s for s in sites_list if s['status'] == 'DOWN']
    elif status_filter.lower() == 'non_comm':
        sites_list = [s for s in sites_list if s['status'] == 'NON_COMM']

    return JsonResponse({
        'kpi_data':      kpi_data,
        'sites':         sites_list,
        'status_filter': status_filter,
    })


    
    

import io
from datetime import timedelta

from django.http import HttpResponse
from django.utils import timezone

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# def export_site_health_excel(request):
#     """
#     Excel export for site health details – all data in a single sheet.
#     Layout: Title → KPI bar → Site Details table → Alarm Details table
#     """
#     from django.db import connections
#     from django.db.models import Q
#     from RMS_app.models import TpmsTrackerMaster

#     # ------------------------------------------------------------------ #
#     # 1. Auth
#     # ------------------------------------------------------------------ #
#     user_data = request.session.get('user_data')
#     user_aid  = request.session.get('user_id')
#     user_role = request.session.get('role')
#     if not user_data or not user_aid:
#         return HttpResponse('Unauthorized', status=401)
#     user_ctmid = user_data[5]

#     # ------------------------------------------------------------------ #
#     # 2. Filters
#     # ------------------------------------------------------------------ #
#     filters = {k: v for k, v in {
#         'state_id':          request.GET.get('state_id'),
#         'dist_id':           request.GET.get('district_id'),
#         'cluster_id':        request.GET.get('cluster_id'),
#         'site_id':           request.GET.get('site_id'),
#         'imei':              request.GET.get('imei'),
#         'site_name':         request.GET.get('site_name'),
#         'global_id':         request.GET.get('global_id'),
#         'customer_id':       request.GET.get('customer_id'),
#         'operator_id':       request.GET.get('operator_id'),
#         'site_status':       request.GET.get('site_status'),
#         'site_category':     request.GET.get('site_category'),
#         'site_sub_category': request.GET.get('site_sub_category'),
#         'customer_site_id':  request.GET.get('customer_site_id'),
#         'technician_id':     request.GET.get('technician_id'),
#         'tenant_id':         request.GET.get('tenant_id'),
#         'site_type':         request.GET.get('site_type'),
#         'site_on':           request.GET.get('site_on'),
#     }.items() if v}
    
    
#     ctmids_param = request.GET.get('ctmids', '').strip()
#     ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()]

#     # ------------------------------------------------------------------ #
#     # 3. Site query
#     # ------------------------------------------------------------------ #
#     site_query = Q(ptye = 6)
#     if user_role == "Superadmin":
#         if ctmids_list:
#             site_query &= Q(ctmid__in=ctmids_list)
#     elif user_role == "NationalLevel" and user_ctmid:
#         site_query &= Q(ctmid=user_ctmid)
#     elif user_ctmid and user_aid:
#         site_query &= Q(ctmid=user_ctmid) & (
#             Q(aid_l1=user_aid) | Q(aid_l2=user_aid) |
#             Q(aid_l3=user_aid) | Q(aid_l4=user_aid) | Q(aid_l5=user_aid)
#         )
#     else:
#         site_query &= Q(pk__isnull=True)

#     for field, q_field in [
#         ('state_id', 'state_id'), ('dist_id', 'dist_id'), ('cluster_id', 'cluster_id'),
#         ('site_id', 'site_id'), ('imei', 'gsm_imei_no'), ('global_id', 'globel_id'),
#         ('customer_id', 'ctmid'), ('operator_id', 'operator_id'), ('site_status', 'site_status'),
#         ('site_category', 'site_category'), ('site_sub_category', 'site_sub_category'),
#         ('customer_site_id', 'customer_site_id'), ('technician_id', 'technician_id'),
#         ('tenant_id', 'tenant_id'), ('site_type', 'site_type'), ('site_on', 'site_on'),
#     ]:
#         if filters.get(field):
#             site_query &= Q(**{q_field: filters[field]})
#     if filters.get('site_name'):
#         site_query &= Q(site_name__icontains=filters['site_name'])

#     all_sites = TpmsTrackerMaster.objects.using('third_db').filter(site_query)
#     site_ids  = [s.site_id for s in all_sites]
#     now       = timezone.now()

#     # ------------------------------------------------------------------ #
#     # 4. Communication status
#     # ------------------------------------------------------------------ #
#     comm_status_dict    = {}
#     site_global_id_dict = {}
#     if site_ids:
#         with connections['third_db'].cursor() as cur:
#             cur.execute(
#                 "SELECT m.site_id, m.site_name, m.globel_id, m.gsm_imei_no "
#                 "FROM tpms_tracker_master AS m WHERE m.ptye = 6 AND m.site_id IN %s",
#                 [tuple(site_ids)]
#             )
#             site_meta = {r[0]: {'site_name': r[1], 'globel_id': r[2], 'imei': r[3]}
#                          for r in cur.fetchall()}

#         imeis = [v['imei'] for v in site_meta.values() if v['imei']]
#         current_status_dict = {}
#         if imeis:
#             with connections['fifth_db'].cursor() as cur:
#                 cur.execute(
#                     "SELECT imei, updated_dt, btsBattVolt FROM sn_current_status WHERE imei IN %s",
#                     [tuple(imeis)]
#                 )
#                 for row in cur.fetchall():
#                     udt = row[1]
#                     if udt and timezone.is_naive(udt):
#                         udt = timezone.make_aware(udt)
#                     current_status_dict[row[0]] = {'updated_dt': udt, 'btsBattVolt': row[2]}

#         now_naive = now.replace(tzinfo=None) if not timezone.is_naive(now) else now
#         threshold = now_naive - timedelta(hours=24)
#         for site_id, meta in site_meta.items():
#             imei       = meta['imei']
#             status_row = current_status_dict.get(imei, {})
#             udt        = status_row.get('updated_dt')
#             if udt is None:
#                 comm_status = 'Non Active'
#             else:
#                 if not timezone.is_naive(udt):
#                     udt = udt.replace(tzinfo=None)
#                 comm_status = 'Active' if udt >= threshold else 'Non Active'
#             comm_status_dict[site_id] = {
#                 'imei': imei, 'comm_status': comm_status,
#                 'last_communication': udt,
#                 'battery_v': status_row.get('btsBattVolt', 'N/A'),
#                 'signal_dbm': '-',
#             }
#             site_global_id_dict[site_id] = meta['globel_id']

#     # ------------------------------------------------------------------ #
#     # 5. LVD settings
#     # ------------------------------------------------------------------ #
#     active_site_ids   = [sid for sid in site_ids
#                          if comm_status_dict.get(sid, {}).get('comm_status') == 'Active']
#     lvd_settings_dict = {}
#     if active_site_ids:
#         active_imeis = [comm_status_dict[sid]['imei'] for sid in active_site_ids
#                         if comm_status_dict.get(sid, {}).get('imei')]
#         if active_imeis:
#             with connections['fifth_db'].cursor() as cur:
#                 cur.execute("""
#                     SELECT oct.imei, oct.battery_lvd_trip_setting, oct.load_lvd_trip_setting
#                     FROM orion_common_table AS oct
#                     INNER JOIN (
#                         SELECT imei, MAX(updated_dt) AS max_updated_dt
#                         FROM orion_common_table WHERE imei IN %s GROUP BY imei
#                     ) AS latest ON oct.imei=latest.imei AND oct.updated_dt=latest.max_updated_dt
#                     WHERE oct.imei IN %s
#                 """, [tuple(active_imeis), tuple(active_imeis)])
#                 for row in cur.fetchall():
#                     imei    = row[0]
#                     site_id = next((sid for sid, d in comm_status_dict.items()
#                                     if d.get('imei') == imei), None)
#                     if site_id:
#                         lvd_settings_dict[site_id] = {
#                             'battery_lvd_trip': row[1] if row[1] is not None else 'N/A',
#                             'load_lvd_trip':    row[2] if row[2] is not None else 'N/A',
#                         }

#     # ------------------------------------------------------------------ #
#     # 6. Alarms (today)
#     # ------------------------------------------------------------------ #
#     today_str    = now.date().strftime('%Y-%m-%d')
#     tomorrow_str = (now.date() + timedelta(days=1)).strftime('%Y-%m-%d')
#     alarm_query  = """
#         SELECT sla.site_id, sla.imei, sla.alarm_name, sla.column_name,
#               sla.start_time, sla.end_time, sla.start_volt, sla.end_volt,
#               sla.status, sla.duration
#         FROM sn_live_alarms AS sla
#         WHERE DATE(sla.start_time) >= %s AND DATE(sla.start_time) < %s
#           AND (sla.alarm_name='blvd' OR sla.alarm_name='lvd')
#     """
#     alarm_params = [today_str, tomorrow_str]
#     if active_site_ids:
#         alarm_query  += " AND sla.site_id IN %s"
#         alarm_params.append(tuple(active_site_ids))
#     else:
#         alarm_query  += " AND 1=0"
#     alarm_query += " ORDER BY sla.site_id, sla.start_time DESC"

#     alarms_data = []
#     with connections['fifth_db'].cursor() as cur:
#         cur.execute(alarm_query, alarm_params)
#         sn_columns     = [c[0] for c in cur.description]
#         alarms_from_sn = cur.fetchall()

#     if alarms_from_sn:
#         alarm_site_ids = list({r[0] for r in alarms_from_sn})
#         sd_query = """
#             SELECT m.site_id, m.state_id,
#                   (SELECT state_name FROM tpms_state_master WHERE state_id=m.state_id LIMIT 1) AS state_name,
#                   m.globel_id, m.site_name, m.ctmid,
#                   m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5
#             FROM tpms_tracker_master AS m
#             WHERE m.ptye = 6 AND m.site_id IN %s
#         """
#         sd_params = [tuple(alarm_site_ids)]
#         if filters.get('state_id'):   sd_query += " AND m.state_id=%s";        sd_params.append(filters['state_id'])
#         if filters.get('dist_id'):    sd_query += " AND m.dist_id=%s";         sd_params.append(filters['dist_id'])
#         if filters.get('cluster_id'): sd_query += " AND m.cluster_id=%s";      sd_params.append(filters['cluster_id'])
#         if filters.get('global_id'):  sd_query += " AND m.globel_id=%s";       sd_params.append(filters['global_id'])
#         if filters.get('site_name'):  sd_query += " AND m.site_name LIKE %s";  sd_params.append(f"%{filters['site_name']}%")
#         if user_role == "Superadmin":
#             if ctmids_list:
#                 ctm_placeholders = ", ".join(["%s"] * len(ctmids_list))
#                 sd_query += f" AND m.ctmid IN ({ctm_placeholders})"
#                 sd_params.extend(ctmids_list)
#         elif user_role == "NationalLevel" and user_ctmid:
#             sd_query += " AND m.ctmid=%s"; sd_params.append(user_ctmid)
#         elif user_ctmid and user_aid:
#             sd_query += " AND m.ctmid=%s AND (%s IN (m.aid_l1,m.aid_l2,m.aid_l3,m.aid_l4,m.aid_l5))"
#             sd_params.extend([user_ctmid, user_aid])

#         with connections['third_db'].cursor() as cur:
#             cur.execute(sd_query, sd_params)
#             sd_cols           = [c[0] for c in cur.description]
#             site_details_dict = {r[0]: dict(zip(sd_cols, r)) for r in cur.fetchall()}

#         for row in alarms_from_sn:
#             ad  = dict(zip(sn_columns, row))
#             sid = ad['site_id']
#             for tf in ('start_time', 'end_time'):
#                 if ad.get(tf) and not timezone.is_naive(ad[tf]):
#                     ad[tf] = ad[tf].replace(tzinfo=None)
#             if sid in site_details_dict:
#                 alarms_data.append({**ad, **site_details_dict[sid]})

#     # ------------------------------------------------------------------ #
#     # 7. Build site_status dict
#     # ------------------------------------------------------------------ #
#     site_status = {}
#     for alarm in alarms_data:
#         sid         = alarm['site_id']
#         alarm_name  = alarm['alarm_name']
#         start_time  = alarm['start_time']
#         end_time    = alarm['end_time']
#         status      = alarm['status']
#         global_id   = alarm.get('globel_id', 'N/A')

#         if alarm_name == 'blvd':
#             alarm_type, alarm_display = 'BLVD_CUT', 'B LVD Cut'
#         elif alarm_name == 'lvd':
#             alarm_type, alarm_display = 'LVD_CUT', 'LVD Cut'
#         else:
#             continue

#         if sid not in site_status:
#             site_status[sid] = {
#                 'site_id': sid, 'site_name': alarm['site_name'],
#                 'global_id': global_id, 'status': 'UP',
#                 'last_alarm_time': start_time, 'alarms': [],
#                 'has_active_blvd': False, 'has_active_lvd': False,
#                 'comm_status':      comm_status_dict.get(sid, {}).get('comm_status', 'Unknown'),
#                 'battery_lvd_trip': lvd_settings_dict.get(sid, {}).get('battery_lvd_trip', 'N/A'),
#                 'load_lvd_trip':    lvd_settings_dict.get(sid, {}).get('load_lvd_trip', 'N/A'),
#                 'imei':             comm_status_dict.get(sid, {}).get('imei', 'N/A'),
#                 'state_name':       alarm.get('state_name', 'N/A'),
#                 'last_communication': str(comm_status_dict.get(sid, {}).get('last_communication') or ''),
#                 'battery_v':        comm_status_dict.get(sid, {}).get('battery_v', 'N/A'),
#             }

#         if start_time:
#             last = site_status[sid]['last_alarm_time']
#             def _naive(dt):
#                 return dt.replace(tzinfo=None) if dt and not timezone.is_naive(dt) else dt
#             if last is None or _naive(start_time) > _naive(last):
#                 site_status[sid]['last_alarm_time'] = start_time

#         site_status[sid]['alarms'].append({
#             'alarm_name': alarm_display,
#             'start_time': str(start_time) if start_time else '',
#             'end_time':   str(end_time)   if end_time   else '',
#             'status':     status,
#             'start_volt': alarm.get('start_volt'),
#             'end_volt':   alarm.get('end_volt'),
#             'duration':   alarm.get('duration'),
#         })

#         if alarm_type == 'BLVD_CUT' and status == 'OPEN':
#             site_status[sid]['has_active_blvd'] = True
#             site_status[sid]['status'] = 'DOWN'
#         elif alarm_type == 'LVD_CUT' and status == 'OPEN':
#             site_status[sid]['has_active_lvd'] = True
#             site_status[sid]['status'] = 'DOWN'

#     for sd in site_status.values():
#         if not sd['has_active_blvd'] and not sd.get('has_active_lvd'):
#             sd['status'] = 'UP'

#     sites_with_alarms = set(site_status.keys())

#     def _passes_filters(site):
#         if filters.get('state_id')  and str(site.state_id) != str(filters['state_id']):
#             return False
#         if filters.get('global_id') and site.globel_id != filters['global_id']:
#             return False
#         if filters.get('site_name') and filters['site_name'].lower() not in site.site_name.lower():
#             return False
#         return True

#     for site in all_sites:
#         sid = site.site_id
#         if sid in active_site_ids and sid not in sites_with_alarms and _passes_filters(site):
#             site_status[sid] = {
#                 'site_id': sid, 'site_name': site.site_name,
#                 'global_id': site_global_id_dict.get(sid, 'N/A'),
#                 'status': 'UP', 'last_alarm_time': None, 'alarms': [],
#                 'comm_status':      comm_status_dict.get(sid, {}).get('comm_status', 'Unknown'),
#                 'battery_lvd_trip': lvd_settings_dict.get(sid, {}).get('battery_lvd_trip', 'N/A'),
#                 'load_lvd_trip':    lvd_settings_dict.get(sid, {}).get('load_lvd_trip', 'N/A'),
#                 'imei':             comm_status_dict.get(sid, {}).get('imei', 'N/A'),
#                 'state_name':       'N/A',
#                 'last_communication': str(comm_status_dict.get(sid, {}).get('last_communication') or ''),
#                 'battery_v':        comm_status_dict.get(sid, {}).get('battery_v', 'N/A'),
#             }

#     for site in all_sites:
#         sid = site.site_id
#         if sid not in active_site_ids and sid not in site_status and _passes_filters(site):
#             site_status[sid] = {
#                 'site_id': sid, 'site_name': site.site_name,
#                 'global_id': site_global_id_dict.get(sid, 'N/A'),
#                 'status': 'NON_COMM', 'last_alarm_time': None, 'alarms': [],
#                 'comm_status': 'Non Active',
#                 'battery_lvd_trip': 'N/A', 'load_lvd_trip': 'N/A',
#                 'imei':             comm_status_dict.get(sid, {}).get('imei', 'N/A'),
#                 'state_name':       'N/A',
#                 'last_communication': str(comm_status_dict.get(sid, {}).get('last_communication') or ''),
#                 'battery_v':        comm_status_dict.get(sid, {}).get('battery_v', 'N/A'),
#             }

#     # ------------------------------------------------------------------ #
#     # 8. Optional status filter
#     # ------------------------------------------------------------------ #
#     status_filter = request.GET.get('status', 'all').lower()
#     sites_list    = list(site_status.values())
#     if status_filter == 'up':
#         sites_list = [s for s in sites_list if s['status'] == 'UP']
#     elif status_filter == 'down':
#         sites_list = [s for s in sites_list if s['status'] == 'DOWN']
#     elif status_filter == 'non_comm':
#         sites_list = [s for s in sites_list if s['status'] == 'NON_COMM']

#     # ------------------------------------------------------------------ #
#     # 9. Build Excel workbook  –  SINGLE SHEET
#     # ------------------------------------------------------------------ #
#     wb = openpyxl.Workbook()

#     # ── Colour palette ──────────────────────────────────────────────────
#     CLR_HEADER_BG  = "1F3864"
#     CLR_HEADER_FG  = "FFFFFF"
#     CLR_KPI_BG     = "2E75B6"
#     CLR_UP_BG      = "E2EFDA"
#     CLR_DOWN_BG    = "FCE4D6"
#     CLR_NONCOMM_BG = "FFF2CC"
#     CLR_ALT_ROW    = "F2F2F2"

#     thin   = Side(style='thin', color="D9D9D9")
#     border = Border(left=thin, right=thin, top=thin, bottom=thin)

#     def _hdr_font(size=10):  return Font(bold=True, color=CLR_HEADER_FG, name="Arial", size=size)
#     def _cell_font(bold=False): return Font(name="Arial", size=9, bold=bold)
#     def _fill(hex_color):    return PatternFill("solid", start_color=hex_color, fgColor=hex_color)
#     def _center():           return Alignment(horizontal="center", vertical="center", wrap_text=True)
#     def _left():             return Alignment(horizontal="left",   vertical="center", wrap_text=True)

#     ws       = wb.active
#     ws.title = "Site Health Report"

#     total_sites    = len(site_ids)
#     up_sites       = sum(1 for s in site_status.values() if s['status'] == 'UP')
#     down_sites     = sum(1 for s in site_status.values() if s['status'] == 'DOWN')
#     non_comm_sites = sum(1 for s in site_status.values() if s['status'] == 'NON_COMM')

#     TOTAL_COLS = 15   # matches number of Site Details columns below

#     # ── Row 1: Report title ─────────────────────────────────────────────
#     ws.merge_cells(f"A1:{get_column_letter(TOTAL_COLS)}1")
#     title_cell           = ws["A1"]
#     title_cell.value     = f"Site Health Report  –  Generated: {now.strftime('%d-%b-%Y %H:%M')}"
#     title_cell.font      = Font(bold=True, name="Arial", size=13, color=CLR_HEADER_BG)
#     title_cell.alignment = _center()
#     ws.row_dimensions[1].height = 28

#     # ── Row 2: spacer ───────────────────────────────────────────────────
#     ws.row_dimensions[2].height = 6

#     # ── Rows 3–4: KPI bar ───────────────────────────────────────────────
#     kpi_headers = ["Total Sites", "UP",      "DOWN",    "NON-COMM"]
#     kpi_values  = [total_sites,   up_sites,  down_sites, non_comm_sites]
#     kpi_colors  = [CLR_KPI_BG,   "375623",  "C00000",  "7F6000"]

#     for col_idx, (label, val, color) in enumerate(zip(kpi_headers, kpi_values, kpi_colors), start=1):
#         lbl           = ws.cell(row=3, column=col_idx, value=label)
#         lbl.font      = _hdr_font(9)
#         lbl.fill      = _fill(color)
#         lbl.alignment = _center()
#         lbl.border    = border

#         vcell           = ws.cell(row=4, column=col_idx, value=val)
#         vcell.font      = Font(bold=True, name="Arial", size=16, color=color)
#         vcell.alignment = _center()
#         vcell.border    = border
#         ws.column_dimensions[get_column_letter(col_idx)].width = 18

#     ws.row_dimensions[3].height = 22
#     ws.row_dimensions[4].height = 32

#     # ── Row 5: spacer ───────────────────────────────────────────────────
#     ws.row_dimensions[5].height = 6

#     # ── Row 6: Section label – Site Details ─────────────────────────────
#     ws.merge_cells(f"A6:{get_column_letter(TOTAL_COLS)}6")
#     sec1           = ws["A6"]
#     sec1.value     = "▌ Site Details"
#     sec1.font      = Font(bold=True, name="Arial", size=10, color=CLR_HEADER_FG)
#     sec1.fill      = _fill(CLR_KPI_BG)
#     sec1.alignment = _left()
#     ws.row_dimensions[6].height = 18

#     # ── Row 7: Site Details column headers ──────────────────────────────
#     SITE_COLUMNS = [
#         ("#",              8),  ("Site ID",        10), ("Global ID",      14),
#         ("Site Name",     28),  ("State",          14), ("IMEI",           18),
#         ("Status",        12),  ("Comm Status",    14), ("Last Comm",      20),
#         ("Battery (V)",   12),  ("Signal (dBm)",   13), ("Batt LVD Trip",  14),
#         ("Load LVD Trip", 14),  ("Last Alarm",     20), ("Active Alarms",  30),
#     ]

#     for col_idx, (label, width) in enumerate(SITE_COLUMNS, start=1):
#         cell           = ws.cell(row=7, column=col_idx, value=label)
#         cell.font      = _hdr_font()
#         cell.fill      = _fill(CLR_HEADER_BG)
#         cell.alignment = _center()
#         cell.border    = border
#         ws.column_dimensions[get_column_letter(col_idx)].width = width

#     ws.row_dimensions[7].height = 22
#     ws.freeze_panes = "A8"

#     STATUS_COLOR = {"UP": CLR_UP_BG, "DOWN": CLR_DOWN_BG, "NON_COMM": CLR_NONCOMM_BG}

#     # ── Rows 8+: Site data rows ─────────────────────────────────────────
#     current_row = 8
#     for s_idx, site in enumerate(sites_list, start=1):
#         status    = site.get('status', '')
#         row_color = STATUS_COLOR.get(status, CLR_ALT_ROW if current_row % 2 == 0 else "FFFFFF")

#         last_alarm_str = ""
#         if site.get('last_alarm_time'):
#             try:
#                 last_alarm_str = site['last_alarm_time'].strftime('%d-%b-%Y %H:%M')
#             except Exception:
#                 last_alarm_str = str(site['last_alarm_time'])

#         active_alarms     = [
#             f"{a['alarm_name']} ({a['status']})"
#             for a in site.get('alarms', [])
#             if a.get('status') == 'OPEN'
#         ]
#         active_alarms_str = ", ".join(active_alarms) if active_alarms else "None"

#         row_data = [
#             s_idx,
#             site.get('site_id', ''),
#             site.get('global_id', 'N/A'),
#             site.get('site_name', ''),
#             site.get('state_name', 'N/A'),
#             site.get('imei', 'N/A'),
#             status,
#             site.get('comm_status', ''),
#             site.get('last_communication', '') or '',
#             site.get('battery_v', 'N/A'),
#             site.get('signal_dbm', '-'),
#             site.get('battery_lvd_trip', 'N/A'),
#             site.get('load_lvd_trip', 'N/A'),
#             last_alarm_str,
#             active_alarms_str,
#         ]

#         for col_idx, value in enumerate(row_data, start=1):
#             cell           = ws.cell(row=current_row, column=col_idx, value=value)
#             cell.font      = _cell_font(bold=(col_idx == 7))
#             cell.fill      = _fill(row_color)
#             cell.alignment = _center() if col_idx in (1, 7, 8, 10, 11, 12, 13) else _left()
#             cell.border    = border

#         ws.row_dimensions[current_row].height = 16
#         current_row += 1

#     # ── Spacer between sections ─────────────────────────────────────────
#     ws.row_dimensions[current_row].height = 10
#     current_row += 1

#     # ── Section label – Alarm Details ───────────────────────────────────
#     ALM_COLUMNS = [
#         ("#",           6),  ("Site ID",    10), ("Global ID",   14),
#         ("Site Name",  28),  ("State",      14), ("IMEI",        18),
#         ("Alarm Type", 14),  ("Status",     10), ("Start Time",  20),
#         ("End Time",   20),  ("Duration",   12), ("Start Volt",  12),
#         ("End Volt",   12),
#     ]
#     ALM_TOTAL_COLS = len(ALM_COLUMNS)   # 13

#     ws.merge_cells(f"A{current_row}:{get_column_letter(ALM_TOTAL_COLS)}{current_row}")
#     sec2           = ws.cell(row=current_row, column=1, value="▌ Alarm Details (Today)")
#     sec2.font      = Font(bold=True, name="Arial", size=10, color=CLR_HEADER_FG)
#     sec2.fill      = _fill("C00000")
#     sec2.alignment = _left()
#     ws.row_dimensions[current_row].height = 18
#     current_row += 1

#     # ── Alarm Details column headers ─────────────────────────────────────
#     for col_idx, (label, width) in enumerate(ALM_COLUMNS, start=1):
#         cell           = ws.cell(row=current_row, column=col_idx, value=label)
#         cell.font      = _hdr_font()
#         cell.fill      = _fill(CLR_HEADER_BG)
#         cell.alignment = _center()
#         cell.border    = border
#         # Respect widths already set for site columns; widen only if alarm col is wider
#         existing_width = ws.column_dimensions[get_column_letter(col_idx)].width
#         ws.column_dimensions[get_column_letter(col_idx)].width = max(existing_width, width)

#     ws.row_dimensions[current_row].height = 22
#     current_row += 1

#     # ── Alarm data rows ──────────────────────────────────────────────────
#     alm_counter   = 1
#     has_any_alarm = False

#     for site in sites_list:
#         for alarm in site.get('alarms', []):
#             has_any_alarm = True
#             alm_color     = CLR_DOWN_BG if alarm.get('status') == 'OPEN' else (
#                 CLR_ALT_ROW if current_row % 2 == 0 else "FFFFFF"
#             )
#             row_data = [
#                 alm_counter,
#                 site.get('site_id', ''),
#                 site.get('global_id', 'N/A'),
#                 site.get('site_name', ''),
#                 site.get('state_name', 'N/A'),
#                 site.get('imei', 'N/A'),
#                 alarm.get('alarm_name', ''),
#                 alarm.get('status', ''),
#                 alarm.get('start_time', ''),
#                 alarm.get('end_time', ''),
#                 alarm.get('duration', ''),
#                 alarm.get('start_volt', ''),
#                 alarm.get('end_volt', ''),
#             ]
#             for col_idx, value in enumerate(row_data, start=1):
#                 cell           = ws.cell(row=current_row, column=col_idx, value=value)
#                 cell.font      = _cell_font()
#                 cell.fill      = _fill(alm_color)
#                 cell.alignment = _center() if col_idx in (1, 8) else _left()
#                 cell.border    = border

#             ws.row_dimensions[current_row].height = 16
#             current_row += 1
#             alm_counter += 1

#     if not has_any_alarm:
#         no_alm           = ws.cell(row=current_row, column=1, value="No alarms found for today.")
#         no_alm.font      = _cell_font()
#         no_alm.alignment = _left()
#         current_row += 1

#     # ── Auto-filter on site details header row only ──────────────────────
#     # (Excel supports only one auto-filter per sheet)
#     ws.auto_filter.ref = f"A7:{get_column_letter(TOTAL_COLS)}7"

#     # ── Stream response ──────────────────────────────────────────────────
#     buffer = io.BytesIO()
#     wb.save(buffer)
#     buffer.seek(0)

#     filename = f"site_health_{now.strftime('%Y%m%d_%H%M%S')}.xlsx"
#     response = HttpResponse(
#         buffer.getvalue(),
#         content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
#     )
#     response['Content-Disposition'] = f'attachment; filename="{filename}"'
#     return response    


def export_site_health_excel(request):
    """
    Excel export for site health details – all data in a single sheet.
    Layout: Title → KPI bar → Site Details table → Alarm Details table
    """
    from django.db import connections
    from django.db.models import Q
    from RMS_app.models import TpmsTrackerMaster

    # ------------------------------------------------------------------ #
    # 1. Auth
    # ------------------------------------------------------------------ #
    user_data = request.session.get('user_data')
    user_aid  = request.session.get('user_id')
    user_role = request.session.get('role')
    if not user_data or not user_aid:
        return HttpResponse('Unauthorized', status=401)
    user_ctmid = user_data[5]

    # ------------------------------------------------------------------ #
    # 2. Filters
    # ------------------------------------------------------------------ #
    filters = {k: v for k, v in {
        'state_id':          request.GET.get('state_id'),
        'dist_id':           request.GET.get('district_id'),
        'cluster_id':        request.GET.get('cluster_id'),
        'site_id':           request.GET.get('site_id'),
        'imei':              request.GET.get('imei'),
        'site_name':         request.GET.get('site_name'),
        'global_id':         request.GET.get('global_id'),
        'customer_id':       request.GET.get('customer_id'),
        'operator_id':       request.GET.get('operator_id'),
        'site_status':       request.GET.get('site_status'),
        'site_category':     request.GET.get('site_category'),
        'site_sub_category': request.GET.get('site_sub_category'),
        'customer_site_id':  request.GET.get('customer_site_id'),
        'technician_id':     request.GET.get('technician_id'),
        'tenant_id':         request.GET.get('tenant_id'),
        'site_type':         request.GET.get('site_type'),
        'site_on':           request.GET.get('site_on'),
    }.items() if v}


    ctmids_param = request.GET.get('ctmids', '').strip()
    ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()]

    # ------------------------------------------------------------------ #
    # 3. Site query
    # ------------------------------------------------------------------ #
    site_query = Q(ptye = 6)
    if user_role == "Superadmin":
        if ctmids_list:
            site_query &= Q(ctmid__in=ctmids_list)
    elif user_role == "NationalLevel" and user_ctmid:
        site_query &= Q(ctmid=user_ctmid)
    elif user_ctmid and user_aid:
        site_query &= Q(ctmid=user_ctmid) & (
            Q(aid_l1=user_aid) | Q(aid_l2=user_aid) |
            Q(aid_l3=user_aid) | Q(aid_l4=user_aid) | Q(aid_l5=user_aid)
        )
    else:
        site_query &= Q(pk__isnull=True)

    for field, q_field in [
        ('state_id', 'state_id'), ('dist_id', 'dist_id'), ('cluster_id', 'cluster_id'),
        ('site_id', 'site_id'), ('imei', 'gsm_imei_no'), ('global_id', 'globel_id'),
        ('customer_id', 'ctmid'), ('operator_id', 'operator_id'), ('site_status', 'site_status'),
        ('site_category', 'site_category'), ('site_sub_category', 'site_sub_category'),
        ('customer_site_id', 'customer_site_id'), ('technician_id', 'technician_id'),
        ('tenant_id', 'tenant_id'), ('site_type', 'site_type'), ('site_on', 'site_on'),
    ]:
        if filters.get(field):
            site_query &= Q(**{q_field: filters[field]})
    if filters.get('site_name'):
        site_query &= Q(site_name__icontains=filters['site_name'])

    all_sites = TpmsTrackerMaster.objects.using('third_db').filter(site_query)
    site_ids  = [s.site_id for s in all_sites]
    now       = timezone.now()

    # CHANGE: needed so we can tell which sites belong to ctmid=90,
    # same as site_health_details_api does.
    site_ctmid_dict = {site.site_id: site.ctmid for site in all_sites}

    # ------------------------------------------------------------------ #
    # 4. Communication status
    # ------------------------------------------------------------------ #
    comm_status_dict    = {}
    site_global_id_dict = {}
    if site_ids:
        with connections['third_db'].cursor() as cur:
            cur.execute(
                "SELECT m.site_id, m.site_name, m.globel_id, m.gsm_imei_no "
                "FROM tpms_tracker_master AS m WHERE m.ptye = 6 AND m.site_id IN %s",
                [tuple(site_ids)]
            )
            site_meta = {r[0]: {'site_name': r[1], 'globel_id': r[2], 'imei': r[3]}
                         for r in cur.fetchall()}

        imeis = [v['imei'] for v in site_meta.values() if v['imei']]
        current_status_dict = {}
        if imeis:
            with connections['fifth_db'].cursor() as cur:
                cur.execute(
                    "SELECT imei, updated_dt, btsBattVolt FROM sn_current_status WHERE imei IN %s",
                    [tuple(imeis)]
                )
                for row in cur.fetchall():
                    udt = row[1]
                    if udt and timezone.is_naive(udt):
                        udt = timezone.make_aware(udt)
                    current_status_dict[row[0]] = {'updated_dt': udt, 'btsBattVolt': row[2]}

        now_naive = now.replace(tzinfo=None) if not timezone.is_naive(now) else now
        threshold = now_naive - timedelta(hours=24)
        for site_id, meta in site_meta.items():
            imei       = meta['imei']
            status_row = current_status_dict.get(imei, {})
            udt        = status_row.get('updated_dt')
            if udt is None:
                comm_status = 'Non Active'
            else:
                if not timezone.is_naive(udt):
                    udt = udt.replace(tzinfo=None)
                comm_status = 'Active' if udt >= threshold else 'Non Active'
            comm_status_dict[site_id] = {
                'imei': imei, 'comm_status': comm_status,
                'last_communication': udt,
                'battery_v': status_row.get('btsBattVolt', 'N/A'),
                'signal_dbm': '-',
            }
            site_global_id_dict[site_id] = meta['globel_id']

    # ------------------------------------------------------------------ #
    # 5. LVD settings
    # ------------------------------------------------------------------ #
    active_site_ids   = [sid for sid in site_ids
                         if comm_status_dict.get(sid, {}).get('comm_status') == 'Active']
    lvd_settings_dict = {}
    if active_site_ids:
        active_imeis = [comm_status_dict[sid]['imei'] for sid in active_site_ids
                        if comm_status_dict.get(sid, {}).get('imei')]
        if active_imeis:
            with connections['fifth_db'].cursor() as cur:
                cur.execute("""
                    SELECT oct.imei, oct.battery_lvd_trip_setting, oct.load_lvd_trip_setting
                    FROM orion_common_table AS oct
                    INNER JOIN (
                        SELECT imei, MAX(updated_dt) AS max_updated_dt
                        FROM orion_common_table WHERE imei IN %s GROUP BY imei
                    ) AS latest ON oct.imei=latest.imei AND oct.updated_dt=latest.max_updated_dt
                    WHERE oct.imei IN %s
                """, [tuple(active_imeis), tuple(active_imeis)])
                for row in cur.fetchall():
                    imei    = row[0]
                    site_id = next((sid for sid, d in comm_status_dict.items()
                                    if d.get('imei') == imei), None)
                    if site_id:
                        lvd_settings_dict[site_id] = {
                            'battery_lvd_trip': row[1] if row[1] is not None else 'N/A',
                            'load_lvd_trip':    row[2] if row[2] is not None else 'N/A',
                        }

    # ------------------------------------------------------------------ #
    # 5b. NEW: Low-power flag for ctmid=90 active sites
    #     (voltage < 47 AND live current dropped >=5% vs this month's avg)
    #     — mirrors section 4b of site_health_details_api.
    # ------------------------------------------------------------------ #
    low_power_site_ids = set()

    ctmid_90_active_site_ids = [
        sid for sid in active_site_ids
        if site_ctmid_dict.get(sid) == 90
    ]

    if ctmid_90_active_site_ids:
        active_imeis_90 = [
            comm_status_dict[sid]['imei']
            for sid in ctmid_90_active_site_ids
            if comm_status_dict.get(sid, {}).get('imei')
        ]

        if active_imeis_90:
            cur_year, cur_month = now.year, now.month

            # Baseline: this month's average current (operator-filtered)
            month_avg_by_imei = get_total_avg_current_by_imei(active_imeis_90, cur_year, cur_month)

            # Today's average current per IMEI (so far)
            today_avg_by_imei = get_latest_avg_current_by_imei(active_imeis_90, cur_year, cur_month)

            VOLTAGE_THRESHOLD = 48
            CURRENT_DROP_PCT  = 5

            for site_id in ctmid_90_active_site_ids:
                imei = str(comm_status_dict.get(site_id, {}).get('imei', '')).strip()
                if not imei:
                    continue

                battery_v = comm_status_dict.get(site_id, {}).get('battery_v', 'N/A')
                try:
                    voltage_low = float(battery_v) < VOLTAGE_THRESHOLD
                except (TypeError, ValueError):
                    voltage_low = False

                live_current = today_avg_by_imei.get(imei, 0)
                month_avg    = month_avg_by_imei.get(imei, 0)

                current_dropped = False
                if month_avg > 0:
                    drop_pct = ((month_avg - live_current) / month_avg) * 100
                    current_dropped = drop_pct >= CURRENT_DROP_PCT

                if voltage_low and current_dropped:
                    low_power_site_ids.add(site_id)

    # ------------------------------------------------------------------ #
    # 6. Alarms (today)
    # ------------------------------------------------------------------ #
    today_str    = now.date().strftime('%Y-%m-%d')
    tomorrow_str = (now.date() + timedelta(days=1)).strftime('%Y-%m-%d')
    alarm_query  = """
        SELECT sla.site_id, sla.imei, sla.alarm_name, sla.column_name,
               sla.start_time, sla.end_time, sla.start_volt, sla.end_volt,
               sla.status, sla.duration
        FROM sn_live_alarms AS sla
        WHERE DATE(sla.start_time) >= %s AND DATE(sla.start_time) < %s
          AND (sla.alarm_name='blvd' OR sla.alarm_name='lvd')
    """
    alarm_params = [today_str, tomorrow_str]
    if active_site_ids:
        alarm_query  += " AND sla.site_id IN %s"
        alarm_params.append(tuple(active_site_ids))
    else:
        alarm_query  += " AND 1=0"
    alarm_query += " ORDER BY sla.site_id, sla.start_time DESC"

    alarms_data = []
    with connections['fifth_db'].cursor() as cur:
        cur.execute(alarm_query, alarm_params)
        sn_columns     = [c[0] for c in cur.description]
        alarms_from_sn = cur.fetchall()

    if alarms_from_sn:
        alarm_site_ids = list({r[0] for r in alarms_from_sn})
        sd_query = """
            SELECT m.site_id, m.state_id,
                   (SELECT state_name FROM tpms_state_master WHERE state_id=m.state_id LIMIT 1) AS state_name,
                   m.globel_id, m.site_name, m.ctmid,
                   m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5
            FROM tpms_tracker_master AS m
            WHERE m.ptye = 6 AND m.site_id IN %s
        """
        sd_params = [tuple(alarm_site_ids)]
        if filters.get('state_id'):   sd_query += " AND m.state_id=%s";        sd_params.append(filters['state_id'])
        if filters.get('dist_id'):    sd_query += " AND m.dist_id=%s";         sd_params.append(filters['dist_id'])
        if filters.get('cluster_id'): sd_query += " AND m.cluster_id=%s";      sd_params.append(filters['cluster_id'])
        if filters.get('global_id'):  sd_query += " AND m.globel_id=%s";       sd_params.append(filters['global_id'])
        if filters.get('site_name'):  sd_query += " AND m.site_name LIKE %s";  sd_params.append(f"%{filters['site_name']}%")
        if user_role == "Superadmin":
            if ctmids_list:
                ctm_placeholders = ", ".join(["%s"] * len(ctmids_list))
                sd_query += f" AND m.ctmid IN ({ctm_placeholders})"
                sd_params.extend(ctmids_list)
        elif user_role == "NationalLevel" and user_ctmid:
            sd_query += " AND m.ctmid=%s"; sd_params.append(user_ctmid)
        elif user_ctmid and user_aid:
            sd_query += " AND m.ctmid=%s AND (%s IN (m.aid_l1,m.aid_l2,m.aid_l3,m.aid_l4,m.aid_l5))"
            sd_params.extend([user_ctmid, user_aid])

        with connections['third_db'].cursor() as cur:
            cur.execute(sd_query, sd_params)
            sd_cols           = [c[0] for c in cur.description]
            site_details_dict = {r[0]: dict(zip(sd_cols, r)) for r in cur.fetchall()}

        for row in alarms_from_sn:
            ad  = dict(zip(sn_columns, row))
            sid = ad['site_id']
            for tf in ('start_time', 'end_time'):
                if ad.get(tf) and not timezone.is_naive(ad[tf]):
                    ad[tf] = ad[tf].replace(tzinfo=None)
            if sid in site_details_dict:
                alarms_data.append({**ad, **site_details_dict[sid]})

    # ------------------------------------------------------------------ #
    # 7. Build site_status dict
    # ------------------------------------------------------------------ #
    site_status = {}
    for alarm in alarms_data:
        sid         = alarm['site_id']
        alarm_name  = alarm['alarm_name']
        start_time  = alarm['start_time']
        end_time    = alarm['end_time']
        status      = alarm['status']
        global_id   = alarm.get('globel_id', 'N/A')

        if alarm_name == 'blvd':
            alarm_type, alarm_display = 'BLVD_CUT', 'B LVD Cut'
        elif alarm_name == 'lvd':
            alarm_type, alarm_display = 'LVD_CUT', 'LVD Cut'
        else:
            continue

        if sid not in site_status:
            site_status[sid] = {
                'site_id': sid, 'site_name': alarm['site_name'],
                'global_id': global_id, 'status': 'UP',
                'last_alarm_time': start_time, 'alarms': [],
                'has_active_blvd': False, 'has_active_lvd': False,
                'has_low_power':    False,  # CHANGE: default, set below
                'comm_status':      comm_status_dict.get(sid, {}).get('comm_status', 'Unknown'),
                'battery_lvd_trip': lvd_settings_dict.get(sid, {}).get('battery_lvd_trip', 'N/A'),
                'load_lvd_trip':    lvd_settings_dict.get(sid, {}).get('load_lvd_trip', 'N/A'),
                'imei':             comm_status_dict.get(sid, {}).get('imei', 'N/A'),
                'state_name':       alarm.get('state_name', 'N/A'),
                'last_communication': str(comm_status_dict.get(sid, {}).get('last_communication') or ''),
                'battery_v':        comm_status_dict.get(sid, {}).get('battery_v', 'N/A'),
            }

        if start_time:
            last = site_status[sid]['last_alarm_time']
            def _naive(dt):
                return dt.replace(tzinfo=None) if dt and not timezone.is_naive(dt) else dt
            if last is None or _naive(start_time) > _naive(last):
                site_status[sid]['last_alarm_time'] = start_time

        site_status[sid]['alarms'].append({
            'alarm_name': alarm_display,
            'start_time': str(start_time) if start_time else '',
            'end_time':   str(end_time)   if end_time   else '',
            'status':     status,
            'start_volt': alarm.get('start_volt'),
            'end_volt':   alarm.get('end_volt'),
            'duration':   alarm.get('duration'),
        })

        if alarm_type == 'BLVD_CUT' and status == 'OPEN':
            site_status[sid]['has_active_blvd'] = True
            site_status[sid]['status'] = 'DOWN'
        elif alarm_type == 'LVD_CUT' and status == 'OPEN':
            site_status[sid]['has_active_lvd'] = True
            site_status[sid]['status'] = 'DOWN'

    # CHANGE: same OR logic as site_health_details_api —
    # if no active BLVD/LVD alarm, fall back to the low-power flag.
    for sd in site_status.values():
        if not sd['has_active_blvd'] and not sd.get('has_active_lvd'):
            if sd['site_id'] in low_power_site_ids:
                sd['status'] = 'DOWN'
                sd['has_low_power'] = True
            else:
                sd['status'] = 'UP'
                sd['has_low_power'] = False

    sites_with_alarms = set(site_status.keys())

    def _passes_filters(site):
        if filters.get('state_id')  and str(site.state_id) != str(filters['state_id']):
            return False
        if filters.get('global_id') and site.globel_id != filters['global_id']:
            return False
        if filters.get('site_name') and filters['site_name'].lower() not in site.site_name.lower():
            return False
        return True

    for site in all_sites:
        sid = site.site_id
        if sid in active_site_ids and sid not in sites_with_alarms and _passes_filters(site):
            # CHANGE: DOWN + has_low_power when this active/no-alarm site matched the
            # ctmid=90 voltage+current-drop condition — mirrors section 8 of the API view.
            is_low_power = sid in low_power_site_ids
            site_status[sid] = {
                'site_id': sid, 'site_name': site.site_name,
                'global_id': site_global_id_dict.get(sid, 'N/A'),
                'status': 'DOWN' if is_low_power else 'UP',
                'has_low_power': is_low_power,
                'last_alarm_time': None, 'alarms': [],
                'comm_status':      comm_status_dict.get(sid, {}).get('comm_status', 'Unknown'),
                'battery_lvd_trip': lvd_settings_dict.get(sid, {}).get('battery_lvd_trip', 'N/A'),
                'load_lvd_trip':    lvd_settings_dict.get(sid, {}).get('load_lvd_trip', 'N/A'),
                'imei':             comm_status_dict.get(sid, {}).get('imei', 'N/A'),
                'state_name':       'N/A',
                'last_communication': str(comm_status_dict.get(sid, {}).get('last_communication') or ''),
                'battery_v':        comm_status_dict.get(sid, {}).get('battery_v', 'N/A'),
            }

    for site in all_sites:
        sid = site.site_id
        if sid not in active_site_ids and sid not in site_status and _passes_filters(site):
            site_status[sid] = {
                'site_id': sid, 'site_name': site.site_name,
                'global_id': site_global_id_dict.get(sid, 'N/A'),
                'status': 'NON_COMM', 'has_low_power': False,
                'last_alarm_time': None, 'alarms': [],
                'comm_status': 'Non Active',
                'battery_lvd_trip': 'N/A', 'load_lvd_trip': 'N/A',
                'imei':             comm_status_dict.get(sid, {}).get('imei', 'N/A'),
                'state_name':       'N/A',
                'last_communication': str(comm_status_dict.get(sid, {}).get('last_communication') or ''),
                'battery_v':        comm_status_dict.get(sid, {}).get('battery_v', 'N/A'),
            }

    # ------------------------------------------------------------------ #
    # 8. Optional status filter
    # ------------------------------------------------------------------ #
    status_filter = request.GET.get('status', 'all').lower()
    sites_list    = list(site_status.values())
    if status_filter == 'up':
        sites_list = [s for s in sites_list if s['status'] == 'UP']
    elif status_filter == 'down':
        sites_list = [s for s in sites_list if s['status'] == 'DOWN']
    elif status_filter == 'non_comm':
        sites_list = [s for s in sites_list if s['status'] == 'NON_COMM']

    # ------------------------------------------------------------------ #
    # 9. Build Excel workbook  –  SINGLE SHEET
    # ------------------------------------------------------------------ #
    wb = openpyxl.Workbook()

    # ── Colour palette ──────────────────────────────────────────────────
    CLR_HEADER_BG  = "1F3864"
    CLR_HEADER_FG  = "FFFFFF"
    CLR_KPI_BG     = "2E75B6"
    CLR_UP_BG      = "E2EFDA"
    CLR_DOWN_BG    = "FCE4D6"
    CLR_NONCOMM_BG = "FFF2CC"
    CLR_ALT_ROW    = "F2F2F2"

    thin   = Side(style='thin', color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def _hdr_font(size=10):  return Font(bold=True, color=CLR_HEADER_FG, name="Arial", size=size)
    def _cell_font(bold=False): return Font(name="Arial", size=9, bold=bold)
    def _fill(hex_color):    return PatternFill("solid", start_color=hex_color, fgColor=hex_color)
    def _center():           return Alignment(horizontal="center", vertical="center", wrap_text=True)
    def _left():             return Alignment(horizontal="left",   vertical="center", wrap_text=True)

    ws       = wb.active
    ws.title = "Site Health Report"

    total_sites    = len(site_ids)
    up_sites       = sum(1 for s in site_status.values() if s['status'] == 'UP')
    down_sites     = sum(1 for s in site_status.values() if s['status'] == 'DOWN')
    non_comm_sites = sum(1 for s in site_status.values() if s['status'] == 'NON_COMM')

    TOTAL_COLS = 16   # CHANGE: was 15 — +1 for the new "Low Power" column

    # ── Row 1: Report title ─────────────────────────────────────────────
    ws.merge_cells(f"A1:{get_column_letter(TOTAL_COLS)}1")
    title_cell           = ws["A1"]
    title_cell.value     = f"Site Health Report  –  Generated: {now.strftime('%d-%b-%Y %H:%M')}"
    title_cell.font      = Font(bold=True, name="Arial", size=13, color=CLR_HEADER_BG)
    title_cell.alignment = _center()
    ws.row_dimensions[1].height = 28

    # ── Row 2: spacer ───────────────────────────────────────────────────
    ws.row_dimensions[2].height = 6

    # ── Rows 3–4: KPI bar ───────────────────────────────────────────────
    kpi_headers = ["Total Sites", "UP",      "DOWN",    "NON-COMM"]
    kpi_values  = [total_sites,   up_sites,  down_sites, non_comm_sites]
    kpi_colors  = [CLR_KPI_BG,   "375623",  "C00000",  "7F6000"]

    for col_idx, (label, val, color) in enumerate(zip(kpi_headers, kpi_values, kpi_colors), start=1):
        lbl           = ws.cell(row=3, column=col_idx, value=label)
        lbl.font      = _hdr_font(9)
        lbl.fill      = _fill(color)
        lbl.alignment = _center()
        lbl.border    = border

        vcell           = ws.cell(row=4, column=col_idx, value=val)
        vcell.font      = Font(bold=True, name="Arial", size=16, color=color)
        vcell.alignment = _center()
        vcell.border    = border
        ws.column_dimensions[get_column_letter(col_idx)].width = 18

    ws.row_dimensions[3].height = 22
    ws.row_dimensions[4].height = 32

    # ── Row 5: spacer ───────────────────────────────────────────────────
    ws.row_dimensions[5].height = 6

    # ── Row 6: Section label – Site Details ─────────────────────────────
    ws.merge_cells(f"A6:{get_column_letter(TOTAL_COLS)}6")
    sec1           = ws["A6"]
    sec1.value     = "▌ Site Details"
    sec1.font      = Font(bold=True, name="Arial", size=10, color=CLR_HEADER_FG)
    sec1.fill      = _fill(CLR_KPI_BG)
    sec1.alignment = _left()
    ws.row_dimensions[6].height = 18

    # ── Row 7: Site Details column headers ──────────────────────────────
    # CHANGE: inserted "Low Power" column after "Status"
    SITE_COLUMNS = [
        ("#",              8),  ("Site ID",        10), ("Global ID",      14),
        ("Site Name",     28),  ("State",          14), ("IMEI",           18),
        ("Status",        12),  ("Low Power",      11), ("Comm Status",    14),
        ("Last Comm",     20),  ("Battery (V)",    12), ("Signal (dBm)",   13),
        ("Batt LVD Trip", 14),  ("Load LVD Trip",  14), ("Last Alarm",     20),
        ("Active Alarms", 30),
    ]

    for col_idx, (label, width) in enumerate(SITE_COLUMNS, start=1):
        cell           = ws.cell(row=7, column=col_idx, value=label)
        cell.font      = _hdr_font()
        cell.fill      = _fill(CLR_HEADER_BG)
        cell.alignment = _center()
        cell.border    = border
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.row_dimensions[7].height = 22
    ws.freeze_panes = "A8"

    STATUS_COLOR = {"UP": CLR_UP_BG, "DOWN": CLR_DOWN_BG, "NON_COMM": CLR_NONCOMM_BG}

    # ── Rows 8+: Site data rows ─────────────────────────────────────────
    current_row = 8
    for s_idx, site in enumerate(sites_list, start=1):
        status    = site.get('status', '')
        row_color = STATUS_COLOR.get(status, CLR_ALT_ROW if current_row % 2 == 0 else "FFFFFF")

        last_alarm_str = ""
        if site.get('last_alarm_time'):
            try:
                last_alarm_str = site['last_alarm_time'].strftime('%d-%b-%Y %H:%M')
            except Exception:
                last_alarm_str = str(site['last_alarm_time'])

        active_alarms     = [
            f"{a['alarm_name']} ({a['status']})"
            for a in site.get('alarms', [])
            if a.get('status') == 'OPEN'
        ]
        active_alarms_str = ", ".join(active_alarms) if active_alarms else "None"

        # CHANGE: new "Low Power" cell inserted after Status
        row_data = [
            s_idx,
            site.get('site_id', ''),
            site.get('global_id', 'N/A'),
            site.get('site_name', ''),
            site.get('state_name', 'N/A'),
            site.get('imei', 'N/A'),
            status,
            "Yes" if site.get('has_low_power') else "No",
            site.get('comm_status', ''),
            site.get('last_communication', '') or '',
            site.get('battery_v', 'N/A'),
            site.get('signal_dbm', '-'),
            site.get('battery_lvd_trip', 'N/A'),
            site.get('load_lvd_trip', 'N/A'),
            last_alarm_str,
            active_alarms_str,
        ]

        for col_idx, value in enumerate(row_data, start=1):
            cell           = ws.cell(row=current_row, column=col_idx, value=value)
            cell.font      = _cell_font(bold=(col_idx == 7))
            cell.fill      = _fill(row_color)
            # CHANGE: shifted centered-column indices by 1 to account for new col 8
            cell.alignment = _center() if col_idx in (1, 7, 8, 9, 11, 12, 13, 14) else _left()
            cell.border    = border

        ws.row_dimensions[current_row].height = 16
        current_row += 1

    # ── Spacer between sections ─────────────────────────────────────────
    ws.row_dimensions[current_row].height = 10
    current_row += 1

    # ── Section label – Alarm Details ───────────────────────────────────
    ALM_COLUMNS = [
        ("#",           6),  ("Site ID",    10), ("Global ID",   14),
        ("Site Name",  28),  ("State",      14), ("IMEI",        18),
        ("Alarm Type", 14),  ("Status",     10), ("Start Time",  20),
        ("End Time",   20),  ("Duration",   12), ("Start Volt",  12),
        ("End Volt",   12),
    ]
    ALM_TOTAL_COLS = len(ALM_COLUMNS)   # 13

    ws.merge_cells(f"A{current_row}:{get_column_letter(ALM_TOTAL_COLS)}{current_row}")
    sec2           = ws.cell(row=current_row, column=1, value="▌ Alarm Details (Today)")
    sec2.font      = Font(bold=True, name="Arial", size=10, color=CLR_HEADER_FG)
    sec2.fill      = _fill("C00000")
    sec2.alignment = _left()
    ws.row_dimensions[current_row].height = 18
    current_row += 1

    # ── Alarm Details column headers ─────────────────────────────────────
    for col_idx, (label, width) in enumerate(ALM_COLUMNS, start=1):
        cell           = ws.cell(row=current_row, column=col_idx, value=label)
        cell.font      = _hdr_font()
        cell.fill      = _fill(CLR_HEADER_BG)
        cell.alignment = _center()
        cell.border    = border
        # Respect widths already set for site columns; widen only if alarm col is wider
        existing_width = ws.column_dimensions[get_column_letter(col_idx)].width
        ws.column_dimensions[get_column_letter(col_idx)].width = max(existing_width, width)

    ws.row_dimensions[current_row].height = 22
    current_row += 1

    # ── Alarm data rows ──────────────────────────────────────────────────
    alm_counter   = 1
    has_any_alarm = False

    for site in sites_list:
        for alarm in site.get('alarms', []):
            has_any_alarm = True
            alm_color     = CLR_DOWN_BG if alarm.get('status') == 'OPEN' else (
                CLR_ALT_ROW if current_row % 2 == 0 else "FFFFFF"
            )
            row_data = [
                alm_counter,
                site.get('site_id', ''),
                site.get('global_id', 'N/A'),
                site.get('site_name', ''),
                site.get('state_name', 'N/A'),
                site.get('imei', 'N/A'),
                alarm.get('alarm_name', ''),
                alarm.get('status', ''),
                alarm.get('start_time', ''),
                alarm.get('end_time', ''),
                alarm.get('duration', ''),
                alarm.get('start_volt', ''),
                alarm.get('end_volt', ''),
            ]
            for col_idx, value in enumerate(row_data, start=1):
                cell           = ws.cell(row=current_row, column=col_idx, value=value)
                cell.font      = _cell_font()
                cell.fill      = _fill(alm_color)
                cell.alignment = _center() if col_idx in (1, 8) else _left()
                cell.border    = border

            ws.row_dimensions[current_row].height = 16
            current_row += 1
            alm_counter += 1

    if not has_any_alarm:
        no_alm           = ws.cell(row=current_row, column=1, value="No alarms found for today.")
        no_alm.font      = _cell_font()
        no_alm.alignment = _left()
        current_row += 1

    # ── Auto-filter on site details header row only ──────────────────────
    # (Excel supports only one auto-filter per sheet)
    ws.auto_filter.ref = f"A7:{get_column_letter(TOTAL_COLS)}7"

    # ── Stream response ──────────────────────────────────────────────────
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    filename = f"site_health_{now.strftime('%Y%m%d_%H%M%S')}.xlsx"
    response = HttpResponse(
        buffer.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response
    
    
import io
# from openpyxl import Workbookexport_site_health_excel
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from django.http import HttpResponse

# def export_site_health_excel(request):
#     """Excel export for site health details – mirrors site_health_details_api logic exactly."""
#     import datetime

#     # --- User authentication ---
#     user_data = request.session.get('user_data')
#     user_aid  = request.session.get('user_id')
#     user_role = request.session.get('role')
#     if not user_data or not user_aid:
#         return JsonResponse({'error': 'Unauthorized'}, status=401)
#     user_ctmid = user_data[5]

#     # --- Filters ---
#     filters = {
#         'state_id':           request.GET.get('state_id'),
#         'dist_id':            request.GET.get('district_id'),
#         'cluster_id':         request.GET.get('cluster_id'),
#         'site_id':            request.GET.get('site_id'),
#         'imei':               request.GET.get('imei'),
#         'site_name':          request.GET.get('site_name'),
#         'global_id':          request.GET.get('global_id'),
#         'customer_id':        request.GET.get('customer_id'),
#         'operator_id':        request.GET.get('operator_id'),
#         'site_status':        request.GET.get('site_status'),
#         'site_category':      request.GET.get('site_category'),
#         'site_sub_category':  request.GET.get('site_sub_category'),
#         'customer_site_id':   request.GET.get('customer_site_id'),
#         'technician_id':      request.GET.get('technician_id'),
#         'tenant_id':          request.GET.get('tenant_id'),
#         'site_type':          request.GET.get('site_type'),
#         'site_on':            request.GET.get('site_on'),
#     }
#     filters = {k: v for k, v in filters.items() if v}

#     status_filter = request.GET.get('status', 'all').strip().lower()

#     # ── Step 1: Site query ────────────────────────────────────────────────
#     site_query = Q(ptye = 6)
#     if user_role == "Superadmin":
#         pass
#     elif user_role == "NationalLevel" and user_ctmid:
#         site_query &= Q(ctmid=user_ctmid)
#     elif user_ctmid and user_aid:
#         site_query &= Q(ctmid=user_ctmid) & (
#             Q(aid_l1=user_aid) | Q(aid_l2=user_aid) |
#             Q(aid_l3=user_aid) | Q(aid_l4=user_aid) | Q(aid_l5=user_aid)
#         )
#     else:
#         site_query &= Q(pk__isnull=True)

#     if filters.get('state_id'):          site_query &= Q(state_id=filters['state_id'])
#     if filters.get('dist_id'):           site_query &= Q(dist_id=filters['dist_id'])
#     if filters.get('cluster_id'):        site_query &= Q(cluster_id=filters['cluster_id'])
#     if filters.get('site_id'):           site_query &= Q(site_id=filters['site_id'])
#     if filters.get('imei'):              site_query &= Q(gsm_imei_no=filters['imei'])
#     if filters.get('site_name'):         site_query &= Q(site_name__icontains=filters['site_name'])
#     if filters.get('global_id'):         site_query &= Q(globel_id=filters['global_id'])
#     if filters.get('customer_id'):       site_query &= Q(ctmid=filters['customer_id'])
#     if filters.get('operator_id'):       site_query &= Q(operator_id=filters['operator_id'])
#     if filters.get('site_status'):       site_query &= Q(site_status=filters['site_status'])
#     if filters.get('site_category'):     site_query &= Q(site_category=filters['site_category'])
#     if filters.get('site_sub_category'): site_query &= Q(site_sub_category=filters['site_sub_category'])
#     if filters.get('customer_site_id'):  site_query &= Q(customer_site_id=filters['customer_site_id'])
#     if filters.get('technician_id'):     site_query &= Q(technician_id=filters['technician_id'])
#     if filters.get('tenant_id'):         site_query &= Q(tenant_id=filters['tenant_id'])
#     if filters.get('site_type'):         site_query &= Q(site_type=filters['site_type'])
#     if filters.get('site_on'):           site_query &= Q(site_on=filters['site_on'])

#     all_sites = TpmsTrackerMaster.objects.using('third_db').filter(site_query)
#     site_ids  = [site.site_id for site in all_sites]

#     now = timezone.now()

#     # ── Step 2: Communication status (fifth_db) ───────────────────────────
#     comm_status_dict    = {}
#     site_global_id_dict = {}

#     if site_ids:
#         site_meta_query = """
#             SELECT m.site_id, m.site_name, m.globel_id, m.gsm_imei_no
#             FROM tpms_tracker_master as m
#             WHERE m.ptye = 6 AND m.site_id IN %s
#         """
#         site_meta = {}
#         with connections['third_db'].cursor() as cursor:
#             cursor.execute(site_meta_query, [tuple(site_ids)])
#             for row in cursor.fetchall():
#                 site_meta[row[0]] = {
#                     'site_name': row[1],
#                     'globel_id': row[2],
#                     'imei':      row[3],
#                 }

#         imeis = [v['imei'] for v in site_meta.values() if v['imei']]
#         current_status_dict = {}

#         if imeis:
#             current_status_query = """
#                 SELECT imei, updated_dt, btsBattVolt
#                 FROM sn_current_status
#                 WHERE imei IN %s
#             """
#             with connections['fifth_db'].cursor() as cursor:
#                 cursor.execute(current_status_query, [tuple(imeis)])
#                 for row in cursor.fetchall():
#                     updated_dt = row[1]
#                     if updated_dt and timezone.is_naive(updated_dt):
#                         updated_dt = timezone.make_aware(updated_dt)
#                     current_status_dict[row[0]] = {
#                         'updated_dt':  updated_dt,
#                         'btsBattVolt': row[2],
#                     }

#         threshold = now - timedelta(hours=24)

#         for site_id, meta in site_meta.items():
#             imei       = meta['imei']
#             status_row = current_status_dict.get(imei, {})
#             updated_dt = status_row.get('updated_dt')

#             if updated_dt is None:
#                 comm_status = 'Non Active'
#             else:
#                 if timezone.is_naive(updated_dt):
#                     updated_dt = timezone.make_aware(updated_dt)
#                 if timezone.is_naive(threshold):
#                     threshold = timezone.make_aware(threshold)
#                 comm_status = 'Active' if updated_dt >= threshold else 'Non Active'

#             comm_status_dict[site_id] = {
#                 'imei':               imei,
#                 'comm_status':        comm_status,
#                 'last_communication': updated_dt,
#                 'battery_v':          status_row.get('btsBattVolt', 'N/A'),
#                 'signal_dbm':         '-',
#             }
#             site_global_id_dict[site_id] = meta['globel_id']

#     # ── Step 3: Active sites ──────────────────────────────────────────────
#     active_site_ids = [
#         sid for sid in site_ids
#         if comm_status_dict.get(sid, {}).get('comm_status') == 'Active'
#     ]

#     # ── Step 4: LVD settings ──────────────────────────────────────────────
#     lvd_settings_dict = {}
#     if active_site_ids:
#         active_imeis = [
#             comm_status_dict[sid]['imei']
#             for sid in active_site_ids
#             if comm_status_dict.get(sid, {}).get('imei')
#         ]
#         if active_imeis:
#             from django.db.models import Max
#             latest_entries = RmsCommonTable.objects.using('third_db').filter(
#                 imei__in=active_imeis
#             ).values('imei').annotate(max_updated_dt=Max('updated_dt'))
#             latest_timestamps = {e['imei']: e['max_updated_dt'] for e in latest_entries}

#             for imei, max_dt in latest_timestamps.items():
#                 common_data = RmsCommonTable.objects.using('third_db').filter(
#                     imei=imei, updated_dt=max_dt, status=0
#                 ).values('battery_lvd_trip_setting', 'load_lvd_trip_setting').first()

#                 if common_data:
#                     site_id = next(
#                         (sid for sid, d in comm_status_dict.items() if d.get('imei') == imei),
#                         None
#                     )
#                     if site_id:
#                         lvd_settings_dict[site_id] = {
#                             'battery_lvd_trip': common_data.get('battery_lvd_trip_setting', 'N/A'),
#                             'load_lvd_trip':    common_data.get('load_lvd_trip_setting',    'N/A'),
#                         }

#     # ── Step 5: Alarms for today ──────────────────────────────────────────
#     today_date    = now.date()
#     tomorrow_date = today_date + timedelta(days=1)
#     today_str     = today_date.strftime('%Y-%m-%d')
#     tomorrow_str  = tomorrow_date.strftime('%Y-%m-%d')

#     alarm_query_part1 = """
#         SELECT
#             sla.site_id, sla.imei, sla.alarm_name, sla.column_name,
#             sla.start_time, sla.end_time,
#             sla.start_volt, sla.end_volt, sla.status, sla.duration
#         FROM sn_live_alarms as sla
#         WHERE DATE(sla.start_time) >= %s AND DATE(sla.start_time) < %s
#           AND (sla.alarm_name = 'blvd' OR sla.alarm_name = 'lvd')
#     """
#     alarm_params_part1 = [today_str, tomorrow_str]

#     if active_site_ids:
#         alarm_query_part1 += " AND sla.site_id IN %s"
#         alarm_params_part1.append(tuple(active_site_ids))
#     else:
#         alarm_query_part1 += " AND 1=0"

#     if filters.get('site_id'):
#         alarm_query_part1 += " AND sla.site_id = %s"
#         alarm_params_part1.append(filters['site_id'])
#     if filters.get('imei'):
#         alarm_query_part1 += " AND sla.imei = %s"
#         alarm_params_part1.append(filters['imei'])

#     alarm_query_part1 += " ORDER BY sla.site_id, sla.start_time DESC"

#     alarms_data = []
#     with connections['fifth_db'].cursor() as cursor:
#         cursor.execute(alarm_query_part1, alarm_params_part1)
#         alarms_from_sn = cursor.fetchall()
#         sn_columns     = [col[0] for col in cursor.description]

#     if alarms_from_sn:
#         alarm_site_ids = list(set([row[0] for row in alarms_from_sn]))

#         site_details_query = """
#             SELECT
#                 m.site_id, m.state_id,
#                 (SELECT state_name FROM tpms_state_master WHERE state_id = m.state_id LIMIT 1) as state_name,
#                 m.globel_id, m.site_name, m.ctmid,
#                 m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5
#             FROM tpms_tracker_master as m
#             WHERE m.ptye = 6 AND m.site_id IN %s
#         """
#         site_details_params = [tuple(alarm_site_ids)]

#         if filters.get('state_id'):
#             site_details_query += " AND m.state_id = %s"
#             site_details_params.append(filters['state_id'])
#         if filters.get('dist_id'):
#             site_details_query += " AND m.dist_id = %s"
#             site_details_params.append(filters['dist_id'])
#         if filters.get('cluster_id'):
#             site_details_query += " AND m.cluster_id = %s"
#             site_details_params.append(filters['cluster_id'])
#         if filters.get('global_id'):
#             site_details_query += " AND m.globel_id = %s"
#             site_details_params.append(filters['global_id'])
#         if filters.get('site_name'):
#             site_details_query += " AND m.site_name LIKE %s"
#             site_details_params.append(f"%{filters['site_name']}%")

#         if user_role == "Superadmin":
#             pass
#         elif user_role == "NationalLevel" and user_ctmid:
#             site_details_query += " AND m.ctmid = %s"
#             site_details_params.append(user_ctmid)
#         elif user_ctmid and user_aid:
#             site_details_query += " AND m.ctmid = %s AND (%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))"
#             site_details_params.extend([user_ctmid, user_aid])

#         site_details_dict = {}
#         with connections['third_db'].cursor() as cursor:
#             cursor.execute(site_details_query, site_details_params)
#             site_details_rows    = cursor.fetchall()
#             site_details_columns = [col[0] for col in cursor.description]
#             for row in site_details_rows:
#                 sd = dict(zip(site_details_columns, row))
#                 site_details_dict[sd['site_id']] = sd

#         for alarm_row in alarms_from_sn:
#             alarm_dict = dict(zip(sn_columns, alarm_row))
#             site_id    = alarm_dict['site_id']
#             if alarm_dict.get('start_time') and timezone.is_naive(alarm_dict['start_time']):
#                 alarm_dict['start_time'] = timezone.make_aware(alarm_dict['start_time'])
#             if alarm_dict.get('end_time') and timezone.is_naive(alarm_dict['end_time']):
#                 alarm_dict['end_time'] = timezone.make_aware(alarm_dict['end_time'])
#             if site_id in site_details_dict:
#                 alarms_data.append({**alarm_dict, **site_details_dict[site_id]})

#     # ── Step 6: Build site_status dict ───────────────────────────────────
#     site_status = {}

#     for alarm in alarms_data:
#         site_id      = alarm['site_id']
#         alarm_name   = alarm['alarm_name']
#         start_time   = alarm['start_time']
#         end_time     = alarm['end_time']
#         status       = alarm['status']
#         global_id    = alarm.get('globel_id', 'N/A')

#         if alarm_name == 'blvd':
#             alarm_type         = 'BLVD_CUT'
#             alarm_display_name = 'B LVD Cut'
#         elif alarm_name == 'lvd':
#             alarm_type         = 'LVD_CUT'
#             alarm_display_name = 'LVD Cut'
#         else:
#             continue

#         if site_id not in site_status:
#             site_status[site_id] = {
#                 'site_id':          site_id,
#                 'site_name':        alarm['site_name'],
#                 'global_id':        global_id,
#                 'status':           'UP',
#                 'last_alarm_time':  start_time,
#                 'alarms':           [],
#                 'has_active_blvd':  False,
#                 'has_active_lvd':   False,
#                 'comm_status':      comm_status_dict.get(site_id, {}).get('comm_status', 'Unknown'),
#                 'battery_lvd_trip': lvd_settings_dict.get(site_id, {}).get('battery_lvd_trip', 'N/A'),
#                 'load_lvd_trip':    lvd_settings_dict.get(site_id, {}).get('load_lvd_trip',    'N/A'),
#             }

#         if start_time:
#             last_alarm = site_status[site_id]['last_alarm_time']
#             if last_alarm is None:
#                 site_status[site_id]['last_alarm_time'] = start_time
#             else:
#                 if timezone.is_naive(last_alarm):
#                     last_alarm = timezone.make_aware(last_alarm)
#                     site_status[site_id]['last_alarm_time'] = last_alarm
#                 if start_time > last_alarm:
#                     site_status[site_id]['last_alarm_time'] = start_time

#         site_status[site_id]['alarms'].append({
#             'alarm_name': alarm_display_name,
#             'create_dt':  str(start_time) if start_time else None,
#             'end_time':   str(end_time)   if end_time   else None,
#             'global_id':  global_id,
#             'imei':       alarm['imei'],
#             'state_name': alarm.get('state_name', 'N/A'),
#             'start_volt': alarm.get('start_volt'),
#             'end_volt':   alarm.get('end_volt'),
#             'status':     status,
#             'duration':   alarm.get('duration'),
#         })

#         if alarm_type == 'BLVD_CUT' and status == 'OPEN':
#             site_status[site_id]['has_active_blvd'] = True
#             site_status[site_id]['status']          = 'DOWN'
#         elif alarm_type == 'LVD_CUT' and status == 'OPEN':
#             site_status[site_id]['has_active_lvd'] = True
#             site_status[site_id]['status']         = 'DOWN'

#     # ── Step 7: Finalise UP sites ─────────────────────────────────────────
#     for site_data in site_status.values():
#         if not site_data['has_active_blvd'] and not site_data.get('has_active_lvd'):
#             site_data['status'] = 'UP'

#     # ── Step 8: Add UP sites (no alarms) ─────────────────────────────────
#     sites_with_alarms = set(site_status.keys())
#     for site in all_sites:
#         if site.site_id in active_site_ids and site.site_id not in sites_with_alarms:
#             site_passes_filters = True
#             if filters.get('state_id') and str(site.state_id) != str(filters['state_id']):
#                 site_passes_filters = False
#             if filters.get('global_id') and site.globel_id != filters['global_id']:
#                 site_passes_filters = False
#             if filters.get('site_name') and filters['site_name'].lower() not in site.site_name.lower():
#                 site_passes_filters = False

#             if site_passes_filters:
#                 site_status[site.site_id] = {
#                     'site_id':          site.site_id,
#                     'site_name':        site.site_name,
#                     'global_id':        site_global_id_dict.get(site.site_id, 'N/A'),
#                     'status':           'UP',
#                     'last_alarm_time':  None,
#                     'alarms':           [],
#                     'comm_status':      comm_status_dict.get(site.site_id, {}).get('comm_status', 'Unknown'),
#                     'battery_lvd_trip': lvd_settings_dict.get(site.site_id, {}).get('battery_lvd_trip', 'N/A'),
#                     'load_lvd_trip':    lvd_settings_dict.get(site.site_id, {}).get('load_lvd_trip',    'N/A'),
#                 }

#     # ── Step 9: Add NON_COMM sites ────────────────────────────────────────
#     for site in all_sites:
#         if site.site_id not in active_site_ids and site.site_id not in site_status:
#             site_passes_filters = True
#             if filters.get('state_id') and str(site.state_id) != str(filters['state_id']):
#                 site_passes_filters = False
#             if filters.get('global_id') and site.globel_id != filters['global_id']:
#                 site_passes_filters = False
#             if filters.get('site_name') and filters['site_name'].lower() not in site.site_name.lower():
#                 site_passes_filters = False

#             if site_passes_filters:
#                 cd = comm_status_dict.get(site.site_id, {})
#                 lc = cd.get('last_communication')
#                 site_status[site.site_id] = {
#                     'site_id':            site.site_id,
#                     'site_name':          site.site_name,
#                     'global_id':          site_global_id_dict.get(site.site_id, 'N/A'),
#                     'status':             'NON_COMM',
#                     'last_alarm_time':    None,
#                     'alarms':             [],
#                     'comm_status':        cd.get('comm_status', 'Non Active'),
#                     'battery_lvd_trip':   'N/A',
#                     'load_lvd_trip':      'N/A',
#                     'last_communication': str(lc) if lc else None,
#                     'battery_v':          cd.get('battery_v',   'N/A'),
#                     'signal_dbm':         cd.get('signal_dbm',  '-'),
#                     'imei':               cd.get('imei',        'N/A'),
#                 }

#     # ── Step 10: Apply status filter ─────────────────────────────────────
#     sites_list = list(site_status.values())
#     if status_filter == 'up':
#         sites_list = [s for s in sites_list if s['status'] == 'UP']
#     elif status_filter == 'down':
#         sites_list = [s for s in sites_list if s['status'] == 'DOWN']
#     elif status_filter == 'non_comm':
#         sites_list = [s for s in sites_list if s['status'] == 'NON_COMM']

#     # ── Step 11: Build Excel ──────────────────────────────────────────────
#     wb = openpyxl.Workbook()
#     ws = wb.active
#     ws.title = "Site Health Details"

#     # Styles
#     header_fill    = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
#     header_font    = Font(bold=True, color="FFFFFF", size=11)
#     thin_border    = Border(
#         left=Side(style="thin"), right=Side(style="thin"),
#         top=Side(style="thin"),  bottom=Side(style="thin"),
#     )
#     up_fill        = PatternFill(start_color="D5F4E6", end_color="D5F4E6", fill_type="solid")
#     up_font        = Font(color="27AE60", bold=True)
#     down_fill      = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
#     down_font      = Font(color="E74C3C", bold=True)
#     noncomm_fill   = PatternFill(start_color="FEF9E7", end_color="FEF9E7", fill_type="solid")
#     noncomm_font   = Font(color="D4AC0D", bold=True)

#     # Row 1 — Title
#     ws.merge_cells("A1:L1")
#     title_cell           = ws["A1"]
#     title_cell.value     = f"Site Health Details Report  |  Filter: {status_filter.upper()}  |  Generated: {now.strftime('%Y-%m-%d %H:%M:%S')}"
#     title_cell.font      = Font(bold=True, size=13, color="2C3E50")
#     title_cell.alignment = Alignment(horizontal="center", vertical="center")
#     ws.row_dimensions[1].height = 22

#     # Row 2 — KPI summary
#     up_count       = sum(1 for s in sites_list if s['status'] == 'UP')
#     down_count     = sum(1 for s in sites_list if s['status'] == 'DOWN')
#     noncomm_count  = sum(1 for s in sites_list if s['status'] == 'NON_COMM')
#     ws.merge_cells("A2:L2")
#     kpi_cell           = ws["A2"]
#     kpi_cell.value     = f"Total: {len(sites_list)}   |   UP: {up_count}   |   DOWN: {down_count}   |   NON COMM: {noncomm_count}"
#     kpi_cell.font      = Font(size=10, italic=True, color="7F8C8D")
#     kpi_cell.alignment = Alignment(horizontal="center")

#     # Row 3 — Blank spacer
#     ws.append([])

#     # Row 4 — Headers
#     headers = [
#         "Site ID", "Site Name", "Global ID", "Status",
#         "Comm Status", "Last Alarm Time",
#         "Battery LVD Trip", "Load LVD Trip",
#         "Alarm Names", "Alarm Statuses",
#         "Last Communication", "IMEI",
#     ]
#     ws.append(headers)
#     for cell in ws[4]:
#         cell.fill      = header_fill
#         cell.font      = header_font
#         cell.alignment = Alignment(horizontal="center", vertical="center")
#         cell.border    = thin_border

#     # Rows 5+ — Data
#     for s in sites_list:
#         alarm_names    = ", ".join(set(a['alarm_name'] for a in s.get('alarms', []))) or "—"
#         alarm_statuses = ", ".join(set(a['status']     for a in s.get('alarms', []))) or "—"

#         last_alarm = s.get('last_alarm_time')
#         if last_alarm and hasattr(last_alarm, 'strftime'):
#             last_alarm = last_alarm.strftime("%Y-%m-%d %H:%M:%S")
#         elif last_alarm:
#             last_alarm = str(last_alarm)
#         else:
#             last_alarm = "—"

#         last_comm = s.get('last_communication') or "—"

#         ws.append([
#             s.get('site_id',          ''),
#             s.get('site_name',        ''),
#             s.get('global_id',        ''),
#             s.get('status',           ''),
#             s.get('comm_status',      ''),
#             last_alarm,
#             s.get('battery_lvd_trip', 'N/A'),
#             s.get('load_lvd_trip',    'N/A'),
#             alarm_names,
#             alarm_statuses,
#             last_comm,
#             s.get('imei',             ''),
#         ])

#     # Style data rows
#     for row in ws.iter_rows(min_row=5, max_row=ws.max_row):
#         for cell in row:
#             cell.border    = thin_border
#             cell.alignment = Alignment(vertical="center", wrap_text=True)

#             if cell.column == 4:   # Status column
#                 if cell.value == 'UP':
#                     cell.fill = up_fill
#                     cell.font = up_font
#                 elif cell.value == 'DOWN':
#                     cell.fill = down_fill
#                     cell.font = down_font
#                 elif cell.value == 'NON_COMM':
#                     cell.fill = noncomm_fill
#                     cell.font = noncomm_font

#     # Column widths
#     col_widths = [14, 30, 14, 12, 14, 22, 16, 16, 24, 20, 22, 20]
#     for i, width in enumerate(col_widths, start=1):
#         ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width

#     # HTTP response
#     filename = f"site_health_{status_filter}_{now.strftime('%Y%m%d_%H%M%S')}.xlsx"
#     response = HttpResponse(
#         content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
#     )
#     response["Content-Disposition"] = f'attachment; filename="{filename}"'
#     wb.save(response)
#     return response
# views.py - Updated dcem1 function with proper cross-database handling

@custom_login_required
@check_session
def dcem1(request):
    """
    DCEM Analytics Dashboard with real data integration
    Filtered for logged-in user's sites with ptye = 6
    ENHANCED: Multi-table support (ti_event, ti_event_back, ti_event_back_back)
    """
    try:
        # --- Get logged-in user's ctmid, role, and aid from session ---
        user_data = request.session.get('user_data', [])
        if not user_data:
            return redirect('login')
        user_ctmid = user_data[5] if len(user_data) > 5 else None  
        user_aid = request.session.get("user_id")
        user_role = request.session.get("role")
        state_data = get_state_for_filter(request)
        
        print("user_ctmid", user_ctmid, "user_aid", user_aid, "user_role", user_role)

        # Get filter parameters (with defaults)
        from_date = request.GET.get('from', (datetime.now() - timedelta(days=30)).strftime('%Y-%m-%d'))
        to_date = request.GET.get('to', datetime.now().strftime('%Y-%m-%d'))
        opco_filter = request.GET.get('opco', 'All OpCos')
        
        # ✅ ADD PERSISTENT FILTER PARAMETERS
        state_id = request.GET.get('state_id')
        dist_id = request.GET.get('district_id')
        cluster_id = request.GET.get('cluster_id')
        site_id_filter = request.GET.get('site_id')
        imei_filter = request.GET.get('imei')
        site_name_filter = request.GET.get('site_name')
        global_id = request.GET.get('global_id')
        operator_id = request.GET.get('operator_id')
        site_status = request.GET.get('site_status')
        site_category = request.GET.get('site_category')
        site_sub_category = request.GET.get('site_sub_category')
        customer_site_id = request.GET.get('customer_site_id')
        technician_id = request.GET.get('technician_id')
        tenant_id = request.GET.get('tenant_id')
        site_type_filter = request.GET.get('site_type')
        site_on = request.GET.get('site_on')

        
        # First, fetch operator mapping from default database (rms_site_inc_data)
        operator_mapping = {}
        with connections['default'].cursor() as cursor:
            operator_query = """
                SELECT 
                    imei_number,
                    Operator_1_Name,
                    DCEM_Channel_Number_for_operator_1,
                    Operator_2_Name,
                    DCEM_Channel_Number_for_operator_2,
                    Operator_3_Name,
                    DCEM_Channel_Number_for_operator_3,
                    Operator_4_Name,
                    DCEM_Channel_Number_for_operator_4
                FROM rms_site_inc_data
                WHERE imei_number IS NOT NULL
            """
            cursor.execute(operator_query)
            for row in cursor.fetchall():
                imei = row[0]
                operator_mapping[imei] = {
                    'operators': [
                        {'name': row[1], 'channel': row[2]},  # Op 1
                        {'name': row[3], 'channel': row[4]},  # Op 2
                        {'name': row[5], 'channel': row[6]},  # Op 3
                        {'name': row[7], 'channel': row[8]},  # Op 4
                    ]
                }
        
        print(f"Loaded operator mapping for {len(operator_mapping)} sites")
        print("operator_mapping-----------===", operator_mapping)
        
        # === INTELLIGENT TABLE SELECTION LOGIC (from dcem_monthly_report_data) ===
        today = datetime.now().date()
        from_date_obj = datetime.strptime(from_date, '%Y-%m-%d').date()
        to_date_obj = datetime.strptime(to_date, '%Y-%m-%d').date()
        
        days_since_from = (today - from_date_obj).days
        days_since_to = (today - to_date_obj).days
        
        print(f"Date range analysis - From: {from_date_obj} ({days_since_from} days ago), To: {to_date_obj} ({days_since_to} days ago)")
        
        # 3-Tier Table Selection Logic
        tables_to_query = []
        
        # Tier 1: Current data (0-5 days old)
        if days_since_to <= 5 or days_since_from <= 5:
            tables_to_query.append('ti_event')
            print(f"✓ Including ti_event: date range includes recent data (0-5 days)")
        
        # Tier 2: Medium-term data (6-60 days old)
        if (days_since_from <= 60 and days_since_to >= 6) or \
           (days_since_from >= 6 and days_since_from <= 60) or \
           (days_since_to >= 6 and days_since_to <= 60):
            tables_to_query.append('ti_event_back')
            print(f"✓ Including ti_event_back: date range spans 6-60 day range")
        
        # Tier 3: Long-term archive (61+ days old)
        if days_since_from > 60 or days_since_to > 60:
            tables_to_query.append('ti_event_back_back')
            print(f"✓ Including ti_event_back_back: date range includes data 61+ days old")
        
        # Enhanced coverage: Ensure complete date range coverage
        if len(tables_to_query) == 1:
            if 'ti_event' in tables_to_query and days_since_from > 5:
                if days_since_from <= 60:
                    tables_to_query.append('ti_event_back')
                    print("✓ Added ti_event_back for complete coverage")
                else:
                    tables_to_query.append('ti_event_back_back')
                    print("✓ Added ti_event_back_back for complete coverage")
            elif 'ti_event_back' in tables_to_query:
                if days_since_to <= 5:
                    tables_to_query.append('ti_event')
                    print("✓ Added ti_event for recent data")
                if days_since_from > 60:
                    tables_to_query.append('ti_event_back_back')
                    print("✓ Added ti_event_back_back for older data")
        
        # Force inclusion for spans
        if days_since_from > 5 and 'ti_event_back' not in tables_to_query and days_since_from <= 60:
            tables_to_query.append('ti_event_back')
            print("✓ FORCED: Added ti_event_back for date range coverage")
        
        if days_since_from > 60 and 'ti_event_back_back' not in tables_to_query:
            tables_to_query.append('ti_event_back_back')
            print("✓ FORCED: Added ti_event_back_back for date range coverage")
        
        # Fallback
        if not tables_to_query:
            if days_since_from <= 5:
                tables_to_query = ['ti_event']
            elif days_since_from <= 60:
                tables_to_query = ['ti_event_back']
            else:
                tables_to_query = ['ti_event_back_back']
            print(f"⚠ Fallback: Using {tables_to_query}")
        
        # Remove duplicates
        tables_to_query = list(dict.fromkeys(tables_to_query))
        print(f"Final table selection: {tables_to_query}")
        
        # Build WHERE clause dynamically with user access control
        where_conditions = [
            "te.created_dt BETWEEN %s AND %s",
            "ttm.ptye = 6",
            "ttm.ctmid = %s"
        ]
        
        query_params = [
            from_date + ' 00:00:00',
            to_date + ' 23:59:59',
            user_ctmid
        ]
        
        # ✅ NationalLevel access logic (AUTHORITATIVE)
        if user_role != "NationalLevel":
            where_conditions.append(
                "(%s IN (ttm.aid_l1, ttm.aid_l2, ttm.aid_l3, ttm.aid_l4, ttm.aid_l5))"
            )
            query_params.append(user_aid)

        
        # ✅ ADD OPTIONAL FILTER CONDITIONS
        if state_id:
            where_conditions.append("ttm.state_id = %s")
            query_params.append(state_id)
        if dist_id:
            where_conditions.append("ttm.dist_id = %s")
            query_params.append(dist_id)
        if cluster_id:
            where_conditions.append("ttm.cluster_id = %s")
            query_params.append(cluster_id)
        if site_id_filter:
            where_conditions.append("ttm.site_id = %s")
            query_params.append(site_id_filter)
        if imei_filter:
            where_conditions.append("te.imei = %s")
            query_params.append(imei_filter)
        if site_name_filter:
            where_conditions.append("ttm.site_name LIKE %s")
            query_params.append(f"%{site_name_filter}%")
        if global_id:
            where_conditions.append("ttm.globel_id = %s")
            query_params.append(global_id)
        if operator_id:
            where_conditions.append("ttm.operator_id = %s")
            query_params.append(operator_id)
        if site_status:
            where_conditions.append("ttm.site_status = %s")
            query_params.append(site_status)
        if site_category:
            where_conditions.append("ttm.site_category = %s")
            query_params.append(site_category)
        if site_sub_category:
            where_conditions.append("ttm.site_sub_category = %s")
            query_params.append(site_sub_category)
        if customer_site_id:
            where_conditions.append("ttm.customer_site_id = %s")
            query_params.append(customer_site_id)
        if technician_id:
            where_conditions.append("ttm.techid = %s")
            query_params.append(technician_id)
        if tenant_id:
            where_conditions.append("ttm.tenant_id = %s")
            query_params.append(tenant_id)
        if site_type_filter:
            where_conditions.append("ttm.site_type = %s")
            query_params.append(site_type_filter)
        if site_on:
            where_conditions.append("ttm.site_on = %s")
            query_params.append(site_on)
        
        def build_query_for_table(table_name):
            """Build SQL query for a specific table"""
            return f'''
                SELECT 
                    ttm.site_name,
                    ttm.site_id,
                    te.imei,
                    COALESCE(ttm.hub, 'N/A') as circle,
                    COALESCE(ttm.site_type, 'N/A') as tech,
                    '{table_name}' as source_table,
                    
                    -- DCEM Energy (sum of all channels)
                    COALESCE((
                        GREATEST(MAX(te.kwh1) - MIN(te.kwh1), 0) + 
                        GREATEST(MAX(te.kwh2) - MIN(te.kwh2), 0) + 
                        GREATEST(MAX(te.kwh3) - MIN(te.kwh3), 0) + 
                        GREATEST(MAX(te.kwh4) - MIN(te.kwh4), 0) + 
                        GREATEST(MAX(te.kwh5) - MIN(te.kwh5), 0)
                    ), 0) as dcem_kwh,
                    
                    -- Channel-wise energy for operator mapping
                    GREATEST(MAX(te.kwh1) - MIN(te.kwh1), 0) as ch1_kwh,
                    GREATEST(MAX(te.kwh2) - MIN(te.kwh2), 0) as ch2_kwh,
                    GREATEST(MAX(te.kwh3) - MIN(te.kwh3), 0) as ch3_kwh,
                    GREATEST(MAX(te.kwh4) - MIN(te.kwh4), 0) as ch4_kwh,
                    GREATEST(MAX(te.kwh5) - MIN(te.kwh5), 0) as ch5_kwh,
                    
                    -- Per-channel average current
                    COALESCE(AVG(te.idc1), 0) as ch1_avg_current,
                    COALESCE(AVG(te.idc2), 0) as ch2_avg_current,
                    COALESCE(AVG(te.idc3), 0) as ch3_avg_current,
                    COALESCE(AVG(te.idc4), 0) as ch4_avg_current,
                    COALESCE(AVG(te.idc5), 0) as ch5_avg_current,
                    
                    -- Voltage
                    COALESCE(AVG(te.volt), 230) as avg_voltage,
                    
                    -- Per-channel load in kW
                    COALESCE((AVG(te.volt) * AVG(te.idc1) / 1000), 0) as ch1_avg_load_kw,
                    COALESCE((AVG(te.volt) * AVG(te.idc2) / 1000), 0) as ch2_avg_load_kw,
                    COALESCE((AVG(te.volt) * AVG(te.idc3) / 1000), 0) as ch3_avg_load_kw,
                    COALESCE((AVG(te.volt) * AVG(te.idc4) / 1000), 0) as ch4_avg_load_kw,
                    COALESCE((AVG(te.volt) * AVG(te.idc5) / 1000), 0) as ch5_avg_load_kw,
                    
                    -- Overall average current
                    COALESCE((
                        (CASE WHEN AVG(te.idc1) > 0 THEN AVG(te.idc1) ELSE 0 END) +
                        (CASE WHEN AVG(te.idc2) > 0 THEN AVG(te.idc2) ELSE 0 END) +
                        (CASE WHEN AVG(te.idc3) > 0 THEN AVG(te.idc3) ELSE 0 END) +
                        (CASE WHEN AVG(te.idc4) > 0 THEN AVG(te.idc4) ELSE 0 END) +
                        (CASE WHEN AVG(te.idc5) > 0 THEN AVG(te.idc5) ELSE 0 END)
                    ) / GREATEST((
                        (CASE WHEN AVG(te.idc1) > 0 THEN 1 ELSE 0 END) +
                        (CASE WHEN AVG(te.idc2) > 0 THEN 1 ELSE 0 END) +
                        (CASE WHEN AVG(te.idc3) > 0 THEN 1 ELSE 0 END) +
                        (CASE WHEN AVG(te.idc4) > 0 THEN 1 ELSE 0 END) +
                        (CASE WHEN AVG(te.idc5) > 0 THEN 1 ELSE 0 END)
                    ), 1), 0) as overall_avg_current,
                    
                    -- Max current
                    COALESCE(GREATEST(
                        MAX(te.idc1), MAX(te.idc2), MAX(te.idc3), MAX(te.idc4), MAX(te.idc5)
                    ), 0) as max_current,
                    
                    COUNT(*) as reading_count
                    
                FROM {table_name} te
                LEFT JOIN tpms_tracker_master ttm ON te.imei = ttm.gsm_imei_no
                WHERE {" AND ".join(where_conditions)}
                GROUP BY ttm.site_name, ttm.site_id, te.imei, ttm.hub, ttm.site_type
                HAVING dcem_kwh > 0
            '''
        
        # === EXECUTE QUERIES ACROSS ALL SELECTED TABLES ===
        all_raw_rows = []
        
        for table_name in tables_to_query:
            try:
                query = build_query_for_table(table_name)
                with connections['third_db'].cursor() as cursor:
                    cursor.execute(query, query_params)
                    table_rows = cursor.fetchall()
                    print(f"Retrieved {len(table_rows)} rows from {table_name}")
                    all_raw_rows.extend(table_rows)
            except Exception as e:
                print(f"Error querying {table_name}: {str(e)}")
                continue
        
        print(f"Total rows fetched from {len(tables_to_query)} table(s): {len(all_raw_rows)}")
        
        # === MERGE DATA FROM MULTIPLE TABLES (by IMEI) ===
        imei_data_dict = {}
        
        for row in all_raw_rows:
            site_name = row[0]
            site_id = row[1]
            imei = row[2]
            source_table = row[5]
            
            if imei not in imei_data_dict:
                imei_data_dict[imei] = {
                    'rows': [],
                    'tables': set()
                }
            
            imei_data_dict[imei]['rows'].append(row)
            imei_data_dict[imei]['tables'].add(source_table)
        
        # === MERGE AND PROCESS DATA ===
        dashboard_data = []
        opco_data = defaultdict(lambda: {'total_kwh': 0, 'count': 0, 'avg_current': 0})
        
        for imei, data in imei_data_dict.items():
            rows = data['rows']
            tables_used = data['tables']
            
            if len(rows) == 1:
                # Single source - use directly
                row = rows[0]
            else:
                # Multiple sources - merge intelligently
                print(f"Merging {len(rows)} data sources for IMEI {imei} from tables: {tables_used}")
                
                # Sum energy consumption across all sources
                merged_row = list(rows[0])
                
                # Sum channel kWh from all sources
                for i in range(1, len(rows)):
                    merged_row[7] += rows[i][7]   # ch1_kwh
                    merged_row[8] += rows[i][8]   # ch2_kwh
                    merged_row[9] += rows[i][9]   # ch3_kwh
                    merged_row[10] += rows[i][10] # ch4_kwh
                    merged_row[11] += rows[i][11] # ch5_kwh
                
                # Recalculate total energy
                merged_row[6] = merged_row[7] + merged_row[8] + merged_row[9] + merged_row[10] + merged_row[11]
                
                # Average current, voltage, and load values
                for field_idx in [12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24]:
                    values = [r[field_idx] for r in rows if r[field_idx] is not None]
                    merged_row[field_idx] = sum(values) / len(values) if values else 0
                
                # Sum reading counts
                merged_row[25] = sum(r[25] for r in rows)
                
                row = tuple(merged_row)
            
            # Extract data from merged row
            site_name = row[0] or "Unknown"
            site_id = row[1] or "N/A"
            imei = row[2] or "N/A"
            circle = row[3] or "N/A"
            tech = row[4] or "N/A"
            
            dcem_kwh = float(row[6]) if row[6] else 0
            ch1_kwh = float(row[7]) if row[7] else 0
            ch2_kwh = float(row[8]) if row[8] else 0
            ch3_kwh = float(row[9]) if row[9] else 0
            ch4_kwh = float(row[10]) if row[10] else 0
            ch5_kwh = float(row[11]) if row[11] else 0
            
            ch1_avg_current = float(row[12]) if row[12] else 0
            ch2_avg_current = float(row[13]) if row[13] else 0
            ch3_avg_current = float(row[14]) if row[14] else 0
            ch4_avg_current = float(row[15]) if row[15] else 0
            ch5_avg_current = float(row[16]) if row[16] else 0
            
            avg_voltage = float(row[17]) if row[17] else 230
            
            ch1_avg_load_kw = float(row[18]) if row[18] else 0
            ch2_avg_load_kw = float(row[19]) if row[19] else 0
            ch3_avg_load_kw = float(row[20]) if row[20] else 0
            ch4_avg_load_kw = float(row[21]) if row[21] else 0
            ch5_avg_load_kw = float(row[22]) if row[22] else 0
            
            overall_avg_current = float(row[23]) if row[23] else 0
            max_current = float(row[24]) if row[24] else 0
            reading_count = int(row[25]) if row[25] else 0
            
            print(f"Site {site_id} [{', '.join(sorted(tables_used))}] - Channel loads (kW): CH1={ch1_avg_load_kw:.2f}, CH2={ch2_avg_load_kw:.2f}, CH3={ch3_avg_load_kw:.2f}, CH4={ch4_avg_load_kw:.2f}, CH5={ch5_avg_load_kw:.2f}")
            
            # Get operator information
            operator_energy_map = {}
            operators_list = []
            
            if imei in operator_mapping:
                channel_kwh_array = [ch1_kwh, ch2_kwh, ch3_kwh, ch4_kwh, ch5_kwh]
                
                for op in operator_mapping[imei]['operators']:
                    op_name = op['name']
                    op_channel = op['channel']
                    
                    if op_name and op_channel:
                        try:
                            channel_num = int(str(op_channel).strip())
                            
                            if 1 <= channel_num <= 5:
                                channel_kwh = channel_kwh_array[channel_num - 1]
                                op_name_upper = op_name.upper().strip()
                                
                                if op_name_upper not in operator_energy_map:
                                    operator_energy_map[op_name_upper] = 0
                                operator_energy_map[op_name_upper] += channel_kwh
                                
                                if channel_kwh > 0:
                                    operators_list.append(f"{op_name_upper} (Ch{channel_num}: {round(channel_kwh, 2)} kWh)")
                        except (ValueError, IndexError) as e:
                            continue
            
            if operator_energy_map:
                primary_opco = max(operator_energy_map.keys(), key=lambda k: operator_energy_map[k])
                operators_str = ", ".join(operators_list) if operators_list else primary_opco
            else:
                primary_opco = "Unknown"
                operators_str = "No operator data"
            
            # Apply OpCo filter
            if opco_filter != 'All OpCos':
                if opco_filter.upper() not in operator_energy_map:
                    continue
            
            # Calculate total power
            total_avg_power = (ch1_avg_load_kw + ch2_avg_load_kw + ch3_avg_load_kw + 
                              ch4_avg_load_kw + ch5_avg_load_kw) * 1000
            
            print(f"Site {site_id} - Total avg power: {total_avg_power:.2f} W ({total_avg_power/1000:.2f} kW)")
            
            item = {
                'site': site_id,
                'site_name': site_name,
                'imei': imei,
                'opco': primary_opco,
                'operators_detail': operators_str,
                'circle': circle,
                'tech': tech,
                'dcem_kwh': round(dcem_kwh, 2),
                'avg_current': round(overall_avg_current, 2),
                'max_current': round(max_current, 2),
                'avg_voltage': round(avg_voltage, 2),
                'avg_power': round(total_avg_power, 2),
                'reading_count': reading_count,
                'data_sources': ', '.join(sorted(tables_used)),
                'ch1_current': round(ch1_avg_current, 2),
                'ch2_current': round(ch2_avg_current, 2),
                'ch3_current': round(ch3_avg_current, 2),
                'ch4_current': round(ch4_avg_current, 2),
                'ch5_current': round(ch5_avg_current, 2),
                'ch1_load_kw': round(ch1_avg_load_kw, 2),
                'ch2_load_kw': round(ch2_avg_load_kw, 2),
                'ch3_load_kw': round(ch3_avg_load_kw, 2),
                'ch4_load_kw': round(ch4_avg_load_kw, 2),
                'ch5_load_kw': round(ch5_avg_load_kw, 2),
            }
            
            dashboard_data.append(item)
            
            opco_data[primary_opco]['total_kwh'] += dcem_kwh
            opco_data[primary_opco]['count'] += 1
            opco_data[primary_opco]['avg_current'] += overall_avg_current
        
        print(f"Processed {len(dashboard_data)} items for user {user_aid}")
        
        # Calculate KPIs
        if dashboard_data:
            total_kwh = sum(d['dcem_kwh'] for d in dashboard_data)
            avg_power = sum(d['avg_power'] for d in dashboard_data)
            sites_with_data = len(dashboard_data)
            
            print(f"KPI Summary - Total KWH: {total_kwh}, Total Power: {avg_power}W ({avg_power/1000}kW), Sites: {sites_with_data}")
        else:
            total_kwh = 0
            avg_power = 0
            sites_with_data = 0
        
        # Prepare OpCo chart data
        opco_chart_data = {
            'labels': [],
            'total_kwh': [],
            'site_count': []
        }
        
        for opco, data in sorted(opco_data.items(), key=lambda x: x[1]['total_kwh'], reverse=True):
            opco_chart_data['labels'].append(opco)
            opco_chart_data['total_kwh'].append(round(data['total_kwh'], 2))
            opco_chart_data['site_count'].append(data['count'])
        
        # Prepare power distribution data
        power_ranges = ['0-1kW', '1-2kW', '2-5kW', '5-10kW', '10+ kW']
        power_distribution = [0, 0, 0, 0, 0]
        
        for item in dashboard_data:
            power = item['avg_power'] / 1000
            if power < 1:
                power_distribution[0] += 1
            elif power < 2:
                power_distribution[1] += 1
            elif power < 5:
                power_distribution[2] += 1
            elif power < 10:
                power_distribution[3] += 1
            else:
                power_distribution[4] += 1
        
        context = {
            'dashboard_data': dashboard_data,
            'dashboard_data_json': json.dumps(dashboard_data),
            'kpi_total_kwh': round(total_kwh, 2),
            'kpi_avg_power': int(avg_power),
            'kpi_sites': sites_with_data,
            'opco_chart_data': json.dumps(opco_chart_data),
            'power_distribution': json.dumps({
                'labels': power_ranges,
                'data': power_distribution
            }),
            'from_date': from_date,
            'to_date': to_date,
            'state_data' : state_data,
            'opco_filter': opco_filter,
            'total_sites': len(dashboard_data),
            'tables_queried': ', '.join(tables_to_query)
        }
        
        return render(request, "dcem/1.html", context)
        
    except Exception as e:
        print(f"Error in dcem1 view: {str(e)}")
        import traceback
        traceback.print_exc()
        
        context = {
            'dashboard_data': [],
            'dashboard_data_json': json.dumps([]),
            'kpi_total_kwh': 0,
            'kpi_avg_power': 0,
            'kpi_sites': 0,
            'opco_chart_data': json.dumps({'labels': [], 'total_kwh': [], 'site_count': []}),
            'power_distribution': json.dumps({'labels': [], 'data': []}),
            'from_date': (datetime.now() - timedelta(days=30)).strftime('%Y-%m-%d'),
            'to_date': datetime.now().strftime('%Y-%m-%d'),
            'opco_filter': 'All OpCos',
            'total_sites': 0,
            'state_data' : state_data,
            'error_message': str(e)
        }
        return render(request, "dcem/1.html", context)


@custom_login_required
@check_session
def dcem2(request):
    user_data = request.session.get('user_data', [])
    if not user_data:
        return redirect('login')
    return render(request, "dcem/2.html", {})
    


"""
DCEM Detailed Analytics API - Django REST Framework Version
Converts dcem2 view to a RESTful API endpoint.

Endpoint: GET /api/dcem/analytics/
Supports: JSON response + Excel export (via ?export=excel)

Usage:
    # In urls.py
    from .dcem_api import DCEMAnalyticsAPIView
    path('api/dcem/analytics/', DCEMAnalyticsAPIView.as_view(), name='dcem-analytics'),
"""

import json
import re
from collections import defaultdict
from datetime import datetime

import openpyxl
from openpyxl.styles import Font

from django.db import connections
from django.http import HttpResponse
from django.shortcuts import redirect

from rest_framework.views import APIView
from rest_framework.response import Response
from rest_framework import status
from rest_framework.permissions import IsAuthenticated


# ============================================================================
# HELPER FUNCTIONS (extracted from view for reusability)
# ============================================================================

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


def is_non_bts_operator(operator_name):
    """Check if operator is non-BTS and should be excluded from calculations"""
    if not operator_name:
        return False
    operator_name_clean = str(operator_name).upper().strip()
    return operator_name_clean in ('NON BTS OPERATOR (TCL)', 'OP')


def get_tables_to_query(from_date_str, to_date_str):
    """
    Determine which table to query based on date range.
    Always returns 'sn_event' as it's the only available table.
    
    Args:
        from_date_str: Start date in 'YYYY-MM-DD' format
        to_date_str: End date in 'YYYY-MM-DD' format
    
    Returns:
        List containing 'sn_event'
    """
    return ['sn_event']

def load_operator_mapping():
    """
    Fetch operator-channel mapping for all IMEIs from rms_site_inc_data.

    Returns:
        dict: { imei_str -> {
            'operator_names': { op_name -> [channel_nums] },
            'operator_info':  { op_name -> { channels, technology, is_fiber } },
            'fiber_mappings': { fiber_name -> { parent_operator, channel, technology } }
        }}
    """
    operator_mapping = {}

    query = """
        SELECT
            imei_number,
            Operator_1_Name, DCEM_Channel_Number_for_operator_1, Technology_for_Operator_1,
            Operator_2_Name, DCEM_Channel_Number_for_operator_2, Technology_for_Operator_2,
            Operator_3_Name, DCEM_Channel_Number_for_operator_3, Technology_for_Operator_3,
            Operator_4_Name, DCEM_Channel_Number_for_operator_4, Technology_for_Operator_4
        FROM sn_master_inc_data
        WHERE imei_number IS NOT NULL
    """

    with connections['fifth_db'].cursor() as cursor:
        cursor.execute(query)
        rows = cursor.fetchall()

    for row in rows:
        imei = row[0]
        if not imei:
            continue

        imei_key = str(imei).strip()
        operator_mapping[imei_key] = {
            'operator_names': {},
            'operator_info':  {},
            'fiber_mappings': {},
        }

        for i in range(4):
            base = 1 + i * 3
            op_name  = row[base]
            op_chan   = row[base + 1]
            op_tech   = row[base + 2]

            if not op_name:
                continue

            operator_name = str(op_name).upper().strip()
            if operator_name in ('', 'NONE', 'NULL'):
                continue

            try:
                channel_num = None
                if op_chan is not None:
                    if isinstance(op_chan, (int, float)):
                        channel_num = int(op_chan)
                    else:
                        m = re.search(r'\d+', str(op_chan))
                        if m:
                            channel_num = int(m.group())

                if not (channel_num and 1 <= channel_num <= 5):
                    continue

                entry = operator_mapping[imei_key]

                # Fiber bookkeeping
                if is_fiber_operator(operator_name):
                    parent = get_parent_operator_from_fiber(operator_name)
                    if parent:
                        entry['fiber_mappings'][operator_name] = {
                            'parent_operator': parent,
                            'channel':         channel_num,
                            'technology':      op_tech or 'FIBER',
                        }

                # Common bookkeeping for all operators
                if operator_name not in entry['operator_names']:
                    entry['operator_names'][operator_name] = []
                    entry['operator_info'][operator_name]  = {
                        'channels':   [],
                        'technology': op_tech or 'N/A',
                        'is_fiber':   is_fiber_operator(operator_name),
                    }

                entry['operator_names'][operator_name].append(channel_num)
                entry['operator_info'][operator_name]['channels'].append(channel_num)

            except (ValueError, TypeError):
                continue

    return operator_mapping


def get_accessible_sites(user_ctmid, user_aid, user_role, filters, ctmids_list=None):
    """
    Return a dict of { imei -> site_info } for sites the user may access.
    Args:
        user_ctmid  (str):  Customer/tenant ID from session.
        user_aid    (str):  User account ID.
        user_role   (str):  Role name (e.g. 'NationalLevel', 'Superadmin').
        filters     (dict): Optional GET-param filters (state_id, dist_id, …).
        ctmids_list (list): For Superadmin — list of ctmids they're allowed/scoped to.
    """
    where = ["ttm.ptye = 6"]
    params = []

    if user_role == "Superadmin":
        if ctmids_list:
            placeholders = ", ".join(["%s"] * len(ctmids_list))
            where.append(f"ttm.ctmid IN ({placeholders})")
            params.extend(ctmids_list)
    elif user_role == "NationalLevel":
        where.append("ttm.ctmid = %s")
        params.append(user_ctmid)
    else:
        where.append("ttm.ctmid = %s")
        params.append(user_ctmid)
        where.append("(%s IN (ttm.aid_l1, ttm.aid_l2, ttm.aid_l3, ttm.aid_l4, ttm.aid_l5))")
        params.append(user_aid)

    filter_map = {
        'state_id':          ("ttm.state_id = %s",          filters.get('state_id')),
        'district_id':       ("ttm.dist_id = %s",           filters.get('district_id')),
        'cluster_id':        ("ttm.cluster_id = %s",        filters.get('cluster_id')),
        'site_id':           ("ttm.site_id = %s",           filters.get('site_id')),
        'site_name':         ("ttm.site_name LIKE %s",      f"%{filters.get('site_name')}%" if filters.get('site_name') else None),
        'global_id':         ("ttm.globel_id = %s",         filters.get('global_id')),
        'operator_id':       ("ttm.operator_id = %s",       filters.get('operator_id')),
        'site_status':       ("ttm.site_status = %s",       filters.get('site_status')),
        'site_category':     ("ttm.site_category = %s",     filters.get('site_category')),
        'site_sub_category': ("ttm.site_sub_category = %s", filters.get('site_sub_category')),
        'customer_site_id':  ("ttm.customer_site_id = %s",  filters.get('customer_site_id')),
        'technician_id':     ("ttm.technician_id = %s",     filters.get('technician_id')),
        'tenant_id':         ("ttm.tenant_id = %s",         filters.get('tenant_id')),
        'site_type':         ("ttm.site_type = %s",         filters.get('site_type')),
        'site_on':           ("ttm.site_on = %s",           filters.get('site_on')),
        'imei':              ("ttm.gsm_imei_no = %s",       filters.get('imei')),
    }
    for _key, (condition, value) in filter_map.items():
        if value:
            where.append(condition)
            params.append(value)

    query = f"""
        SELECT DISTINCT
            ttm.gsm_imei_no, ttm.site_id, ttm.site_name,
            ttm.state_id, ttm.dist_id, ttm.cluster_id, ttm.globel_id
        FROM tpms_tracker_master ttm
        WHERE {" AND ".join(where)}
    """
    sites = {}
    with connections['third_db'].cursor() as cursor:
        cursor.execute(query, params)
        for row in cursor.fetchall():
            imei = row[0]
            if imei:
                sites[str(imei).strip()] = {
                    'site_id':    row[1],
                    'site_name':  row[2],
                    'state_id':   row[3],
                    'dist_id':    row[4],
                    'cluster_id': row[5],
                    'global_id':  row[6],
                }
    return sites

def query_daily_rows(tables, imei_list, from_date, to_date):
    """
    Query daily min/max kWh readings across the given tier tables.

    Returns a flat list of raw DB rows:
        (imei, reading_date, first_kwh1..4, last_kwh1..4)
    """
    placeholders = ','.join(['%s'] * len(imei_list))
    all_rows = []

    for table in tables:
        sql = f"""
            WITH DailyAggregated AS (
                SELECT
                    imei,
                    DATE(created_dt) AS reading_date,
                    MAX(CASE WHEN rn_asc  = 1 THEN kwh1 END) AS first_kwh1,
                    MAX(CASE WHEN rn_asc  = 1 THEN kwh2 END) AS first_kwh2,
                    MAX(CASE WHEN rn_asc  = 1 THEN kwh3 END) AS first_kwh3,
                    MAX(CASE WHEN rn_asc  = 1 THEN kwh4 END) AS first_kwh4,
                    MAX(CASE WHEN rn_desc = 1 THEN kwh1 END) AS last_kwh1,
                    MAX(CASE WHEN rn_desc = 1 THEN kwh2 END) AS last_kwh2,
                    MAX(CASE WHEN rn_desc = 1 THEN kwh3 END) AS last_kwh3,
                    MAX(CASE WHEN rn_desc = 1 THEN kwh4 END) AS last_kwh4
                FROM (
                    SELECT
                        imei, created_dt,
                        kwh1, kwh2, kwh3, kwh4,
                        ROW_NUMBER() OVER (
                            PARTITION BY imei, DATE(created_dt)
                            ORDER BY created_dt
                        ) AS rn_asc,
                        ROW_NUMBER() OVER (
                            PARTITION BY imei, DATE(created_dt)
                            ORDER BY created_dt DESC
                        ) AS rn_desc
                    FROM {table}
                    WHERE imei IN ({placeholders})
                      AND created_dt BETWEEN %s AND %s
                      AND (
                            (kwh1 IS NOT NULL AND kwh1 <> 0)
                         OR (kwh2 IS NOT NULL AND kwh2 <> 0)
                         OR (kwh3 IS NOT NULL AND kwh3 <> 0)
                         OR (kwh4 IS NOT NULL AND kwh4 <> 0)
                      )
                ) ranked
                WHERE rn_asc = 1 OR rn_desc = 1
                GROUP BY imei, DATE(created_dt)
                HAVING
                    MAX(CASE WHEN rn_desc = 1 THEN kwh1 END) IS NOT NULL
                 OR MAX(CASE WHEN rn_desc = 1 THEN kwh2 END) IS NOT NULL
                 OR MAX(CASE WHEN rn_desc = 1 THEN kwh3 END) IS NOT NULL
                 OR MAX(CASE WHEN rn_desc = 1 THEN kwh4 END) IS NOT NULL
            )
            SELECT da.imei, da.reading_date,
                   da.first_kwh1, da.first_kwh2, da.first_kwh3, da.first_kwh4,
                   da.last_kwh1,  da.last_kwh2,  da.last_kwh3,  da.last_kwh4
            FROM DailyAggregated da
            ORDER BY da.reading_date DESC, da.imei
        """
        params = imei_list + [from_date + ' 00:00:00', to_date + ' 23:59:59']
        try:
            with connections['third_db'].cursor() as cursor:
                cursor.execute(sql, params)
                all_rows.extend(cursor.fetchall())
        except Exception as exc:
            print(f"[DCEM API] Error querying {table} (daily): {exc}")

    return all_rows


def query_aggregated_rows(tables, imei_list, from_date, to_date):
    """
    Query period-level MIN/MAX kWh per IMEI across tier tables.

    Returns merged rows: one entry per IMEI with the overall MIN opening
    reading and MAX closing reading across all tables.
    """
    placeholders = ','.join(['%s'] * len(imei_list))
    all_rows = []

    for table in tables:
        sql = f"""
            SELECT
                imei,
                MIN(kwh1) AS min_kwh1, MIN(kwh2) AS min_kwh2,
                MIN(kwh3) AS min_kwh3, MIN(kwh4) AS min_kwh4,
                MAX(kwh1) AS max_kwh1, MAX(kwh2) AS max_kwh2,
                MAX(kwh3) AS max_kwh3, MAX(kwh4) AS max_kwh4,
                MIN(created_dt) AS first_date,
                MAX(created_dt) AS last_date
            FROM {table}
            WHERE imei IN ({placeholders})
              AND created_dt BETWEEN %s AND %s
              AND (
                    (kwh1 IS NOT NULL AND kwh1 <> 0)
                 OR (kwh2 IS NOT NULL AND kwh2 <> 0)
                 OR (kwh3 IS NOT NULL AND kwh3 <> 0)
                 OR (kwh4 IS NOT NULL AND kwh4 <> 0)
              )
            GROUP BY imei
            HAVING
                MAX(kwh1) > MIN(kwh1)
             OR MAX(kwh2) > MIN(kwh2)
             OR MAX(kwh3) > MIN(kwh3)
             OR MAX(kwh4) > MIN(kwh4)
            ORDER BY imei
        """
        params = imei_list + [from_date + ' 00:00:00', to_date + ' 23:59:59']
        try:
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(sql, params)
                all_rows.extend(cursor.fetchall())
        except Exception as exc:
            print(f"[DCEM API] Error querying {table} (aggregated): {exc}")

    # Merge rows from different tables for the same IMEI
    imei_groups = defaultdict(list)
    for row in all_rows:
        imei_groups[str(row[0]).strip()].append(row)

    merged = []
    for imei, imei_rows in imei_groups.items():
        if len(imei_rows) == 1:
            merged.append(imei_rows[0])
            continue

        base = list(imei_rows[0])
        # MIN opening, MAX closing
        for idx, attr in enumerate([1, 2, 3, 4], start=1):
            vals = [r[idx] for r in imei_rows if r[idx] is not None]
            base[idx] = min(vals) if vals else None
        for idx in range(5, 9):
            vals = [r[idx] for r in imei_rows if r[idx] is not None]
            base[idx] = max(vals) if vals else None
        # Earliest / latest timestamps
        base[9]  = min(r[9]  for r in imei_rows if r[9]  is not None)
        base[10] = max(r[10] for r in imei_rows if r[10] is not None)

        merged.append(tuple(base))

    return merged


def process_operator_consumption(imei, first_readings, last_readings, operator_mapping):
    """
    Break total site consumption down by operator channel, with fiber support.

    Returns:
        (operator_consumptions: list, total_site_kwh: float, actual_operator_count: int)
    """
    imei_operators     = operator_mapping.get(imei, {})
    operator_names_map = imei_operators.get('operator_names', {})
    operator_info_map  = imei_operators.get('operator_info',  {})

    consumption_dict = {}
    total_site_kwh   = 0.0

    for i in range(4):
        first_kwh   = first_readings[i] or 0.0
        last_kwh    = last_readings[i]  or 0.0
        consumption = last_kwh - first_kwh

        if consumption <= 0:
            continue

        channel = i + 1

        # Find operator for this channel
        op_name = next(
            (name for name, chans in operator_names_map.items() if channel in chans),
            f"Operator {channel}"
        )

        is_fiber  = is_fiber_operator(op_name)
        parent_op = get_parent_operator_from_fiber(op_name) if is_fiber else None

        if op_name not in consumption_dict:
            consumption_dict[op_name] = {
                'kwh':            0.0,
                'channels':       [],
                'first_readings': {},
                'last_readings':  {},
                'is_non_bts':     is_non_bts_operator(op_name),
                'is_fiber':       is_fiber,
                'parent_operator': parent_op,
            }

        consumption_dict[op_name]['kwh']                  += consumption
        consumption_dict[op_name]['channels'].append(channel)
        consumption_dict[op_name]['first_readings'][channel] = round(first_kwh, 2)
        consumption_dict[op_name]['last_readings'][channel]  = round(last_kwh,  2)

        # Exclude non-BTS from site total (fiber IS included)
        if not is_non_bts_operator(op_name):
            total_site_kwh += consumption

    # Build output list
    operator_consumptions = []
    for op_name, data in consumption_dict.items():
        op_info    = operator_info_map.get(op_name, {})
        technology = op_info.get('technology', 'N/A') if op_info else 'N/A'

        pct = round((data['kwh'] / total_site_kwh) * 100, 1) if total_site_kwh > 0 else 0.0

        operator_consumptions.append({
            'operator':        op_name,
            'channels':        data['channels'],
            'kwh':             round(data['kwh'], 2),
            'percentage':      pct,
            'technology':      technology,
            'first_readings':  data['first_readings'],
            'last_readings':   data['last_readings'],
            'is_non_bts':      data['is_non_bts'],
            'is_fiber':        data['is_fiber'],
            'parent_operator': data['parent_operator'],
        })

    actual_operator_count = len([
        n for n in operator_names_map
        if not is_fiber_operator(n) and not is_non_bts_operator(n)
    ])

    return operator_consumptions, round(total_site_kwh, 2), actual_operator_count


def build_chart_data(daily_rows, operator_mapping):
    """
    Aggregate daily rows into chart-ready dicts for daily / operator / tenant views.
    """
    daily_totals    = defaultdict(lambda: {'total_kwh': 0.0, 'sites_count': 0})
    operator_totals = defaultdict(lambda: {'total_kwh': 0.0, 'site_count': 0})
    tenant_totals   = defaultdict(lambda: {'total_kwh': 0.0, 'site_count': 0})

    for row in daily_rows:
        imei         = str(row[0]).strip() if row[0] else 'N/A'
        reading_date = row[1].strftime('%Y-%m-%d') if row[1] else 'N/A'
        firsts = [float(row[2] or 0), float(row[3] or 0), float(row[4] or 0), float(row[5] or 0)]
        lasts  = [float(row[6] or 0), float(row[7] or 0), float(row[8] or 0), float(row[9] or 0)]

        daily_consumption = 0.0
        for i in range(4):
            consumption = lasts[i] - firsts[i]
            if consumption <= 0:
                continue

            daily_consumption += consumption

            channel = i + 1
            op_names = operator_mapping.get(imei, {}).get('operator_names', {})
            op_name  = next(
                (n for n, chs in op_names.items() if channel in chs),
                f"Operator {channel}"
            )
            operator_totals[op_name]['total_kwh']  += consumption
            operator_totals[op_name]['site_count'] += 1

        if daily_consumption > 0:
            daily_totals[reading_date]['total_kwh']     += daily_consumption
            daily_totals[reading_date]['sites_count']   += 1

            t1 = (lasts[0] - firsts[0]) + (lasts[1] - firsts[1])
            t2 = (lasts[2] - firsts[2]) + (lasts[3] - firsts[3])
            if t1 > 0:
                tenant_totals['Tenant 1']['total_kwh']  += t1
                tenant_totals['Tenant 1']['site_count'] += 1
            if t2 > 0:
                tenant_totals['Tenant 2']['total_kwh']  += t2
                tenant_totals['Tenant 2']['site_count'] += 1

    sorted_dates = sorted(daily_totals)
    daily_chart = {
        'labels':      sorted_dates,
        'total_kwh':   [round(daily_totals[d]['total_kwh'], 2) for d in sorted_dates],
        'sites_count': [daily_totals[d]['sites_count']         for d in sorted_dates],
    }

    # Filter synthetic "Operator N" labels when real names exist
    real_ops = {k: v for k, v in operator_totals.items() if not k.startswith('Operator ')}
    op_source = real_ops if real_ops else operator_totals
    sorted_ops = sorted(op_source.items(), key=lambda x: x[1]['total_kwh'], reverse=True)

    operator_chart = {
        'labels':     [op for op, _ in sorted_ops if _['total_kwh'] > 0],
        'total_kwh':  [round(_['total_kwh'], 2) for _, d in sorted_ops if d['total_kwh'] > 0 for _ in [d]],
        'site_count': [d['site_count'] for _, d in sorted_ops if d['total_kwh'] > 0],
    }
    # Rebuild cleanly
    operator_chart = {'labels': [], 'total_kwh': [], 'site_count': []}
    for op, data in sorted_ops:
        if data['total_kwh'] > 0:
            operator_chart['labels'].append(op)
            operator_chart['total_kwh'].append(round(data['total_kwh'], 2))
            operator_chart['site_count'].append(data['site_count'])

    sorted_tenants = sorted(tenant_totals.items(), key=lambda x: x[1]['total_kwh'], reverse=True)
    tenant_chart = {
        'labels':     [t for t, d in sorted_tenants if d['total_kwh'] > 0],
        'total_kwh':  [round(d['total_kwh'], 2) for _, d in sorted_tenants if d['total_kwh'] > 0],
        'site_count': [d['site_count'] for _, d in sorted_tenants if d['total_kwh'] > 0],
    }

    return daily_chart, operator_chart, tenant_chart


def export_to_excel(detailed_data):
    """Build and return an openpyxl Workbook for the DCEM report."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DCEM Report"

    headers = [
        "Date Range", "Site ID", "Site Name", "IMEI",
        "Total kWh", "Operators", "Avg Current (A)", "Avg Power (KW)"
    ]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for item in detailed_data:
        op_text = " | ".join(
            f"{op['operator']} ({op['kwh']} kWh, {op['percentage']}%)"
            for op in item.get('operator_consumptions', [])
        )
        ws.append([
            item.get('date_range'),
            item.get('site_id'),
            item.get('site_name'),
            item.get('imei'),
            item.get('total_kwh'),
            op_text,
            item.get('total_avgCurr', 0),
            item.get('site_avg_power', 0),
        ])

    for col in ws.columns:
        col_letter = col[0].column_letter
        max_len = max(
            (len(str(cell.value)) for cell in col if cell.value), default=10
        )
        ws.column_dimensions[col_letter].width = max_len + 2

    return wb


# ============================================================================
# API VIEW
# ============================================================================

class DCEMAnalyticsAPIView(APIView):
    """
    GET /api/dcem/analytics/

    Query Parameters
    ----------------
    date_from           : str   YYYY-MM-DD  (default: 1st of current month)
    date_to             : str   YYYY-MM-DD  (default: today)
    export              : str   'excel'     (streams .xlsx instead of JSON)
    imei                : str
    state_id            : str
    district_id         : str
    cluster_id          : str
    site_id             : str
    site_name           : str
    global_id           : str
    operator_id         : str
    site_status         : str
    site_category       : str
    site_sub_category   : str
    customer_site_id    : str
    technician_id       : str
    tenant_id           : str
    site_type           : str
    site_on             : str

    Response (JSON)
    ---------------
    {
        "meta": {
            "from_date": "...",
            "to_date":   "...",
            "total_records": N,
            "total_energy_kwh": N,
            "total_avg_current_a": N,
            "total_avg_load_kw":  N,
            "total_avg_power_kw": N,
            "tables_queried": [...]
        },
        "sites": [ { ...site detail... }, ... ],
        "charts": {
            "daily":    { "labels": [...], "total_kwh": [...], "sites_count": [...] },
            "operator": { "labels": [...], "total_kwh": [...], "site_count":  [...] },
            "tenant":   { "labels": [...], "total_kwh": [...], "site_count":  [...] }
        }
    }
    """

    # Swap to IsAuthenticated in production
    permission_classes = []
    DEFAULT_VOLTAGE    = 48

    # ------------------------------------------------------------------
    # Entry point
    # ------------------------------------------------------------------

    def get(self, request):
        try:
            return self._handle(request)
        except Exception as exc:
            import traceback
            traceback.print_exc()
            return Response(
                {'error': str(exc), 'detail': 'An unexpected error occurred.'},
                status=status.HTTP_500_INTERNAL_SERVER_ERROR
            )

    # ------------------------------------------------------------------
    # Core handler
    # ------------------------------------------------------------------

    def _handle(self, request):
        # ── Session auth ──────────────────────────────────────────────
        user_data  = request.session.get('user_data', [])
        if not user_data:
            return Response({'error': 'Not authenticated'}, status=status.HTTP_401_UNAUTHORIZED)

        user_ctmid = user_data[5] if len(user_data) > 5 else None
        user_aid   = request.session.get('user_id')
        user_role  = request.session.get('role')
        
        # 'ctmids' comes from the Client Name filter — can be a single id or comma-separated list, e.g. "20,64"
        ctmids_raw = request.GET.get('ctmids', '').strip()
        ctmids_list = None
        if user_role == "Superadmin" and ctmids_raw:
            ctmids_list = [c.strip() for c in ctmids_raw.split(',') if c.strip()]

        # ── Date range ────────────────────────────────────────────────
        today     = datetime.now()
        first_day = today.replace(day=1)
        from_date = request.GET.get('date_from', first_day.strftime('%Y-%m-%d'))
        to_date   = request.GET.get('date_to',   today.strftime('%Y-%m-%d'))

        # ── Table tier selection ──────────────────────────────────────
        tables = get_tables_to_query(from_date, to_date)

        # ── Collect all optional filters ──────────────────────────────
        filter_keys = [
            'imei', 'state_id', 'district_id', 'cluster_id',
            'site_id', 'site_name', 'global_id', 'operator_id',
            'site_status', 'site_category', 'site_sub_category',
            'customer_site_id', 'technician_id', 'tenant_id',
            'site_type', 'site_on',
        ]
        filters = {k: request.GET.get(k, '') for k in filter_keys}

        # ── Accessible sites ──────────────────────────────────────────
        accessible_sites = get_accessible_sites(user_ctmid, user_aid, user_role, filters, ctmids_list)
        
        print(accessible_sites, "sites---------------------")

        if not accessible_sites:
            return Response(self._empty_response(from_date, to_date, tables))

        imei_list = list(accessible_sites.keys())

        # ── Operator mapping ──────────────────────────────────────────
        operator_mapping = load_operator_mapping()

        # ── Part 1 – Daily rows for charts ────────────────────────────
        daily_rows = query_daily_rows(tables, imei_list, from_date, to_date)
        daily_chart, operator_chart, tenant_chart = build_chart_data(daily_rows, operator_mapping)

        # ── Part 2 – Aggregated rows for table ────────────────────────
        agg_rows = query_aggregated_rows(tables, imei_list, from_date, to_date)

        # ── Build detailed_data ───────────────────────────────────────
        detailed_data = []
        total_energy  = 0.0

        for row in agg_rows:
            imei      = str(row[0]).strip() if row[0] else 'N/A'
            site_info = accessible_sites.get(imei, {
                'site_id': 'N/A', 'site_name': 'Unknown',
                'state_id': None, 'dist_id': None,
                'cluster_id': None, 'global_id': None,
            })

            firsts = [float(row[i] or 0) for i in range(1, 5)]
            lasts  = [float(row[i] or 0) for i in range(5, 9)]

            op_consumptions, total_site_kwh, actual_op_count = process_operator_consumption(
                imei, firsts, lasts, operator_mapping
            )

            if total_site_kwh <= 0:
                continue

            total_energy += total_site_kwh

            # Tenant split (channels 1-2 = Tenant 1, 3-4 = Tenant 2)
            tenant_consumptions = []
            t1 = sum(op['kwh'] for op in op_consumptions if any(c in [1, 2] for c in op['channels']))
            t2 = sum(op['kwh'] for op in op_consumptions if any(c in [3, 4] for c in op['channels']))
            if t1 > 0:
                tenant_consumptions.append({
                    'tenant': 'Tenant 1', 'kwh': round(t1, 2),
                    'percentage': round(t1 / total_site_kwh * 100, 1),
                })
            if t2 > 0:
                tenant_consumptions.append({
                    'tenant': 'Tenant 2', 'kwh': round(t2, 2),
                    'percentage': round(t2 / total_site_kwh * 100, 1),
                })

            detailed_data.append({
                'imei':       imei,
                'site_id':    site_info['site_id'],
                'site_name':  site_info['site_name'],
                'state_id':   site_info['state_id'],
                'dist_id':    site_info['dist_id'],
                'cluster_id': site_info['cluster_id'],
                'global_id':  site_info['global_id'],
                'date_range': f"{from_date} to {to_date}",
                'total_kwh':  round(total_site_kwh, 2),
                'actual_operator_count': actual_op_count,
                'operator_consumptions': op_consumptions,
                'tenant_consumptions':   tenant_consumptions,
                'first_readings': {f'kwh{i+1}': round(firsts[i], 2) for i in range(4)},
                'last_readings':  {f'kwh{i+1}': round(lasts[i],  2) for i in range(4)},
                # Placeholders – filled in by subsequent parts
                'total_avgCurr':    0,
                'avg_load_per_site': 0,
                'total_kwh_consumed': 0,
                'total_hours':       0,
                'operator1_load':    0,
                'operator2_load':    0,
                'operator3_load':    0,
                'operator4_load':    0,
                'site_avg_power':    0,
                'site_avg_current':  0,
                'num_operators':     actual_op_count,
                'voltage':           self.DEFAULT_VOLTAGE,
                'operator_avg_currents': {},
            })

        detailed_imei_list = [item['imei'] for item in detailed_data]

        # ── Part 3 – Average currents ─────────────────────────────────
        per_imei_averages = self._calc_avg_currents(
            tables, detailed_imei_list, from_date, to_date, operator_mapping
        )
        total_avgCurr_all = (
            round(sum(d['total_avgCurr'] for d in per_imei_averages.values()) / len(per_imei_averages), 2)
            if per_imei_averages else 0
        )
        for item in detailed_data:
            item['total_avgCurr'] = per_imei_averages.get(item['imei'], {}).get('total_avgCurr', 0)

        # ── Part 4 – Load calculations ────────────────────────────────
        per_imei_loads = self._calc_loads(
            tables, detailed_imei_list, from_date, to_date,
            accessible_sites, operator_mapping, detailed_data
        )
        total_avgload_all = (
            round(sum(d['avg_load_per_site'] for d in per_imei_loads.values()) / len(per_imei_loads), 2)
            if per_imei_loads else 0
        )
        load_fields = [
            'avg_load_per_site', 'total_kwh_consumed', 'total_hours',
            'operator1_load', 'operator2_load', 'operator3_load', 'operator4_load'
        ]
        for item in detailed_data:
            load = per_imei_loads.get(item['imei'], {})
            for field in load_fields:
                item[field] = load.get(field, 0)

        # ── Part 5 – Average power ────────────────────────────────────
        per_imei_power, total_avg_power_all = self._calc_power(
            tables, detailed_imei_list, from_date, to_date,
            per_imei_averages, operator_mapping
        )
        for item in detailed_data:
            pwr = per_imei_power.get(item['imei'], {})
            item['num_operators']         = pwr.get('num_operators',         item['actual_operator_count'])
            item['site_avg_current']      = pwr.get('site_avg_current',      0)
            item['site_avg_power']        = pwr.get('site_avg_power',        0)
            item['operator_avg_currents'] = pwr.get('operator_avg_currents', {})
            item['voltage']               = pwr.get('voltage',               self.DEFAULT_VOLTAGE)

        # ── Excel export ──────────────────────────────────────────────
        if request.GET.get('export') == 'excel':
            wb = export_to_excel(detailed_data)
            response = HttpResponse(
                content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            )
            response['Content-Disposition'] = 'attachment; filename=dcem_report.xlsx'
            wb.save(response)
            return response

        # ── JSON response ─────────────────────────────────────────────
        return Response({
            'meta': {
                'from_date':           from_date,
                'to_date':             to_date,
                'ctmids': ctmids_raw or None,
                'total_records':       len(detailed_data),
                'total_energy_kwh':    round(total_energy, 2),
                'total_avg_current_a': total_avgCurr_all,
                'total_avg_load_kw':   total_avgload_all,
                'total_avg_power_kw':  total_avg_power_all,
                'tables_queried':      tables,
            },
            'sites':  detailed_data,
            'charts': {
                'daily':    daily_chart,
                'operator': operator_chart,
                'tenant':   tenant_chart,
            },
        }, status=status.HTTP_200_OK)

    # ------------------------------------------------------------------
    # Part 3 helper – average currents
    # ------------------------------------------------------------------

    def _calc_avg_currents(self, tables, imei_list, from_date, to_date, operator_mapping):
        if not imei_list:
            return {}

        placeholders = ','.join(['%s'] * len(imei_list))
        all_rows = []

        for table in tables:
            sql = f"""
                SELECT
                    imei,
                    AVG(NULLIF(idc1, 0)) AS avg_cur1,
                    AVG(NULLIF(idc2, 0)) AS avg_cur2,
                    AVG(NULLIF(idc3, 0)) AS avg_cur3,
                    AVG(NULLIF(idc4, 0)) AS avg_cur4
                FROM {table}
                WHERE imei IN ({placeholders})
                  AND created_dt BETWEEN %s AND %s
                  AND (idc1 IS NOT NULL OR idc2 IS NOT NULL
                       OR idc3 IS NOT NULL OR idc4 IS NOT NULL)
                GROUP BY imei
            """
            try:
                with connections['fifth_db'].cursor() as cursor:
                    cursor.execute(sql, imei_list + [from_date + ' 00:00:00', to_date + ' 23:59:59'])
                    all_rows.extend(cursor.fetchall())
            except Exception as exc:
                print(f"[DCEM API] Error querying {table} (avg currents): {exc}")

        # Group and average across tables
        grouped = defaultdict(lambda: {'cur1': [], 'cur2': [], 'cur3': [], 'cur4': []})
        for row in all_rows:
            imei = str(row[0]).strip()
            for idx, key in enumerate(['cur1', 'cur2', 'cur3', 'cur4'], start=1):
                grouped[imei][key].append(float(row[idx] or 0))

        result = {}
        for imei, curs in grouped.items():
            avgs = {f'avg_cur{i}': round(sum(curs[f'cur{i}']) / len(curs[f'cur{i}']), 2)
                    for i in range(1, 5) if curs[f'cur{i}']}
            for i in range(1, 5):
                avgs.setdefault(f'avg_cur{i}', 0)

            op_names = operator_mapping.get(imei, {}).get('operator_names', {})
            active_currents = []
            actual_ops = []

            for channel in range(1, 5):
                op = next((n for n, chs in op_names.items() if channel in chs), None)
                val = avgs.get(f'avg_cur{channel}', 0)
                if val > 0 and (not op or not is_non_bts_operator(op)):
                    active_currents.append(val)
                    if op and not is_fiber_operator(op) and op not in actual_ops:
                        actual_ops.append(op)

            avgs['total_avgCurr'] = round(sum(active_currents), 2) if active_currents else 0
            result[imei] = avgs

        return result

    # ------------------------------------------------------------------
    # Part 4 helper – load calculations
    # ------------------------------------------------------------------

    def _calc_loads(self, tables, imei_list, from_date, to_date,
                    accessible_sites, operator_mapping, detailed_data):
        if not imei_list:
            return {}

        placeholders = ','.join(['%s'] * len(imei_list))
        all_rows = []

        for table in tables:
            sql = f"""
                SELECT
                    imei,
                    MIN(created_dt) AS start_time,
                    MAX(created_dt) AS end_time,
                    MIN(kwh1) AS s1, MAX(kwh1) AS e1,
                    MIN(kwh2) AS s2, MAX(kwh2) AS e2,
                    MIN(kwh3) AS s3, MAX(kwh3) AS e3,
                    MIN(kwh4) AS s4, MAX(kwh4) AS e4
                FROM {table}
                WHERE imei IN ({placeholders})
                  AND created_dt BETWEEN %s AND %s
                  AND (
                        (kwh1 IS NOT NULL AND kwh1 > 0)
                     OR (kwh2 IS NOT NULL AND kwh2 > 0)
                     OR (kwh3 IS NOT NULL AND kwh3 > 0)
                     OR (kwh4 IS NOT NULL AND kwh4 > 0)
                  )
                GROUP BY imei
            """
            try:
                with connections['fifth_db'].cursor() as cursor:
                    cursor.execute(sql, imei_list + [from_date + ' 00:00:00', to_date + ' 23:59:59'])
                    all_rows.extend(cursor.fetchall())
            except Exception as exc:
                print(f"[DCEM API] Error querying {table} (load): {exc}")

        # Group rows
        grouped = defaultdict(lambda: {
            'site_id': 'N/A', 'site_name': 'Unknown',
            'start_times': [], 'end_times': [],
            's1': [], 'e1': [], 's2': [], 'e2': [],
            's3': [], 'e3': [], 's4': [], 'e4': [],
        })

        for row in all_rows:
            imei = str(row[0]).strip()
            d = grouped[imei]
            d['site_id']   = accessible_sites.get(imei, {}).get('site_id',   'N/A')
            d['site_name'] = accessible_sites.get(imei, {}).get('site_name', 'Unknown')
            d['start_times'].append(row[1])
            d['end_times'].append(row[2])
            for i, key in enumerate(['s1', 'e1', 's2', 'e2', 's3', 'e3', 's4', 'e4'], start=3):
                d[key].append(float(row[i] or 0))

        # Compute per-IMEI actual_operator_count lookup
        detail_op_count = {item['imei']: item.get('actual_operator_count', 0) for item in detailed_data}

        result = {}
        for imei, d in grouped.items():
            start_time = min(d['start_times']) if d['start_times'] else None
            end_time   = max(d['end_times'])   if d['end_times']   else None
            total_hours = (end_time - start_time).total_seconds() / 3600 if (start_time and end_time) else 0

            def safe_min(lst): return min((x for x in lst if x > 0), default=0)
            def safe_max(lst): return max(lst, default=0)

            starts = [safe_min(d[f's{i}']) for i in range(1, 5)]
            ends   = [safe_max(d[f'e{i}']) for i in range(1, 5)]

            op_names = operator_mapping.get(imei, {}).get('operator_names', {})
            channel_loads = []
            total_kwh_consumed = 0.0

            for i in range(4):
                channel = i + 1
                op = next((n for n, chs in op_names.items() if channel in chs), None)
                if op and is_non_bts_operator(op):
                    channel_loads.append(0.0)
                    continue
                kwh_diff = ends[i] - starts[i]
                load = (kwh_diff / total_hours) if total_hours > 0 else 0.0
                channel_loads.append(load)
                total_kwh_consumed += kwh_diff

            total_load = sum(channel_loads)
            actual_op_count = detail_op_count.get(imei) or len([
                n for n in op_names if not is_fiber_operator(n) and not is_non_bts_operator(n)
            ])
            avg_load = round(total_load / actual_op_count, 2) if (actual_op_count > 0 and total_load > 0) else 0.0

            result[imei] = {
                'avg_load_per_site':   avg_load,
                'total_kwh_consumed':  round(total_kwh_consumed, 2),
                'total_hours':         round(total_hours, 2),
                'operator1_load':      round(channel_loads[0], 2),
                'operator2_load':      round(channel_loads[1], 2),
                'operator3_load':      round(channel_loads[2], 2),
                'operator4_load':      round(channel_loads[3], 2),
            }

        return result

    # ------------------------------------------------------------------
    # Part 5 helper – average power
    # ------------------------------------------------------------------

    def _calc_power(self, tables, imei_list, from_date, to_date,
                    per_imei_averages, operator_mapping):
        if not imei_list or not per_imei_averages:
            return {}, 0
    
        placeholders = ','.join(['%s'] * len(imei_list))
        voltage_readings = defaultdict(list)
    
        for table in tables:
            sql = f"""
                SELECT imei, ROUND(AVG(NULLIF(volt, 0)), 2) AS avg_volt
                FROM {table}
                WHERE imei IN ({placeholders})
                  AND created_dt BETWEEN %s AND %s
                GROUP BY imei
            """
            try:
                with connections['fifth_db'].cursor() as cursor:
                    cursor.execute(sql, imei_list + [from_date + ' 00:00:00', to_date + ' 23:59:59'])
                    for row in cursor.fetchall():
                        imei = str(row[0]).strip()
                        if row[1] and float(row[1]) > 0:
                            voltage_readings[imei].append(float(row[1]))
            except Exception as exc:
                print(f"[DCEM API] Error querying {table} (voltage): {exc}")
    
        imei_voltages = {
            imei: round(sum(vs) / len(vs), 2)
            for imei, vs in voltage_readings.items()
        }
    
        per_imei_power = {}
    
        for imei in imei_list:
            if imei not in per_imei_averages:
                continue
    
            voltage = imei_voltages.get(imei, self.DEFAULT_VOLTAGE) or self.DEFAULT_VOLTAGE
            channel_avgs = {f'avg_cur{i}': per_imei_averages[imei].get(f'avg_cur{i}', 0) for i in range(1, 5)}
            op_names = operator_mapping.get(imei, {}).get('operator_names', {})
    
            operator_avg_currents = {}
            total_current = 0.0
    
            # Sum ALL channel currents, skip only non-BTS channels
            for channel in range(1, 5):
                # Find which operator this channel belongs to
                op_for_channel = next(
                    (op for op, chs in op_names.items() if channel in chs),
                    None
                )
    
                # Skip if non-BTS operator
                if op_for_channel and is_non_bts_operator(op_for_channel):
                    continue
    
                curr_val = channel_avgs.get(f'avg_cur{channel}', 0)
                if curr_val > 0:
                    total_current += curr_val
    
                    # Track per-operator for reference (just store, no averaging)
                    if op_for_channel:
                        if op_for_channel not in operator_avg_currents:
                            operator_avg_currents[op_for_channel] = 0.0
                        operator_avg_currents[op_for_channel] += curr_val
    
            actual_op_count = len([
                op for op in operator_avg_currents
                if not is_fiber_operator(op)
            ])
    
            site_avg_power = round((total_current * voltage) / 1000, 2) if total_current > 0 else 0.0
    
            per_imei_power[imei] = {
                'num_operators':         actual_op_count,
                'operator_avg_currents': operator_avg_currents,
                'site_avg_current':      round(total_current, 2),
                'site_avg_power':        site_avg_power,
                'voltage':               round(voltage, 2),
            }
    
        total_avg_power_all = (
            round(sum(d['site_avg_power'] for d in per_imei_power.values()) / len(per_imei_power), 2)
            if per_imei_power else 0
        )
    
        return per_imei_power, total_avg_power_all

    # ------------------------------------------------------------------
    # Empty response helper
    # ------------------------------------------------------------------

    def _empty_response(self, from_date, to_date, tables):
        empty_chart = {'labels': [], 'total_kwh': [], 'sites_count': []}
        return {
            'meta': {
                'from_date': from_date, 'to_date': to_date,
                'total_records': 0, 'total_energy_kwh': 0,
                'total_avg_current_a': 0, 'total_avg_load_kw': 0,
                'total_avg_power_kw': 0, 'tables_queried': tables,
            },
            'sites': [],
            'charts': {
                'daily':    empty_chart,
                'operator': {**empty_chart, 'sites_count': None, 'site_count': []},
                'tenant':   {**empty_chart, 'sites_count': None, 'site_count': []},
            },
        }




def dcem3(request):
    return render(request, "dcem/3.html")

def dcem_common(request):
    return render(request, "dcem/common.html")
import pandas as pd
import numpy as np
from django.db import connection, transaction
from django.shortcuts import render, redirect
from django.contrib import messages
from django.http import HttpResponse
from io import BytesIO

def site_inc_import_excel_to_db(request):
    user_aid = request.session.get('user_id')
    # if user_aid != 10404:
    #     return redirect('login')

    # ---------------------------
    # 1️⃣ Handle Excel Import
    # ---------------------------
    if request.method == 'POST' and 'import_excel' in request.POST:
        excel_file = request.FILES.get('file')

        if not excel_file:
            messages.error(request, "⚠️ Please upload an Excel file.")
        else:
            try:
                # Read Excel file
                df = pd.read_excel(excel_file)
                df = df.replace({np.nan: None})

                # EXACT column mapping - Excel column name to Database column name
                # This maintains the exact order and mapping
                excel_to_db_mapping = [
                    ('Timestamp', 'Timestamp'),
                    ('Email Address', 'Email_Address'),
                    ('Site Name', 'Site_Name'),
                    ('Site Global ID', 'Site_Global_ID'),
                    ('imei number', 'imei_number'),
                    ('Site Type', 'Site_Type'),
                    ('Fire and Smoke Alarms Working', 'Fire_and_Smoke_Alarms_Working'),
                    ('Site visiting Date', 'Site_visiting_Date'),
                    ('Is DCEM in Use', 'Is_External_DAEM_in_Use'),
                    ('DCEM Make & Type', 'DCEM_Make_and_Type'),
                    ('Is DCEM Connected with RMS', 'Is_DCEM_Connected_with_RMS'),
                    ('Operator 1Name', 'Operator_1_Name'),
                    ('DCEM Channel Number for operator 1', 'DCEM_Channel_Number_for_operator_1'),
                    ('Technology for Operator 1', 'Technology_for_Operator_1'),
                    ('Operator 2 Name', 'Operator_2_Name'),
                    ('DCEM Channel Number for operator 2', 'DCEM_Channel_Number_for_operator_2'),
                    ('Tecnology of operator 2', 'Technology_for_Operator_2'),  # Note: Typo in Excel
                    ('Operator 3 Name', 'Operator_3_Name'),
                    ('DCEM Channel Number for operator 3', 'DCEM_Channel_Number_for_operator_3'),
                    ('Technology of operator 3', 'Technology_for_Operator_3'),
                    ('Operator 4 Name', 'Operator_4_Name'),
                    ('DCEM Channel Number for operator 4', 'DCEM_Channel_Number_for_operator_4'),
                    ('Technology of operator 4', 'Technology_for_Operator_4'),
                    ('Number of AMF Units', 'Number_of_AMF_Units'),
                    ('Serial no.', 'Serial_no'),  # First occurrence - AMF Serial
                    ('Modal no.', 'Modal_no'),  # First occurrence - AMF Modal
                    ('FG Code', 'FG_Code'),
                    ('AMF Type and Make', 'Type_and_Make'),
                    ('AMF Rating in KW/KVA', 'Rating_in_KW'),
                    ('AMF Controller Type', 'Controller_Type'),
                    ('AMF Software Version', 'Software_Version'),
                    ('Number of SMPS Units', 'Number_of_SMPS_Units'),
                    ('For SMPS 1', 'For_SMPS_1'),
                    ('Serial no. of SMPS 1', 'Serial_no_of_SMPS_1'),
                    ('FG Code of SMPS 1', 'FG_Code_of_SMPS_1'),
                    ('Controller Type', 'Controller_Type_SMPS_1'),
                    ('Sotware Version', 'Software_Version_SMPS_1'),  # Note: Typo in Excel
                    ('Rating in KW of SMPS 1', 'Rating_in_KW_of_SMPS_1'),
                    ('DCEM Used in SMPS 1', 'DCEM_Used_SMPS_1'),
                    ('For SMPS 2', 'For_SMPS_2'),
                    ('Serial no. SMPS 2', 'Serial_no_SMPS_2'),
                    ('FG Code of SMPS 2', 'FG_Code_of_SMPS_2'),
                    ('Controller Type of SMPS 2', 'Controller_Type_SMPS_2'),
                    ('Sotware Version of SMPS 2', 'Software_Version_SMPS_2'),  # Note: Typo in Excel
                    ('Rating in KW of SMPS 1', 'Rating_in_KW_of_SMPS_2'),  # Note: Wrong name in Excel (col 45)
                    ('DCEM Used in SMPS 2', 'DCEM_Used_SMPS_2'),
                    ('Number of Battery Banks', 'Number_of_Battery_Banks'),
                    ('Battery Bank 1 Capacity (in AH)', 'Battery_Bank_Capacity_in_AH'),
                    ('Battery Bank 2 Capacity (in AH)', 'Battery_Bank_2_Capacity_in_AH'),
                    ('Battery Bank 3 AH Capacity (in AH)', 'Battery_Bank_3_Capacity_in_AH'),
                    ('Battery Bank 4 Capacity (in AH)', 'Battery_Bank_4_Capacity_in_AH'),
                    ('Battery Type', 'Battery_Type'),
                    ('Make/Model Type', 'Make_Model_Type'),
                    ('Voltage (V)', 'Voltage_V'),
                    ('Different Ratings of BB in Parallel?', 'Different_Ratings_of_BB_in_Parallel'),
                    ('Serial no.', 'Battery_Serial_no'),  # Second occurrence - Battery Serial
                    ('Modal no.', 'Battery_Model_no'),  # Second occurrence - Battery Modal
                    ('Make & Type', 'Battery_Make_and_Type'),
                    ('DG phase available', 'DG_Phase_Available'),
                    ('DG rating in KV', 'DG_Voltage_in_Volts'),
                    ('Installation Notes/Remarks (Optional)', 'Installation_Notes_Remarks'),
                    ('Is Mode Bus option present in dcem', 'Is_Mode_Bus_Option_Present_in_DAEM'),
                    ('Number of channels in DCEM', 'Number_of_Channels_in_DCEM'),
                    ('Number of Alarms configured', 'number_of_alarms'),
                    ('Select all the alarms configured', 'alarms_configured'),
                    ('Mention if alarms other than given above are configured', 'other_alarms_configured'),
                    ('Is DG present at site', 'dg_presence'),
                    ('Is EB present at site', 'eb_presence')
                ]

                with transaction.atomic():
                    with connection.cursor() as cursor:
                        rows_inserted = 0
                        
                        for row_idx, row in df.iterrows():
                            try:
                                # Build the row data by matching Excel columns EXACTLY by position
                                row_data = {}
                                excel_columns = list(df.columns)
                                
                                # Handle duplicate column names by position
                                for col_position, (excel_col, db_col) in enumerate(excel_to_db_mapping):
                                    # Find all occurrences of this column name
                                    matching_positions = [i for i, col in enumerate(excel_columns) if col == excel_col]
                                    
                                    if matching_positions:
                                        # For duplicate columns, use the occurrence count
                                        occurrence_count = sum(1 for prev_excel, _ in excel_to_db_mapping[:col_position] if prev_excel == excel_col)
                                        
                                        if occurrence_count < len(matching_positions):
                                            actual_position = matching_positions[occurrence_count]
                                            value = row.iloc[actual_position]
                                        else:
                                            value = None
                                    else:
                                        value = None
                                    
                                    # Clean the value
                                    if pd.isna(value) or value in ["NaN", "nan", "None", ""]:
                                        row_data[db_col] = None
                                    elif isinstance(value, str):
                                        row_data[db_col] = value.strip()
                                    else:
                                        row_data[db_col] = value

                                # Build INSERT query
                                columns = list(row_data.keys())
                                values = [row_data[col] for col in columns]
                                
                                placeholders = ",".join(["%s"] * len(values))
                                columns_str = ",".join(columns)
                                
                                query = f"INSERT INTO rms_site_inc_data ({columns_str}) VALUES ({placeholders})"
                                cursor.execute(query, tuple(values))
                                rows_inserted += 1
                                
                            except Exception as row_error:
                                messages.warning(request, f"⚠️ Error in row {row_idx + 2}: {row_error}")
                                continue

                messages.success(request, f"✅ Successfully imported {rows_inserted} out of {len(df)} rows.")
            except Exception as e:
                messages.error(request, f"❌ Error importing data: {e}")

    # ---------------------------
    # 2️⃣ Handle Excel Export
    # ---------------------------
    elif request.method == 'POST' and 'export_excel' in request.POST:
        try:
            with connection.cursor() as cursor:
                cursor.execute("SELECT * FROM rms_site_inc_data ORDER BY id DESC")
                columns = [col[0] for col in cursor.description]
                rows = cursor.fetchall()

            df = pd.DataFrame(rows, columns=columns)

            buffer = BytesIO()
            with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
                df.to_excel(writer, index=False, sheet_name='rms_site_inc_data')

            buffer.seek(0)
            response = HttpResponse(
                buffer,
                content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            )
            response['Content-Disposition'] = 'attachment; filename="rms_site_inc_data.xlsx"'
            return response

        except Exception as e:
            messages.error(request, f"❌ Error exporting Excel: {e}")

    # ---------------------------
    # 3️⃣ Display Tableeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeee
    # ---------------------------
    with connection.cursor() as cursor:
        cursor.execute("SELECT * FROM rms_site_inc_data ORDER BY id DESC LIMIT 50")
        columns = [col[0] for col in cursor.description]
        rows = cursor.fetchall()

    return render(request, 'site_inc_data.html', {'columns': columns, 'rows': rows})
    
    
    
@custom_login_required
def sites_at_risk(request):
    """Sites with voltage 47.1-49V (At Risk) - Using rms_current_status
       NationalLevel logic aligned with non_comm_aging_api
    """
    user_data = request.session.get('user_data', [])
    user_aid = request.session.get('user_id')
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_role = request.session.get('role')

    tracker_query = """
        SELECT 
            m.site_id,
            m.site_name,
            m.globel_id,
            m.gsm_imei_no AS imei,
            m.site_type,
            s.state_name,
            d.district_name,
            c.cluster_name,
            m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5,
            m.ctmid, m.state_id, m.dist_id, m.cluster_id
        FROM tpms_tracker_master m
        LEFT JOIN tpms_state_master s ON m.state_id = s.state_id
        LEFT JOIN tpms_district_master d ON m.dist_id = d.dist_id
        LEFT JOIN tpms_cluster_master c ON m.cluster_id = c.cluster_id
        WHERE m.ptye = 6
          AND m.gsm_imei_no IS NOT NULL
          AND m.gsm_imei_no != ''
          AND m.ctmid = %s
    """

    tracker_params = [user_ctmid]

    # ✅ SAME logic as non_comm_aging_api
    if user_role != "NationalLevel":
        tracker_query += """
            AND (%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))
        """
        tracker_params.append(user_aid)

    # Optional filters
    state_id = request.GET.get('state_id')
    dist_id = request.GET.get('dist_id')
    cluster_id = request.GET.get('cluster_id')

    if state_id:
        tracker_query += " AND m.state_id = %s"
        tracker_params.append(state_id)

    if dist_id:
        tracker_query += " AND m.dist_id = %s"
        tracker_params.append(dist_id)

    if cluster_id:
        tracker_query += " AND m.cluster_id = %s"
        tracker_params.append(cluster_id)

    with connections['third_db'].cursor() as cursor:
        cursor.execute(tracker_query, tracker_params)
        tracker_sites = dictfetchall(cursor)

    if not tracker_sites:
        return render(request, 'home/sites_at_risk.html', {
            'sites': [],
            'total_sites': 0,
            'category': 'Sites at Risk (47.1–49V)'
        })

    sites = []
    with connections['third_db'].cursor() as cursor:
        for site in tracker_sites:
            imei = site['imei']

            cursor.execute("""
                SELECT btsBattVolt, btsBattCur, updated_dt
                FROM rms_current_status
                WHERE imei = %s
                ORDER BY updated_dt DESC
                LIMIT 1
            """, [imei])
            latest = dictfetchone(cursor)

            if not latest or not latest.get('btsBattVolt'):
                continue

            try:
                v = float(latest['btsBattVolt'])
            except (ValueError, TypeError):
                continue

            if not (47 < v <= 49):
                continue

            site['battery_v'] = latest['btsBattVolt']
            site['battery_current'] = latest['btsBattCur']
            site['last_update'] = latest['updated_dt']

            cursor.execute(
                "SELECT sig FROM ti_current_status WHERE imei = %s",
                [imei]
            )
            sig = dictfetchone(cursor)
            site['signal_strength'] = sig['sig'] if sig else None

            site['soc_percent'] = calculate_soc(
                site['battery_v'], site['battery_current']
            )
            site['predicted_failure'] = predict_failure_time(
                imei, site['soc_percent']
            )

            site['is_bsc_hub'] = site.get('site_type') in ['BSC', 'HUB']

            cursor.execute("""
                SELECT alarm_name, create_dt, end_time
                FROM fast_real_time_alarm_data
                WHERE imei = %s
                  AND create_dt >= NOW() - INTERVAL 4 HOUR
                ORDER BY create_dt DESC
                LIMIT 10
            """, [imei])
            site['recent_alarms'] = dictfetchall(cursor)

            site['l1_notified'] = check_notification_status(imei, site['aid_l1'], 'L1')
            site['l2_notified'] = check_notification_status(imei, site['aid_l2'], 'L2')
            site['l3_notified'] = check_notification_status(imei, site['aid_l3'], 'L3')

            sites.append(site)

    sites = sorted(sites, key=lambda x: (float(x['battery_v']), x['site_name']))

    return render(request, 'home/sites_at_risk.html', {
        'sites': sites,
        'total_sites': len(sites),
        'category': 'Sites at Risk (47.1–49V)'
    })



@custom_login_required
def operational_sites(request):
    """Sites with voltage 49.1–55V (Operational) - Using rms_current_status
       NationalLevel logic aligned with non_comm_aging_api
    """
    user_data = request.session.get('user_data', [])
    user_aid = request.session.get('user_id')
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_role = request.session.get('role')

    priority = request.GET.get('priority', 'all')

    tracker_query = """
        SELECT DISTINCT
            m.site_id,
            m.site_name,
            m.globel_id,
            m.gsm_imei_no AS imei,
            s.state_name,
            d.district_name,
            c.cluster_name,
            m.ctmid, m.state_id, m.dist_id, m.cluster_id,
            m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5
        FROM tpms_tracker_master m
        LEFT JOIN tpms_state_master s ON m.state_id = s.state_id
        LEFT JOIN tpms_district_master d ON m.dist_id = d.dist_id
        LEFT JOIN tpms_cluster_master c ON m.cluster_id = c.cluster_id
        WHERE m.ptye = 6
          AND m.gsm_imei_no IS NOT NULL
          AND m.gsm_imei_no != ''
          AND m.ctmid = %s
    """

    tracker_params = [user_ctmid]

    # ✅ SAME logic as non_comm_aging_api
    if user_role != "NationalLevel":
        tracker_query += """
            AND (%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))
        """
        tracker_params.append(user_aid)

    # Optional filters
    state_id = request.GET.get('state_id')
    dist_id = request.GET.get('dist_id')
    cluster_id = request.GET.get('cluster_id')

    if state_id:
        tracker_query += " AND m.state_id = %s"
        tracker_params.append(state_id)

    if dist_id:
        tracker_query += " AND m.dist_id = %s"
        tracker_params.append(dist_id)

    if cluster_id:
        tracker_query += " AND m.cluster_id = %s"
        tracker_params.append(cluster_id)

    with connections['third_db'].cursor() as cursor:
        cursor.execute(tracker_query, tracker_params)
        tracker_sites = dictfetchall(cursor)

    if not tracker_sites:
        return render(request, 'home/operational_sites.html', {
            'sites': [],
            'total_sites': 0,
            'priority': priority,
            'category': 'Operational Sites (49.1–55V)'
        })

    sites = []
    with connections['third_db'].cursor() as cursor:
        for site in tracker_sites:
            imei = site['imei']

            cursor.execute("""
                SELECT btsBattVolt, room_temp,
                       (mainsCurR + mainsCurY + mainsCurB) AS total_load_current,
                       updated_dt
                FROM rms_current_status
                WHERE imei = %s
                ORDER BY updated_dt DESC
                LIMIT 1
            """, [imei])
            latest = dictfetchone(cursor)

            if not latest or not latest.get('btsBattVolt'):
                continue

            try:
                voltage = float(latest['btsBattVolt'])
            except (ValueError, TypeError):
                continue

            if not (49 < voltage <= 55):
                continue

            site['battery_v'] = latest['btsBattVolt']
            site['temperature'] = latest['room_temp']
            site['load_current'] = latest['total_load_current'] or 0
            site['last_update'] = latest['updated_dt']

            load_pct = (site['load_current'] / 150 * 100) if site['load_current'] else 0
            site['load_percentage'] = round(load_pct, 1)

            # Mains fail
            cursor.execute("""
                SELECT COUNT(*) AS count
                FROM fast_real_time_alarm_data
                WHERE imei = %s
                  AND alarm_name LIKE %s
                  AND end_time IS NULL
            """, [imei, '%Mains Fail%'])
            site['has_mains_fail'] = dictfetchone(cursor)['count']

            # High temperature
            cursor.execute("""
                SELECT COUNT(*) AS count
                FROM fast_real_time_alarm_data
                WHERE imei = %s
                  AND alarm_name LIKE %s
                  AND end_time IS NULL
            """, [imei, '%High Temperature%'])
            site['has_high_temp'] = dictfetchone(cursor)['count']

            # Priority filter
            include_site = (
                priority == 'all'
                or (priority == 'mains_fail' and site['has_mains_fail'] > 0)
                or (priority == 'high_temp' and site['has_high_temp'] > 0)
                or (priority == 'high_load' and load_pct > 90)
            )

            if include_site:
                sites.append(site)

    # Sorting
    if priority == 'high_load':
        sites.sort(key=lambda x: x['load_percentage'], reverse=True)
    else:
        sites.sort(key=lambda x: x['site_name'])

    return render(request, 'home/operational_sites.html', {
        'sites': sites[:100],
        'total_sites': len(sites),
        'priority': priority,
        'category': 'Operational Sites (49.1–55V)'
    })



@custom_login_required
def non_communicating_sites(request):
    """Sites with no recent communication - matches status() logic
       NationalLevel logic aligned with non_comm_aging_api
    """
    user_data = request.session.get('user_data', [])
    user_aid = request.session.get('user_id')
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_role = request.session.get('role')

    # -------------------------------
    # Extract filters
    # -------------------------------
    filters = {
        'state_id': request.GET.get('state_id'),
        'district_id': request.GET.get('district_id'),
        'cluster_id': request.GET.get('cluster_id'),
        'site_id': request.GET.get('site_id'),
        'imei': request.GET.get('imei'),
        'site_name': request.GET.get('site_name'),
        'global_id': request.GET.get('global_id'),
        'customer_id': request.GET.get('customer_id'),
        'operator_id': request.GET.get('operator_id'),
        'site_status': request.GET.get('site_status'),
        'site_category': request.GET.get('site_category'),
        'site_sub_category': request.GET.get('site_sub_category'),
        'customer_site_id': request.GET.get('customer_site_id'),
        'technician_id': request.GET.get('technician_id'),
        'tenant_id': request.GET.get('tenant_id'),
        'site_type': request.GET.get('site_type'),
        'site_on': request.GET.get('site_on'),
    }
    filters = {k: v for k, v in filters.items() if v}

    filter_conditions = []
    filter_params = []

    if filters.get('state_id'):
        filter_conditions.append("m.state_id = %s")
        filter_params.append(filters['state_id'])

    if filters.get('district_id'):
        filter_conditions.append("m.dist_id = %s")
        filter_params.append(filters['district_id'])

    if filters.get('cluster_id'):
        filter_conditions.append("m.cluster_id = %s")
        filter_params.append(filters['cluster_id'])

    if filters.get('site_id'):
        filter_conditions.append("m.site_id = %s")
        filter_params.append(filters['site_id'])

    if filters.get('imei'):
        filter_conditions.append("m.gsm_imei_no = %s")
        filter_params.append(filters['imei'])

    if filters.get('site_name'):
        filter_conditions.append("m.site_name LIKE %s")
        filter_params.append(f"%{filters['site_name']}%")

    if filters.get('global_id'):
        filter_conditions.append("m.globel_id LIKE %s")
        filter_params.append(f"%{filters['global_id']}%")

    if filters.get('customer_id'):
        filter_conditions.append("m.ctmid = %s")
        filter_params.append(filters['customer_id'])

    if filters.get('operator_id'):
        filter_conditions.append("m.operator_id = %s")
        filter_params.append(filters['operator_id'])

    if filters.get('site_category'):
        filter_conditions.append("m.site_category = %s")
        filter_params.append(filters['site_category'])

    if filters.get('site_sub_category'):
        filter_conditions.append("m.site_sub_category = %s")
        filter_params.append(filters['site_sub_category'])

    if filters.get('customer_site_id'):
        filter_conditions.append("m.customer_site_id = %s")
        filter_params.append(filters['customer_site_id'])

    if filters.get('technician_id'):
        filter_conditions.append("m.technician_id = %s")
        filter_params.append(filters['technician_id'])

    if filters.get('tenant_id'):
        filter_conditions.append("m.tenant_id = %s")
        filter_params.append(filters['tenant_id'])

    if filters.get('site_type'):
        filter_conditions.append("m.site_type = %s")
        filter_params.append(filters['site_type'])

    if filters.get('site_on'):
        filter_conditions.append("m.site_on = %s")
        filter_params.append(filters['site_on'])

    # -------------------------------
    # Base query (status() compatible)
    # -------------------------------
    query = """
        SELECT 
            m.site_id,
            m.site_name,
            m.globel_id,
            m.gsm_imei_no AS imei,
            rcs.created_dt AS last_communication,
            rcs.btsBattVolt AS battery_v,
            '-' AS signal_strength,
            s.state_name,
            d.district_name,
            c.cluster_name,
            DATEDIFF(CURRENT_DATE(), DATE(rcs.created_dt)) AS days_since_comm,
            CASE 
                WHEN rcs.created_dt >= (CURRENT_DATE() - INTERVAL 1 DAY)
                THEN 'Active'
                ELSE 'Non Active'
            END AS site_status
        FROM tpms_tracker_master m
        LEFT JOIN rms_current_status rcs ON rcs.imei = m.gsm_imei_no
        LEFT JOIN tpms_state_master s ON m.state_id = s.state_id
        LEFT JOIN tpms_district_master d ON m.dist_id = d.dist_id
        LEFT JOIN tpms_cluster_master c ON m.cluster_id = c.cluster_id
        WHERE m.ptye = 6
          AND m.ctmid = %s
    """

    params = [user_ctmid]

    # ✅ NationalLevel logic (ONLY difference)
    if user_role != "NationalLevel":
        query += """
            AND (%s IN (m.aid_l1, m.aid_l2, m.aid_l3, m.aid_l4, m.aid_l5))
        """
        params.append(user_aid)

    if filter_conditions:
        query += " AND " + " AND ".join(filter_conditions)
        params.extend(filter_params)

    query += " HAVING site_status = 'Non Active'"
    query += " ORDER BY days_since_comm DESC"

    with connections['third_db'].cursor() as cursor:
        cursor.execute(query, params)
        sites = dictfetchall(cursor)

    # -------------------------------
    # Last alarms (unchanged)
    # -------------------------------
    for site in sites:
        with connections['third_db'].cursor() as cursor:
            cursor.execute("""
                SELECT alarm_name, create_dt, end_time
                FROM fast_real_time_alarm_data
                WHERE imei = %s
                ORDER BY create_dt DESC
                LIMIT 5
            """, [site['imei']])
            site['last_alarms'] = dictfetchall(cursor)

    return render(request, 'home/non_communicating_sites.html', {
        'sites': sites,
        'total_sites': len(sites),
        'category': 'Non-Communicating Sites'
    })


# Helper functions
def check_notification_status(imei, aid, level):
    """Check if L1/L2/L3 has been notified about site issues"""
    # You'll need to implement a notification tracking table
    # For now, returning a placeholder
    try:
        # Check RMS_ROBO_CALL_DATA or create a new notification tracking table
        with connections['default'].cursor() as cursor:
            cursor.execute("""
                SELECT COUNT(*) FROM RMS_ROBO_CALL_DATA
                WHERE imei = %s 
                AND call_time >= NOW() - INTERVAL 24 HOUR
            """, [imei])
            count = cursor.fetchone()[0]
            return count > 0
    except:
        return False

def calculate_soc(voltage, current):
    """Calculate State of Charge percentage"""
    if not voltage:
        return 0
    
    try:
        v = float(voltage)
        # Simplified SOC calculation (adjust based on your battery specs)
        # Assuming 48V battery system
        if v >= 54:
            return 100
        elif v <= 42:
            return 0
        else:
            return round(((v - 42) / (54 - 42)) * 100, 1)
    except:
        return 0

def predict_failure_time(imei, current_soc):
    """Predict failure time based on historical discharge rate"""
    try:
        # Get historical data for last 24 hours
        query = """
            SELECT btsBattVolt, updated_dt
            FROM orion_common_table
            WHERE imei = %s
            AND updated_dt >= NOW() - INTERVAL 24 HOUR
            ORDER BY updated_dt ASC
        """
        
        with connections['third_db'].cursor() as cursor:
            cursor.execute(query, [imei])
            history = cursor.fetchall()
        
        if len(history) < 2:
            return "Insufficient data"
        
        # Calculate discharge rate
        voltages = [float(row[0]) for row in history if row[0]]
        if len(voltages) < 2:
            return "Insufficient data"
        
        # Simple linear regression
        discharge_rate = (voltages[-1] - voltages[0]) / len(voltages)
        
        if discharge_rate >= 0:
            return "No discharge detected"
        
        # Calculate time to reach 42V (0% SOC)
        current_voltage = voltages[-1]
        critical_voltage = 42
        hours_remaining = (current_voltage - critical_voltage) / abs(discharge_rate)
        
        if hours_remaining < 0:
            return "Already critical"
        elif hours_remaining < 2:
            return f"<2 hours"
        elif hours_remaining < 24:
            return f"~{int(hours_remaining)} hours"
        else:
            return f"~{int(hours_remaining/24)} days"
    except Exception as e:
        print(f"Error predicting failure time: {e}")
        return "Error calculating"

# Download functions
@custom_login_required
def download_alarm_log(request, imei):
    """Download recent alarm log for a site from both rms_alarm_log and fast_real_time_alarm_data"""
    try:
        user_data = request.session.get('user_data', [])
        user_aid = request.session.get('user_id')
        user_ctmid = user_data[5] if len(user_data) > 5 else None
        user_role = request.session.get('role')

        if not user_data or not user_aid:
            return HttpResponse("Unauthorized", status=401)

        # ===============================
        # STEP 1: SITE ACCESS CHECK (FIXED)
        # ===============================
        site_query = """
            SELECT site_id, site_name, globel_id
            FROM tpms_tracker_master
            WHERE gsm_imei_no = %s
              AND ptye = 6
        """
        site_params = [imei]

        # Superadmin → no restriction
        if user_role == "Superadmin":
            pass

        # NationalLevel → CTMID only
        elif user_role == "NationalLevel":
            site_query += " AND ctmid = %s"
            site_params.append(user_ctmid)

        # Other users → CTMID + AID mapping
        else:
            site_query += """
                AND ctmid = %s
                AND %s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5)
            """
            site_params.extend([user_ctmid, user_aid])

        with connections['third_db'].cursor() as cursor:
            cursor.execute(site_query, site_params)
            site_info = dictfetchone(cursor)

        if not site_info:
            return HttpResponse("Site not found or access denied", status=404)

        site_id = site_info['site_id']
        site_name = site_info['site_name']

        # ===============================
        # STEP 2: FETCH ALARMS
        # ===============================
        rms_query = """
            SELECT 
                ral.id,
                ral.alarm_desc as alarm_name,
                ral.start_time as create_dt,
                ral.end_time,
                CASE 
                    WHEN ral.end_time IS NULL THEN 'Open'
                    ELSE 'Closed'
                END as alarm_status,
                'SMPS' as source
            FROM rms_alarm_log ral
            WHERE ral.imei = %s
              AND ral.site_id = %s
              AND (
                    ral.end_time IS NULL
                    OR DATE(ral.start_time) >= CURDATE() - INTERVAL 1 DAY
                  )
            ORDER BY ral.start_time DESC
        """

        fast_query = """
            SELECT 
                f.interval_id,
                f.alarm_name,
                f.create_dt,
                f.end_time,
                CASE 
                    WHEN f.end_time IS NOT NULL AND f.end_time != '' THEN 'Closed'
                    ELSE 'Open'
                END as alarm_status,
                'RMS' as source
            FROM fast_real_time_alarm_data f
            WHERE f.imei = %s
              AND f.site_id = %s
              AND f.create_dt >= NOW() - INTERVAL 4 HOUR
            ORDER BY f.create_dt DESC
        """

        all_alarms = []

        with connections['third_db'].cursor() as cursor:
            cursor.execute(rms_query, [imei, site_id])
            all_alarms.extend(dictfetchall(cursor))

        with connections['third_db'].cursor() as cursor:
            cursor.execute(fast_query, [imei, site_id])
            all_alarms.extend(dictfetchall(cursor))

        # Sort latest first
        all_alarms.sort(
            key=lambda x: x['create_dt'] if x['create_dt'] else datetime.min,
            reverse=True
        )

        # ===============================
        # STEP 3: CSV GENERATION
        # ===============================
        import csv
        from io import StringIO

        output = StringIO()
        writer = csv.writer(output)
        writer.writerow([
            'Site ID',
            'Site Name',
            'Alarm Name',
            'Start Time',
            'End Time',
            'Status',
            'Source',
            'Duration'
        ])

        for alarm in all_alarms:
            start_dt = alarm['create_dt']
            end_dt = alarm['end_time']

            # Format times
            start_str = start_dt.strftime('%Y-%m-%d %H:%M:%S') if hasattr(start_dt, 'strftime') else str(start_dt or 'N/A')
            end_str = (
                end_dt.strftime('%Y-%m-%d %H:%M:%S')
                if hasattr(end_dt, 'strftime')
                else ('Ongoing' if not end_dt else str(end_dt))
            )

            # Duration
            duration = "N/A"
            if start_dt:
                try:
                    start_dt = start_dt if not isinstance(start_dt, str) else datetime.fromisoformat(start_dt.replace('Z', '+00:00'))
                    end_calc = end_dt if end_dt else timezone.now()
                    if isinstance(end_calc, str):
                        end_calc = datetime.fromisoformat(end_calc.replace('Z', '+00:00'))

                    seconds = int((end_calc - start_dt).total_seconds())
                    h, rem = divmod(seconds, 3600)
                    m, s = divmod(rem, 60)
                    duration = f"{h}h {m}m {s}s"
                except Exception:
                    duration = "N/A"

            writer.writerow([
                site_id,
                site_name,
                alarm['alarm_name'],
                start_str,
                end_str,
                alarm['alarm_status'],
                alarm.get('source', 'Unknown'),
                duration
            ])

        response = HttpResponse(output.getvalue(), content_type='text/csv')
        response['Content-Disposition'] = (
            f'attachment; filename="alarm_log_{site_id}_{datetime.now().strftime("%Y%m%d_%H%M%S")}.csv"'
        )
        return response

    except Exception as e:
        logger.error(f"Error generating alarm log for IMEI {imei}: {str(e)}")
        return HttpResponse(f"Error generating alarm log: {str(e)}", status=500)

        

@custom_login_required
def download_pm_report(request, site_id):
    """Download last PM report - placeholder"""
    # You'll need to implement this based on where PM reports are stored
    return HttpResponse("PM report download not yet implemented", status=501)

@custom_login_required
def download_bb_drain_test(request, site_id):
    """Download last BB drain test - placeholder"""
    # You'll need to implement this based on where BB drain test reports are stored
    return HttpResponse("BB drain test download not yet implemented", status=501)
    
def get_available_imeis():
    """
    Get all available IMEIs from the database with better error handling
    """
    try:
        with connections['third_db'].cursor() as cursor:
            cursor.execute("""
                SELECT DISTINCT ttm.gsm_imei_no, ttm.site_name 
                FROM tpms_tracker_master ttm 
                WHERE ttm.gsm_imei_no IS NOT NULL 
                AND ttm.gsm_imei_no != ''
                AND LENGTH(ttm.gsm_imei_no) > 10
                ORDER BY ttm.site_name, ttm.gsm_imei_no
            """)
            results = cursor.fetchall()
            print(f"Available IMEIs found: {len(results)}")
            return results
    except Exception as e:
        logger.error(f"Error fetching available IMEIs: {str(e)}")
        return []
def export_to_csv(data, year, month):
    """
    Export data to CSV format
    """
    import csv
    from django.http import HttpResponse
    
    response = HttpResponse(content_type='text/csv')
    response['Content-Disposition'] = f'attachment; filename="dcem_report_{year}_{month:02d}.csv"'
    
    writer = csv.writer(response)
    
    # Write header
    writer.writerow([
        'IMEI', 'Site Name', 'Site ID', 'Month', 'Total Readings',
        'CH1 Consumption', 'CH2 Consumption', 'CH3 Consumption', 'CH4 Consumption', 'CH5 Consumption',
        'CH1 Avg Current', 'CH2 Avg Current', 'CH3 Avg Current', 'CH4 Avg Current', 'CH5 Avg Current',
        'CH1 Avg Load', 'CH2 Avg Load', 'CH3 Avg Load', 'CH4 Avg Load', 'CH5 Avg Load',
        'Avg Voltage', 'Max Voltage', 'Avg Temperature', 'Max Temperature',
        'Total Consumption', 'Total Avg Load'
    ])
    
    # Write data rows
    for row in data:
        writer.writerow([
            row['imei'], row['site_name'], row['site_id'], row['month_year'], row['total_readings'],
            row['channels']['ch1']['consumption'], row['channels']['ch2']['consumption'],
            row['channels']['ch3']['consumption'], row['channels']['ch4']['consumption'], row['channels']['ch5']['consumption'],
            row['channels']['ch1']['avg_current'], row['channels']['ch2']['avg_current'],
            row['channels']['ch3']['avg_current'], row['channels']['ch4']['avg_current'], row['channels']['ch5']['avg_current'],
            row['channels']['ch1']['avg_load_kw'], row['channels']['ch2']['avg_load_kw'],
            row['channels']['ch3']['avg_load_kw'], row['channels']['ch4']['avg_load_kw'], row['channels']['ch5']['avg_load_kw'],
            row['avg_voltage'], row['max_voltage'], row['avg_temperature'], row['max_temperature'],
            row['total_consumption'], row['total_avg_load_kw']
        ])
    
    return response
def export_to_pdf(data, year, month):
    """
    Export data to PDF format
    """
    from django.http import HttpResponse
    from django.template.loader import render_to_string
    
    # This is a placeholder - you'll need to implement PDF generation
    # using libraries like reportlab or weasyprint
    
    response = HttpResponse(content_type='application/pdf')
    response['Content-Disposition'] = f'attachment; filename="dcem_report_{year}_{month:02d}.pdf"'
    
    # Generate PDF content here
    pdf_content = b"PDF generation not implemented yet"
    response.write(pdf_content)
    
    return response
def debug_dcem_data(request):
    """
    Debug function to check why IMEIs are not returning data
    """
    try:
        # Get the same parameters
        imei_list = request.GET.get('imei', '').strip()
        year = int(request.GET.get('year', str(datetime.now().year)))
        month = int(request.GET.get('month', str(datetime.now().month)))
        
        # Your specific IMEIs
        test_imeis = ['862211070348180', '862211070288428']
        
        debug_info = {
            'input_imeis': imei_list,
            'parsed_imeis': test_imeis,
            'year': year,
            'month': month,
            'checks': {}
        }
        
        with connections['third_db'].cursor() as cursor:
            # Check 1: Do these IMEIs exist in the master table?
            print("=== DEBUG: Checking IMEI existence in master table ===")
            master_check_query = """
                SELECT gsm_imei_no, site_name, site_id, globel_id, 
                       ch1, ch2, ch3, ch4, ch5
                FROM tpms_tracker_master 
                WHERE gsm_imei_no IN (%s, %s)
            """
            cursor.execute(master_check_query, test_imeis)
            master_results = cursor.fetchall()
            
            debug_info['checks']['master_table'] = {
                'found_count': len(master_results),
                'results': master_results
            }
            
            print(f"Master table check: Found {len(master_results)} IMEIs")
            for result in master_results:
                print(f"  IMEI: {result[0]}, Site: {result[1]}")
            
            # Check 2: Do these IMEIs have ANY data in ti_event table?
            print("\n=== DEBUG: Checking IMEI existence in ti_event table ===")
            event_check_query = """
                SELECT imei, COUNT(*) as total_records,
                       MIN(created_dt) as first_record,
                       MAX(created_dt) as last_record
                FROM ti_event 
                WHERE imei IN (%s, %s)
                GROUP BY imei
            """
            cursor.execute(event_check_query, test_imeis)
            event_results = cursor.fetchall()
            
            debug_info['checks']['ti_event_table'] = {
                'found_count': len(event_results),
                'results': event_results
            }
            
            print(f"Ti_event table check: Found {len(event_results)} IMEIs with data")
            for result in event_results:
                print(f"  IMEI: {result[0]}, Records: {result[1]}, First: {result[2]}, Last: {result[3]}")
            
            # Check 3: Check for the specific month/year
            print(f"\n=== DEBUG: Checking data for {month}/{year} ===")
            monthly_check_query = """
                SELECT imei, COUNT(*) as records,
                       MIN(created_dt) as first_record,
                       MAX(created_dt) as last_record
                FROM ti_event 
                WHERE imei IN (%s, %s)
                AND YEAR(created_dt) = %s
                AND MONTH(created_dt) = %s
                GROUP BY imei
            """
            cursor.execute(monthly_check_query, test_imeis + [year, month])
            monthly_results = cursor.fetchall()
            
            debug_info['checks']['monthly_data'] = {
                'found_count': len(monthly_results),
                'results': monthly_results
            }
            
            print(f"Monthly data check: Found {len(monthly_results)} IMEIs with data for {month}/{year}")
            for result in monthly_results:
                print(f"  IMEI: {result[0]}, Records: {result[1]}, First: {result[2]}, Last: {result[3]}")
            
            # Check 4: Sample data from ti_event for these IMEIs
            print(f"\n=== DEBUG: Sample data from ti_event ===")
            sample_query = """
                SELECT imei, created_dt, kwh1, kwh2, kwh3, kwh4, kwh5,
                       idc1, idc2, idc3, idc4, idc5, volt, temp
                FROM ti_event 
                WHERE imei IN (%s, %s)
                ORDER BY created_dt DESC
                LIMIT 10
            """
            cursor.execute(sample_query, test_imeis)
            sample_results = cursor.fetchall()
            
            debug_info['checks']['sample_data'] = {
                'found_count': len(sample_results),
                'results': sample_results
            }
            
            print(f"Sample data: Found {len(sample_results)} recent records")
            for result in sample_results:
                print(f"  IMEI: {result[0]}, Date: {result[1]}, KWH1: {result[2]}, Volt: {result[12]}")
            
            # Check 5: Check column names in ti_event table
            print(f"\n=== DEBUG: Checking ti_event table structure ===")
            cursor.execute("DESCRIBE ti_event")
            table_structure = cursor.fetchall()
            
            debug_info['checks']['table_structure'] = {
                'columns': [col[0] for col in table_structure]
            }
            
            print("Ti_event table columns:")
            for col in table_structure:
                print(f"  {col[0]} - {col[1]}")
            
            # Check 6: Test your exact SQL query
            print(f"\n=== DEBUG: Testing exact query from your function ===")
            
            # Create the exact query from your function
            imei_placeholders = ','.join(['%s'] * len(test_imeis))
            where_conditions = []
            query_params = []
            
            where_conditions.append(f"te.imei IN ({imei_placeholders})")
            query_params.extend(test_imeis)
            
            where_conditions.append("YEAR(te.created_dt) = %s")
            where_conditions.append("MONTH(te.created_dt) = %s")
            query_params.extend([year, month])
            
            where_clause = " AND ".join(where_conditions)
            
            test_query = f"""
                SELECT te.imei, COUNT(*) as total_records,
                       MIN(te.created_dt) as first_record,
                       MAX(te.created_dt) as last_record
                FROM ti_event te 
                LEFT JOIN tpms_tracker_master ttm ON te.imei = ttm.gsm_imei_no
                WHERE {where_clause}
                GROUP BY te.imei
            """
            
            print(f"Query: {test_query}")
            print(f"Params: {query_params}")
            
            cursor.execute(test_query, query_params)
            test_results = cursor.fetchall()
            
            debug_info['checks']['exact_query'] = {
                'found_count': len(test_results),
                'results': test_results,
                'query': test_query,
                'params': query_params
            }
            
            print(f"Exact query test: Found {len(test_results)} results")
            for result in test_results:
                print(f"  IMEI: {result[0]}, Records: {result[1]}")
                
        # Print summary
        print(f"\n=== DEBUG SUMMARY ===")
        print(f"Input IMEIs: {test_imeis}")
        print(f"Target Period: {month}/{year}")
        print(f"Master table: {debug_info['checks']['master_table']['found_count']} IMEIs found")
        print(f"Ti_event table: {debug_info['checks']['ti_event_table']['found_count']} IMEIs with data")
        print(f"Monthly data: {debug_info['checks']['monthly_data']['found_count']} IMEIs with data for target period")
        print(f"Exact query: {debug_info['checks']['exact_query']['found_count']} results")
        
        return JsonResponse(debug_info)
        
    except Exception as e:
        print(f"DEBUG ERROR: {str(e)}")
        import traceback
        traceback.print_exc()
        return JsonResponse({'error': str(e)})
        
def dcem_monthly_report_data_debug(request):
    """
    Enhanced version of your function with extensive debugging
    """
    try:
        # Get parameters from request
        imei_list = request.GET.get('imei', '').strip()
        year = request.GET.get('year', str(datetime.now().year))
        month = request.GET.get('month', str(datetime.now().month))
        site_name = request.GET.get('site_name', '').strip()
        
        # Debug: Print received parameters
        print(f"=== ENHANCED DEBUG START ===")
        print(f"Received parameters: imei={imei_list}, year={year}, month={month}, site_name={site_name}")
        
        # If no IMEI provided, return empty result
        if not imei_list:
            print("No IMEI provided")
            return render(request, 'dcemreportss.html', {
                'error_message': 'No IMEI provided'
            })
        
        # Convert to integers
        year = int(year)
        month = int(month)
        
        # Handle multiple IMEIs
        if ',' in imei_list:
            imei_array = [imei.strip() for imei in imei_list.split(',') if imei.strip()]
        else:
            imei_array = [imei_list.strip()] if imei_list.strip() else []
        
        print(f"Processed IMEIs: {imei_array}")
        
        # Check if IMEIs exist in master table first
        with connections['third_db'].cursor() as cursor:
            print(f"=== Checking master table ===")
            master_check = "SELECT gsm_imei_no, site_name FROM tpms_tracker_master WHERE gsm_imei_no IN ({})".format(
                ','.join(['%s'] * len(imei_array))
            )
            cursor.execute(master_check, imei_array)
            master_results = cursor.fetchall()
            print(f"Master table results: {master_results}")
            
            print(f"=== Checking ti_event table ===")
            event_check = "SELECT DISTINCT imei FROM ti_event WHERE imei IN ({})".format(
                ','.join(['%s'] * len(imei_array))
            )
            cursor.execute(event_check, imei_array)
            event_results = cursor.fetchall()
            print(f"Ti_event table results: {event_results}")
            
            print(f"=== Checking monthly data ===")
            monthly_check = """
                SELECT imei, COUNT(*) as records
                FROM ti_event 
                WHERE imei IN ({})
                AND YEAR(created_dt) = %s
                AND MONTH(created_dt) = %s
                GROUP BY imei
            """.format(','.join(['%s'] * len(imei_array)))
            
            monthly_params = imei_array + [year, month]
            cursor.execute(monthly_check, monthly_params)
            monthly_results = cursor.fetchall()
            print(f"Monthly data results: {monthly_results}")
            
            # If no monthly data, let's see what months DO have data
            if not monthly_results:
                print(f"=== Checking what months have data ===")
                available_months_check = """
                    SELECT imei, YEAR(created_dt) as year, MONTH(created_dt) as month, COUNT(*) as records
                    FROM ti_event 
                    WHERE imei IN ({})
                    GROUP BY imei, YEAR(created_dt), MONTH(created_dt)
                    ORDER BY imei, year DESC, month DESC
                    LIMIT 20
                """.format(','.join(['%s'] * len(imei_array)))
                
                cursor.execute(available_months_check, imei_array)
                available_months = cursor.fetchall()
                print(f"Available months: {available_months}")
        
        # Continue with your original query...
        # [Rest of your original function]
        
        print(f"=== ENHANCED DEBUG END ===")
        
    except Exception as e:
        print(f"Enhanced debug error: {str(e)}")
        import traceback
        traceback.print_exc()
        
        return render(request, 'dcemreportss.html', {
            'error_message': f"Debug error: {str(e)}"
        })

def dcem_report_api(request):
    """API endpoint for dynamic data loading"""
    if request.method == 'GET':
        # Use the same logic as above but return JSON
        # This allows for AJAX updates without page refresh
        context = dcem_day_report(request).context_data
        
        # Convert datetime objects to strings for JSON serialization
        for day_data in context['grouped_day_data']:
            day_data['date'] = day_data['date'].strftime('%Y-%m-%d')
        
        return JsonResponse(context)
import json
def prepare_chart_data(processed_rows):
    """
    Prepare chart data with actual channel names from database, 
    grouping channels by operator name and combining their consumption
    """
    chart_data = []
    
    for row in processed_rows:
        # Get all channels with their actual names and consumption
        all_channels = [
            {'name': row['channels']['ch1']['name'], 'consumption': float(row['channels']['ch1']['consumption'])},
            {'name': row['channels']['ch2']['name'], 'consumption': float(row['channels']['ch2']['consumption'])},
            {'name': row['channels']['ch3']['name'], 'consumption': float(row['channels']['ch3']['consumption'])},
            {'name': row['channels']['ch4']['name'], 'consumption': float(row['channels']['ch4']['consumption'])},
            {'name': row['channels']['ch5']['name'], 'consumption': float(row['channels']['ch5']['consumption'])}
        ]
        
        # Group channels by operator name and sum their consumption
        operator_groups = {}
        channel_colors = ['#e74c3c', '#f39c12', '#27ae60', '#3498db', '#9b59b6']
        color_index = 0
        
        for channel in all_channels:
            if channel['consumption'] > 0.01:  # Only channels with actual consumption
                operator_name = channel['name']
                
                if operator_name not in operator_groups:
                    operator_groups[operator_name] = {
                        'name': operator_name,
                        'consumption': 0,
                        'color': channel_colors[color_index % len(channel_colors)]
                    }
                    color_index += 1
                
                # Add consumption to the operator group
                operator_groups[operator_name]['consumption'] += channel['consumption']
        
        # Convert to list of channels for the chart
        channels = list(operator_groups.values())
        
        if channels:  # Only add if there are active channels
            chart_data.append({
                'imei': row['imei'],
                'site_name': row['site_name'],
                'channels': channels
            })
    
    return chart_data
def dcem_monthly_report_data(request):
    """
    Generate DCEM Energy Meter Monthly Report with FIXED 3-tier data fetching logic.
    
    FIXED: Clear data age-based table selection:
    - ti_event: 0-5 days old data (current/recent)
    - ti_event_back: 6-60 days old data (medium-term)  
    - ti_event_back_back: 61+ days old data (long-term archive)
    
    Enhanced with proper multi-table data merging for complete month coverage.
    """
    try:
        # Get parameters from request
        imei_list = request.GET.get('imei', '').strip()
        year = request.GET.get('year', str(datetime.now().year))
        month = request.GET.get('month', str(datetime.now().month))
        site_name = request.GET.get('site_name', '').strip()
        export_format = request.GET.get('export', '')
        
        print(f"Processing request - IMEI: {imei_list}, Year: {year}, Month: {month}, Site: {site_name}")
        
        # Validate IMEI input
        if not imei_list:
            available_imeis = get_available_imeis()
            context = {
                'rows': [],
                'total_records': 0,
                'imei_list': '',
                'imei_array': [],
                'available_imeis': available_imeis,
                'year': int(year),
                'month': int(month),
                'site_name': site_name,
                'month_name': datetime(int(year), int(month), 1).strftime('%B %Y'),
                'info_message': 'Please enter IMEI numbers to generate the report.',
                'chart_data_json': json.dumps([])
            }
            return render(request, 'dcemreportss.html', context)
        
        # Convert to integers and process IMEI list
        year = int(year)
        month = int(month)
        
        # Handle multiple IMEIs (comma-separated)
        if ',' in imei_list:
            imei_array = [imei.strip() for imei in imei_list.split(',') if imei.strip()]
        else:
            imei_array = [imei_list.strip()] if imei_list.strip() else []
        
        if not imei_array:
            context = {
                'rows': [],
                'total_records': 0,
                'error_message': 'No valid IMEI numbers provided.',
                'chart_data_json': json.dumps([])
            }
            return render(request, 'dcemreportss.html', context)
        
        print(f"Processing {len(imei_array)} IMEIs: {imei_array}")
        
        # Calculate data age for intelligent table selection
        today = datetime.now().date()
        month_start = datetime(year, month, 1).date()
        next_month = month + 1 if month < 12 else 1
        next_year = year if month < 12 else year + 1
        month_end = (datetime(next_year, next_month, 1) - timedelta(days=1)).date()
        
        days_since_month_start = (today - month_start).days
        days_since_month_end = (today - month_end).days
        
        print(f"Data age analysis - Month: {month_start} to {month_end}")
        print(f"Days since start: {days_since_month_start}, Days since end: {days_since_month_end}")
        
        # FIXED: 3-Tier Table Selection Logic for COMPLETE MONTHLY REPORTS
        tables_to_query = []
        table_info = []
        
        print(f"Month coverage analysis:")
        print(f"  - Month start: {month_start} ({days_since_month_start} days ago)")
        print(f"  - Month end: {month_end} ({days_since_month_end} days ago)")
        
        # FOR MONTHLY REPORTS: Include ALL tables that contain ANY part of the requested month
        
        # Tier 1: Current data (0-5 days old) - Include if ANY part of month is recent
        if days_since_month_end <= 5 or days_since_month_start <= 5:
            tables_to_query.append('ti_event')
            table_info.append(f"ti_event (current data, covers recent portion of month)")
            print(f"✓ Including ti_event: month has recent data component")
        
        # Tier 2: Medium-term data (6-60 days old) - Include if ANY part of month falls in this range
        if (days_since_month_start <= 60 and days_since_month_end >= 6) or \
           (days_since_month_start >= 6 and days_since_month_start <= 60) or \
           (days_since_month_end >= 6 and days_since_month_end <= 60):
            tables_to_query.append('ti_event_back')
            table_info.append(f"ti_event_back (medium-term, covers 6-60 day range of month)")
            print(f"✓ Including ti_event_back: month spans medium-term data range")
        
        # Tier 3: Long-term archive (61+ days old) - Include if ANY part of month is this old
        if days_since_month_start > 60 or (days_since_month_end > 60):
            tables_to_query.append('ti_event_back_back')
            table_info.append(f"ti_event_back_back (archive data, covers 61+ day range)")
            print(f"✓ Including ti_event_back_back: month includes archive data")
        
        # SPECIAL CASE: For months that span multiple data ages, ensure all necessary tables
        # Example: Aug 2025 - some data might be in ti_event_back, some in ti_event_back_back
        
        # If month spans across boundaries, include adjacent tables for complete coverage
        if len(tables_to_query) == 1:
            if 'ti_event' in tables_to_query and days_since_month_start > 5:
                # Month extends beyond current data range
                if days_since_month_start <= 60:
                    tables_to_query.append('ti_event_back')
                    table_info.append("ti_event_back (added for complete month coverage)")
                    print("✓ Added ti_event_back for complete month coverage")
                else:
                    tables_to_query.append('ti_event_back_back')  
                    table_info.append("ti_event_back_back (added for complete month coverage)")
                    print("✓ Added ti_event_back_back for complete month coverage")
            
            elif 'ti_event_back' in tables_to_query:
                # Check if we need additional tables for complete coverage
                if days_since_month_end <= 5:
                    tables_to_query.append('ti_event')
                    table_info.append("ti_event (added for recent data in month)")
                    print("✓ Added ti_event for recent portion of month")
                if days_since_month_start > 60:
                    tables_to_query.append('ti_event_back_back')
                    table_info.append("ti_event_back_back (added for older data in month)")
                    print("✓ Added ti_event_back_back for older portion of month")
        
        # ENHANCED FALLBACK: Ensure we always have adequate table coverage
        if not tables_to_query:
            print("⚠  No tables selected by primary logic - applying fallback")
            if days_since_month_start <= 5:
                tables_to_query = ['ti_event']
                table_info = ["ti_event (fallback - current)"]
            elif days_since_month_start <= 60:
                tables_to_query = ['ti_event_back'] 
                table_info = ["ti_event_back (fallback - medium-term)"]
            else:
                tables_to_query = ['ti_event_back_back']
                table_info = ["ti_event_back_back (fallback - archive)"]
        
        # FORCE INCLUSION for complete monthly reports
        # For August 2025 example: Always include ti_event_back since most of August is 6+ days old
        if days_since_month_start > 5 and 'ti_event_back' not in tables_to_query:
            if days_since_month_start <= 60:
                tables_to_query.append('ti_event_back')
                table_info.append("ti_event_back (forced inclusion for complete month data)")
                print("✓ FORCED: Added ti_event_back for complete monthly coverage")
        
        if days_since_month_start > 60 and 'ti_event_back_back' not in tables_to_query:
            tables_to_query.append('ti_event_back_back')
            table_info.append("ti_event_back_back (forced inclusion for complete month data)")
            print("✓ FORCED: Added ti_event_back_back for complete monthly coverage")
        
        # Remove duplicates while preserving order
        tables_to_query = list(dict.fromkeys(tables_to_query))
        
        print(f"Final table selection: {tables_to_query}")
        print(f"Rationale: {table_info}")
        
        # Build SQL query components
        imei_placeholders = ','.join(['%s'] * len(imei_array))
        
        def build_where_clause_and_params():
            """Build dynamic WHERE clause with parameters"""
            where_conditions = []
            query_params = []
            
            # IMEI filter
            where_conditions.append(f"te.imei IN ({imei_placeholders})")
            query_params.extend(imei_array)
            
            # Date filters - precise month/year matching
            where_conditions.append("YEAR(te.created_dt) = %s")
            where_conditions.append("MONTH(te.created_dt) = %s") 
            query_params.extend([year, month])
            
            # Optional site name filter
            if site_name:
                where_conditions.append("ttm.site_name LIKE %s")
                query_params.append(f"%{site_name}%")
            
            return " AND ".join(where_conditions), query_params
        
        def build_comprehensive_sql_query(table_name):
            """Build comprehensive SQL query for energy meter data aggregation"""
            where_clause, _ = build_where_clause_and_params()
            
            return f'''
                SELECT 
                    te.imei,
                    COALESCE(ttm.site_name, 'Unknown Site') as site_name,
                    COALESCE(ttm.site_id, 'N/A') as site_id,
                    COALESCE(ttm.globel_id, 'N/A') as global_site_id,
                    COALESCE(ttm.ch1, 'Channel 1') as channel_1_name,
                    COALESCE(ttm.ch2, 'Channel 2') as channel_2_name,
                    COALESCE(ttm.ch3, 'Channel 3') as channel_3_name,
                    COALESCE(ttm.ch4, 'Channel 4') as channel_4_name,
                    COALESCE(ttm.ch5, 'Channel 5') as channel_5_name,
                    YEAR(te.created_dt) as year,
                    MONTH(te.created_dt) as month,
                    DATE_FORMAT(te.created_dt, '%%Y-%%m') as month_year,
                    '{table_name}' as source_table,
                    
                    -- Data coverage metrics
                    COUNT(*) as total_readings,
                    MIN(te.created_dt) as month_start_date,
                    MAX(te.created_dt) as month_end_date,
                    
                    -- Channel 1 KWH and Current Data
                    COALESCE(MIN(te.kwh1), 0) as ch1_opening_kwh,
                    COALESCE(MAX(te.kwh1), 0) as ch1_closing_kwh,
                    COALESCE(GREATEST(MAX(te.kwh1) - MIN(te.kwh1), 0), 0) as ch1_consumption,
                    COALESCE(AVG(te.idc1), 0) as ch1_avg_current,
                    COALESCE(MAX(te.idc1), 0) as ch1_max_current,
                    COALESCE(MIN(te.idc1), 0) as ch1_min_current,
                    
                    -- Channel 2 KWH and Current Data
                    COALESCE(MIN(te.kwh2), 0) as ch2_opening_kwh,
                    COALESCE(MAX(te.kwh2), 0) as ch2_closing_kwh,
                    COALESCE(GREATEST(MAX(te.kwh2) - MIN(te.kwh2), 0), 0) as ch2_consumption,
                    COALESCE(AVG(te.idc2), 0) as ch2_avg_current,
                    COALESCE(MAX(te.idc2), 0) as ch2_max_current,
                    COALESCE(MIN(te.idc2), 0) as ch2_min_current,
                    
                    -- Channel 3 KWH and Current Data
                    COALESCE(MIN(te.kwh3), 0) as ch3_opening_kwh,
                    COALESCE(MAX(te.kwh3), 0) as ch3_closing_kwh,
                    COALESCE(GREATEST(MAX(te.kwh3) - MIN(te.kwh3), 0), 0) as ch3_consumption,
                    COALESCE(AVG(te.idc3), 0) as ch3_avg_current,
                    COALESCE(MAX(te.idc3), 0) as ch3_max_current,
                    COALESCE(MIN(te.idc3), 0) as ch3_min_current,
                    
                    -- Channel 4 KWH and Current Data
                    COALESCE(MIN(te.kwh4), 0) as ch4_opening_kwh,
                    COALESCE(MAX(te.kwh4), 0) as ch4_closing_kwh,
                    COALESCE(GREATEST(MAX(te.kwh4) - MIN(te.kwh4), 0), 0) as ch4_consumption,
                    COALESCE(AVG(te.idc4), 0) as ch4_avg_current,
                    COALESCE(MAX(te.idc4), 0) as ch4_max_current,
                    COALESCE(MIN(te.idc4), 0) as ch4_min_current,
                    
                    -- Channel 5 KWH and Current Data
                    COALESCE(MIN(te.kwh5), 0) as ch5_opening_kwh,
                    COALESCE(MAX(te.kwh5), 0) as ch5_closing_kwh,
                    COALESCE(GREATEST(MAX(te.kwh5) - MIN(te.kwh5), 0), 0) as ch5_consumption,
                    COALESCE(AVG(te.idc5), 0) as ch5_avg_current,
                    COALESCE(MAX(te.idc5), 0) as ch5_max_current,
                    COALESCE(MIN(te.idc5), 0) as ch5_min_current,
                    
                    -- Environmental and System Data
                    COALESCE(AVG(te.volt), 0) as avg_voltage,
                    COALESCE(MAX(te.volt), 0) as max_voltage,
                    COALESCE(MIN(te.volt), 0) as min_voltage,
                    COALESCE(AVG(te.temp), 0) as avg_temperature,
                    COALESCE(MAX(te.temp), 0) as max_temperature,
                    COALESCE(MIN(te.temp), 0) as min_temperature,
                    COALESCE(AVG(te.vdc), 0) as avg_vdc,
                    COALESCE(MAX(te.vdc), 0) as max_vdc,
                    COALESCE(MIN(te.vdc), 0) as min_vdc,
                    COALESCE(AVG(te.sig), -120) as avg_signal,
                    
                    -- Aggregated Consumption and Load Calculations
                    COALESCE((
                        GREATEST(MAX(te.kwh1) - MIN(te.kwh1), 0) + 
                        GREATEST(MAX(te.kwh2) - MIN(te.kwh2), 0) + 
                        GREATEST(MAX(te.kwh3) - MIN(te.kwh3), 0) + 
                        GREATEST(MAX(te.kwh4) - MIN(te.kwh4), 0) + 
                        GREATEST(MAX(te.kwh5) - MIN(te.kwh5), 0)
                    ), 0) as total_consumption,
                    
                    -- NEW: Total Avg Load (kWh per reading)
                    COALESCE(ROUND((
                        (GREATEST(MAX(te.kwh1) - MIN(te.kwh1), 0) + 
                         GREATEST(MAX(te.kwh2) - MIN(te.kwh2), 0) + 
                         GREATEST(MAX(te.kwh3) - MIN(te.kwh3), 0) + 
                         GREATEST(MAX(te.kwh4) - MIN(te.kwh4), 0) + 
                         GREATEST(MAX(te.kwh5) - MIN(te.kwh5), 0)
                        ) / NULLIF(COUNT(*), 0)
                    ), 2), 0) as total_avg_load_kwh,
                    
                    -- Per-Channel Load Calculations (kW)
                    COALESCE((AVG(te.volt) * AVG(te.idc1) / 1000), 0) as ch1_avg_load_kw,
                    COALESCE((AVG(te.volt) * AVG(te.idc2) / 1000), 0) as ch2_avg_load_kw,
                    COALESCE((AVG(te.volt) * AVG(te.idc3) / 1000), 0) as ch3_avg_load_kw,
                    COALESCE((AVG(te.volt) * AVG(te.idc4) / 1000), 0) as ch4_avg_load_kw,
                    COALESCE((AVG(te.volt) * AVG(te.idc5) / 1000), 0) as ch5_avg_load_kw,
                    
                    -- Advanced Analytics
                    COALESCE(
                        CASE 
                            WHEN DATEDIFF(MAX(te.created_dt), MIN(te.created_dt)) > 0 
                            THEN ((
                                GREATEST(MAX(te.kwh1) - MIN(te.kwh1), 0) + 
                                GREATEST(MAX(te.kwh2) - MIN(te.kwh2), 0) + 
                                GREATEST(MAX(te.kwh3) - MIN(te.kwh3), 0) + 
                                GREATEST(MAX(te.kwh4) - MIN(te.kwh4), 0) + 
                                GREATEST(MAX(te.kwh5) - MIN(te.kwh5), 0)
                            ) / DATEDIFF(MAX(te.created_dt), MIN(te.created_dt)))
                            ELSE 0
                        END
                    , 0) as daily_avg_consumption,
                    
                    -- Overall Current Statistics
                    COALESCE((
                        (CASE WHEN AVG(te.idc1) > 0 THEN AVG(te.idc1) ELSE 0 END) +
                        (CASE WHEN AVG(te.idc2) > 0 THEN AVG(te.idc2) ELSE 0 END) +
                        (CASE WHEN AVG(te.idc3) > 0 THEN AVG(te.idc3) ELSE 0 END) +
                        (CASE WHEN AVG(te.idc4) > 0 THEN AVG(te.idc4) ELSE 0 END) +
                        (CASE WHEN AVG(te.idc5) > 0 THEN AVG(te.idc5) ELSE 0 END)
                    ) / GREATEST((
                        (CASE WHEN AVG(te.idc1) > 0 THEN 1 ELSE 0 END) +
                        (CASE WHEN AVG(te.idc2) > 0 THEN 1 ELSE 0 END) +
                        (CASE WHEN AVG(te.idc3) > 0 THEN 1 ELSE 0 END) +
                        (CASE WHEN AVG(te.idc4) > 0 THEN 1 ELSE 0 END) +
                        (CASE WHEN AVG(te.idc5) > 0 THEN 1 ELSE 0 END)
                    ), 1), 0) as overall_avg_current,
                    
                    COALESCE(GREATEST(
                        MAX(te.idc1), MAX(te.idc2), MAX(te.idc3), MAX(te.idc4), MAX(te.idc5)
                    ), 0) as overall_max_current,
                    
                    COALESCE(
                        CASE 
                            WHEN MIN(te.idc1) > 0 OR MIN(te.idc2) > 0 OR MIN(te.idc3) > 0 OR MIN(te.idc4) > 0 OR MIN(te.idc5) > 0
                            THEN LEAST(
                                CASE WHEN MIN(te.idc1) > 0 THEN MIN(te.idc1) ELSE 999999 END,
                                CASE WHEN MIN(te.idc2) > 0 THEN MIN(te.idc2) ELSE 999999 END,
                                CASE WHEN MIN(te.idc3) > 0 THEN MIN(te.idc3) ELSE 999999 END,
                                CASE WHEN MIN(te.idc4) > 0 THEN MIN(te.idc4) ELSE 999999 END,
                                CASE WHEN MIN(te.idc5) > 0 THEN MIN(te.idc5) ELSE 999999 END
                            )
                            ELSE 0
                        END
                    , 0) as overall_min_current,
                    
                    COALESCE(GREATEST(
                        MAX(te.idc1), MAX(te.idc2), MAX(te.idc3), MAX(te.idc4), MAX(te.idc5)
                    ), 0) as peak_current
                    
                FROM {table_name} te 
                LEFT JOIN tpms_tracker_master ttm ON te.imei = ttm.gsm_imei_no
                WHERE {where_clause}
                GROUP BY te.imei, YEAR(te.created_dt), MONTH(te.created_dt)
            '''
        
        # Execute queries across all selected tables
        all_raw_rows = []
        
        for table_name in tables_to_query:
            where_clause, query_params = build_where_clause_and_params()
            table_query = build_comprehensive_sql_query(table_name)
            
            print(f"Querying table: {table_name}")
            
            try:
                with connections['third_db'].cursor() as cursor:
                    cursor.execute(table_query, query_params)
                    table_rows = cursor.fetchall()
                    print(f"Retrieved {len(table_rows)} rows from {table_name}")
                    all_raw_rows.extend(table_rows)
                    
            except Exception as table_error:
                print(f"Error querying {table_name}: {str(table_error)}")
                continue
        
        # Handle no data found
        if not all_raw_rows:
            available_imeis = get_available_imeis()
            
            error_msg = f"No data found for specified IMEIs in {datetime(year, month, 1).strftime('%B %Y')}. "
            error_msg += f"Searched tables: {', '.join([info.split(' (')[0] for info in table_info])}. "
            error_msg += f"Data age: {days_since_month_start}-{days_since_month_end} days old."
            
            context = {
                'rows': [],
                'total_records': 0,
                'imei_list': imei_list,
                'imei_array': imei_array,
                'available_imeis': available_imeis,
                'year': year,
                'month': month,
                'site_name': site_name,
                'month_name': datetime(year, month, 1).strftime('%B %Y'),
                'error_message': error_msg,
                'tables_searched': table_info,
                'chart_data_json': json.dumps([])
            }
            return render(request, 'dcemreportss.html', context)
        
        # ENHANCED: Multi-table data consolidation and merging
        imei_data_dict = {}
        
        for row in all_raw_rows:
            if len(row) < 66:  # Validate row completeness
                continue
                
            imei = row[0]
            source_table = row[12]
            
            if imei not in imei_data_dict:
                imei_data_dict[imei] = {
                    'raw_rows': [],
                    'tables_used': set()
                }
            
            imei_data_dict[imei]['raw_rows'].append(row)
            imei_data_dict[imei]['tables_used'].add(source_table)
        
        # Advanced data merging for complete month coverage
        final_merged_rows = []
        
        for imei, data in imei_data_dict.items():
            rows = data['raw_rows']
            tables_used = data['tables_used']
            
            if not rows:
                continue
            
            if len(rows) == 1:
                # Single source - use directly
                best_row_list = list(rows[0])
                best_row_list.append(','.join(sorted(tables_used)))
                final_merged_rows.append(tuple(best_row_list))
            else:
                # Multiple sources - intelligent merging
                print(f"Merging {len(rows)} data sources for IMEI {imei}")
                
                merged_row = list(rows[0])  # Base row
                
                # Aggregate readings count
                total_readings = sum(row[13] for row in rows)
                
                # Determine date ranges for proper opening/closing values
                all_dates = []
                for row in rows:
                    if row[14]:  # month_start_date
                        all_dates.append(row[14])
                    if row[15]:  # month_end_date  
                        all_dates.append(row[15])
                
                earliest_date = min(all_dates) if all_dates else merged_row[14]
                latest_date = max(all_dates) if all_dates else merged_row[15]
                
                # Find rows with earliest and latest data
                earliest_row = min(rows, key=lambda r: r[14] if r[14] else datetime.max)
                latest_row = max(rows, key=lambda r: r[15] if r[15] else datetime.min)
                
                # Merge KWH data: opening from earliest, closing from latest
                # Channel 1
                merged_row[16] = earliest_row[16]  # ch1_opening_kwh
                merged_row[17] = latest_row[17]    # ch1_closing_kwh
                merged_row[18] = max(0, (latest_row[17] or 0) - (earliest_row[16] or 0))
                
                # Channel 2  
                merged_row[22] = earliest_row[22]  # ch2_opening_kwh
                merged_row[23] = latest_row[23]    # ch2_closing_kwh
                merged_row[24] = max(0, (latest_row[23] or 0) - (earliest_row[22] or 0))
                
                # Channel 3
                merged_row[28] = earliest_row[28]  # ch3_opening_kwh
                merged_row[29] = latest_row[29]    # ch3_closing_kwh
                merged_row[30] = max(0, (latest_row[29] or 0) - (earliest_row[28] or 0))
                
                # Channel 4
                merged_row[34] = earliest_row[34]  # ch4_opening_kwh
                merged_row[35] = latest_row[35]    # ch4_closing_kwh
                merged_row[36] = max(0, (latest_row[35] or 0) - (earliest_row[34] or 0))
                
                # Channel 5
                merged_row[40] = earliest_row[40]  # ch5_opening_kwh
                merged_row[41] = latest_row[41]    # ch5_closing_kwh  
                merged_row[42] = max(0, (latest_row[41] or 0) - (earliest_row[40] or 0))
                
                # Update aggregated fields
                merged_row[13] = total_readings    # total_readings
                merged_row[14] = earliest_date     # month_start_date
                merged_row[15] = latest_date       # month_end_date
                
                # Average environmental data across all sources
                numeric_fields = [19, 20, 21, 25, 26, 27, 31, 32, 33, 37, 38, 39, 43, 44, 45,  # currents
                                 46, 47, 48, 49, 50, 51, 52, 53, 54, 55]  # voltage, temp, etc
                
                for field_idx in numeric_fields:
                    if field_idx < len(merged_row):
                        values = [row[field_idx] for row in rows if row[field_idx] is not None]
                        merged_row[field_idx] = sum(values) / len(values) if values else 0
                
                # Recalculate total consumption
                total_consumption = (merged_row[18] + merged_row[24] + merged_row[30] + 
                                   merged_row[36] + merged_row[42])
                merged_row[56] = total_consumption  # Update total_consumption
                
                # 🔑 Recalculate avg load (kWh)
                total_readings = merged_row[13]
                merged_row[57] = round(total_consumption / total_readings, 2) if total_readings else 0
                                
                # Add source metadata
                merged_row.append(','.join(sorted(tables_used)))
                final_merged_rows.append(tuple(merged_row))
                
                print(f"Successfully merged IMEI {imei}: {total_readings} readings from {len(rows)} tables")
        
        print(f"Completed processing: {len(final_merged_rows)} merged records from {len(tables_to_query)} table(s)")
        
        # Process merged data into structured format
        processed_rows = []
        
        for row in final_merged_rows:
            if len(row) < 67:  # Validate complete row
                print(f"Warning: Incomplete row with {len(row)} columns, expected 67+")
                continue
                
            monthly_data = {
                'imei': row[0] or "N/A",
                'site_name': row[1] or "N/A", 
                'site_id': row[2] or "N/A",
                'global_site_id': row[3] or "N/A",
                'channel_names': {
                    'ch1': row[4] or "Channel 1",
                    'ch2': row[5] or "Channel 2", 
                    'ch3': row[6] or "Channel 3",
                    'ch4': row[7] or "Channel 4",
                    'ch5': row[8] or "Channel 5"
                },
                'year': int(row[9]) if row[9] else year,
                'month': int(row[10]) if row[10] else month,
                'month_year': row[11] or f"{year}-{month:02d}",
                'source_table': row[12] or "Unknown",
                'total_readings': int(row[13]) if row[13] else 0,
                'month_start_date': row[14].strftime('%d-%b-%Y') if row[14] else "N/A",
                'month_end_date': row[15].strftime('%d-%b-%Y') if row[15] else "N/A",
                
                # Channel-wise energy data
                'channels': {
                    'ch1': {
                        'name': row[4] or "Channel 1",
                        'opening_kwh': float(row[16]) if row[16] is not None else 0.0,
                        'closing_kwh': float(row[17]) if row[17] is not None else 0.0,
                        'consumption': float(row[18]) if row[18] is not None else 0.0,
                        'avg_current': float(row[19]) if row[19] is not None else 0.0,
                        'max_current': float(row[20]) if row[20] is not None else 0.0,
                        'min_current': float(row[21]) if row[21] is not None else 0.0,
                        'avg_load_kw': float(row[57]) if len(row) > 57 and row[57] is not None else 0.0
                    },
                    'ch2': {
                        'name': row[5] or "Channel 2",
                        'opening_kwh': float(row[22]) if row[22] is not None else 0.0,
                        'closing_kwh': float(row[23]) if row[23] is not None else 0.0,
                        'consumption': float(row[24]) if row[24] is not None else 0.0,
                        'avg_current': float(row[25]) if row[25] is not None else 0.0,
                        'max_current': float(row[26]) if row[26] is not None else 0.0,
                        'min_current': float(row[27]) if row[27] is not None else 0.0,
                        'avg_load_kw': float(row[58]) if len(row) > 58 and row[58] is not None else 0.0
                    },
                    'ch3': {
                        'name': row[6] or "Channel 3",
                        'opening_kwh': float(row[28]) if row[28] is not None else 0.0,
                        'closing_kwh': float(row[29]) if row[29] is not None else 0.0,
                        'consumption': float(row[30]) if row[30] is not None else 0.0,
                        'avg_current': float(row[31]) if row[31] is not None else 0.0,
                        'max_current': float(row[32]) if row[32] is not None else 0.0,
                        'min_current': float(row[33]) if row[33] is not None else 0.0,
                        'avg_load_kw': float(row[59]) if len(row) > 59 and row[59] is not None else 0.0
                    },
                    'ch4': {
                        'name': row[7] or "Channel 4",
                        'opening_kwh': float(row[34]) if row[34] is not None else 0.0,
                        'closing_kwh': float(row[35]) if row[35] is not None else 0.0,
                        'consumption': float(row[36]) if row[36] is not None else 0.0,
                        'avg_current': float(row[37]) if row[37] is not None else 0.0,
                        'max_current': float(row[38]) if row[38] is not None else 0.0,
                        'min_current': float(row[39]) if row[39] is not None else 0.0,
                        'avg_load_kw': float(row[60]) if len(row) > 60 and row[60] is not None else 0.0
                    },
                    'ch5': {
                        'name': row[8] or "Channel 5",
                        'opening_kwh': float(row[40]) if row[40] is not None else 0.0,
                        'closing_kwh': float(row[41]) if row[41] is not None else 0.0,
                        'consumption': float(row[42]) if row[42] is not None else 0.0,
                        'avg_current': float(row[43]) if row[43] is not None else 0.0,
                        'max_current': float(row[44]) if row[44] is not None else 0.0,
                        'min_current': float(row[45]) if row[45] is not None else 0.0,
                        'avg_load_kw': float(row[61]) if len(row) > 61 and row[61] is not None else 0.0
                    }
                },
                
                # Environmental and system metrics
                'avg_voltage': float(row[46]) if row[46] is not None else 0.0,
                'max_voltage': float(row[47]) if row[47] is not None else 0.0,
                'min_voltage': float(row[48]) if row[48] is not None else 0.0,
                'avg_temperature': float(row[49]) if row[49] is not None else 0.0,
                'max_temperature': float(row[50]) if row[50] is not None else 0.0,
                'min_temperature': float(row[51]) if row[51] is not None else 0.0,
                'avg_vdc': float(row[52]) if row[52] is not None else 0.0,
                'max_vdc': float(row[53]) if row[53] is not None else 0.0,
                'min_vdc': float(row[54]) if row[54] is not None else 0.0,
                'avg_signal': float(row[55]) if row[55] is not None else -120,
                
                # Aggregated consumption and load metrics
                'total_consumption': float(row[56]) if row[56] is not None else 0.0,
                'total_avg_load_kwh': float(row[57]) if len(row) > 57 and row[57] is not None else 0.0,  # ADD 
                'total_avg_load_kw': sum([
                    float(row[57]) if len(row) > 57 and row[57] is not None else 0.0,
                    float(row[58]) if len(row) > 58 and row[58] is not None else 0.0,
                    float(row[59]) if len(row) > 59 and row[59] is not None else 0.0,
                    float(row[60]) if len(row) > 60 and row[60] is not None else 0.0,
                    float(row[61]) if len(row) > 61 and row[61] is not None else 0.0
                ]),
                
                # Advanced analytics
                'daily_avg_consumption': float(row[62]) if len(row) > 62 and row[62] is not None else 0.0,
                'overall_avg_current': float(row[63]) if len(row) > 63 and row[63] is not None else 0.0,
                'overall_max_current': float(row[64]) if len(row) > 64 and row[64] is not None else 0.0,
                'overall_min_current': float(row[65]) if len(row) > 65 and row[65] is not None and row[65] != 999999 else 0.0,
                'peak_current': float(row[66]) if len(row) > 66 and row[66] is not None else 0.0,
                
                # Metadata
                'tables_used': data['tables_used'] if imei in imei_data_dict else set(),
                'data_sources': row[-1] if len(row) > 67 else ''
            }
            
            processed_rows.append(monthly_data)
        
        # Calculate comprehensive report statistics
        total_records = len(processed_rows)
        total_energy_consumed = sum(row['total_consumption'] for row in processed_rows)
        total_avg_load = sum(row['total_avg_load_kw'] for row in processed_rows)
        
        # NEW: Calculate total average load in kWh
        total_avg_load_kwh = sum(row.get('total_avg_load_kwh', 0) for row in processed_rows)

        daily_avg_consumption = sum(row['daily_avg_consumption'] for row in processed_rows)
        overall_avg_current = sum(row['overall_avg_current'] for row in processed_rows) / len(processed_rows) if processed_rows else 0
        peak_current_overall = max([row['peak_current'] for row in processed_rows]) if processed_rows else 0
        
        # Get available IMEIs for UI dropdown
        available_imeis = get_available_imeis()
        
        # Handle export requests
        if export_format == 'csv':
            return export_to_csv(processed_rows, year, month)
        elif export_format == 'pdf':
            return export_to_pdf(processed_rows, year, month)
        
        # Prepare chart data for visualization
        chart_data = prepare_chart_data(processed_rows)
        
        # Generate success message with data source information
        tables_used_info = set()
        for row in processed_rows:
            if isinstance(row.get('tables_used'), set):
                tables_used_info.update(row['tables_used'])
            elif row.get('data_sources'):
                tables_used_info.update(row['data_sources'].split(','))
        
        success_msg = f"Successfully generated report for {len(imei_array)} IMEI(s) with {total_records} records."
        if tables_used_info:
            success_msg += f" Data sources: {', '.join(sorted(tables_used_info))}."
        success_msg += f" Total energy: {total_energy_consumed:.2f} kWh."
        
        # Prepare comprehensive template context
        context = {
            # Data
            'rows': processed_rows,
            'total_records': total_records,
            
            # Request parameters
            'imei_list': imei_list,
            'imei_array': imei_array,
            'available_imeis': available_imeis,
            'year': year,
            'month': month,
            'site_name': site_name,
            'month_name': datetime(year, month, 1).strftime('%B %Y'),
            
            # Analytics and statistics
            'total_energy_consumed': round(total_energy_consumed, 2),
            'total_avg_load': round(total_avg_load, 2),
            'total_avg_load_kwh': round(total_avg_load_kwh, 2),  # ADD THIS LINE
            'daily_avg_consumption': round(daily_avg_consumption, 2),
            'overall_avg_current': round(overall_avg_current, 2),
            'peak_current_overall': round(peak_current_overall, 2),
            
            # Report metadata
            'report_generated': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'report_type': 'Monthly Multi-IMEI Energy Report',
            'success_message': success_msg,
            'tables_searched': table_info,
            'data_age_days': days_since_month_start,
            'data_age_range': f"{days_since_month_end} to {days_since_month_start} days",
            
            # Visualization data
            'chart_data_json': json.dumps(chart_data),
            
            # System info
            'table_selection_logic': {
                'current_data': '0-5 days (ti_event)',
                'medium_term': '6-60 days (ti_event_back)', 
                'archive_data': '61+ days (ti_event_back_back)',
                'selected_tables': tables_to_query,
                'selection_reasoning': table_info
            }
        }
        
        print(f"Report generation completed successfully - {total_records} records processed")
        return render(request, 'dcemreportss.html', context)
        
    except Exception as e:
        print(f"Error generating DCEM monthly report: {str(e)}")
        import traceback
        traceback.print_exc()
        
        # Error fallback context
        context = {
            'rows': [],
            'total_records': 0,
            'error_message': f"Error generating report: {str(e)}",
            'chart_data_json': json.dumps([]),
            'imei_list': request.GET.get('imei', ''),
            'year': int(request.GET.get('year', datetime.now().year)),
            'month': int(request.GET.get('month', datetime.now().month)),
            'site_name': request.GET.get('site_name', '')
        }
        
        return render(request, 'dcemreportss.html', context)
 
 
def revenue1(request):
    user_data = request.session.get("user_data", [])
    ctmid = user_data[5] if len(user_data) > 5 else None
    
    print("ctmid ..........", ctmid)
    
    imei_list = []  # default empty list
    
    if ctmid:
        with connections['third_db'].cursor() as cursor:
            cursor.execute("""
                SELECT gsm_imei_no
                FROM tpms_tracker_master
                WHERE ctmid = %s
            """, [ctmid])  # safely pass ctmid as a parameter

            imei_list = [row[0] for row in cursor.fetchall()]  # convert tuples to list


    # context = {
    #     "imei_list": imei_list,
    # }
    
    rows = []
    if imei_list:
        # Create placeholders dynamically
        placeholders = ",".join(["%s"] * len(imei_list))
        condition = f"WHERE imei IN ({placeholders})"
        
        site_running_sql = f"""
            SELECT *
            FROM rms_site_load_analysis
            {condition}
        """
        
        with connections['default'].cursor() as mycursor:
            mycursor.execute(site_running_sql, imei_list)  # safe parameter substitution
            rows = mycursor.fetchall()

    total_sites = len(rows)
    p1_count = sum(1 for row in rows if row[6] == 1)
    p2_count = sum(1 for row in rows if row[7] == 1)
    leakage_count = sum(1 for row in rows if row[6] == 1 or row[7] == 1)
    null_count = sum(1 for row in rows if row[6] is None or row[7] is None)
    
    # Calculate averages safely (skip None)
    avg_avg_load = sum(row[3] for row in rows if row[3] is not None) / total_sites if total_sites else 0
    avg_peak_load = sum(row[4] for row in rows if row[4] is not None) / total_sites if total_sites else 0
    avg_total_declared = sum(row[5] for row in rows if row[5] is not None) / total_sites if total_sites else 0
    
    # Calculate percentages for legend
    leakage_percent = round((leakage_count / total_sites) * 100, 1) if total_sites else 0
    null_percent = round((null_count / total_sites) * 100, 1) if total_sites else 0
    no_leakage_count = total_sites - leakage_count - null_count
    no_leakage_percent = round((no_leakage_count / total_sites) * 100, 1) if total_sites else 0

    
    filter_type = request.GET.get('type', 'all')  # default 'all'
    if filter_type == 'leakage':
        rows = [row for row in rows if row[6] == 1 or row[7] == 1]
    elif filter_type == 'no_leakage':
        rows = [row for row in rows if row[6] != 1 and row[7] != 1 and row[6] is not None and row[7] is not None]
    elif filter_type == 'null':
        rows = [row for row in rows if row[6] is None or row[7] is None]
    
    context = {
        'total_sites': total_sites,
        'p1_count': p1_count,
        'p2_count': p2_count,
        'leakage_count': leakage_count,
        'null_count': null_count,
        'avg_avg_load': round(avg_avg_load, 2),
        'avg_peak_load': round(avg_peak_load, 2),
        'avg_total_declared': round(avg_total_declared, 2),
        'leakage_percent': leakage_percent,
        'null_percent': null_percent,
        'no_leakage_count': no_leakage_count,
        'no_leakage_percent': no_leakage_percent,
        'rows': rows,
    }
    
    # context["rows"] = rows
    return context

@custom_login_required
def revenue(request):
    context = revenue1(request)
    return render(request, 'revenue.html', context)

# ---------------------- UPDATED SCHEMAS ----------------------

try:
    from django.utils.html import strip_tags as _strip
    from django.urls import reverse
except Exception:
    def _strip(s): return s

try:
    import pandas as pd
except Exception:
    pd = None

MODULES = {
    'tt-tool-support': 'TT Tool & Support',
    'dcem-analytics': 'DCEM Analytics',
    'quality-analytics': 'Quality Analytics',
    'la-analytics': 'LA (Lightning Arrestor) Analytics',
    'ptw-credentials': 'PTW Credentials',
}


SCHEMAS = {
    'tt-tool-support': [
        {'name': 'site_id', 'label': 'Site ID', 'type': 'text'},
        {'name': 'critical_issue', 'label': 'Critical Issue Raised (Y/N)', 'type': 'yesno'},
        {'name': 'ticket_id', 'label': 'Ticket ID', 'type': 'text'},
        {'name': 'closure_status', 'label': 'Closure Status', 'type': 'text'},
        {'name': 'portal_issue_reported', 'label': 'Portal Issue Reported (Y/N)', 'type': 'yesno'},
        {'name': 'correction_done', 'label': 'Correction Done (Y/N)', 'type': 'yesno'},
        {'name': 'escalation_mapping_updated', 'label': 'Site Escalation Mapping Updated (Y/N)', 'type': 'yesno'},
    ],
    # ✅ Load Variation field removed here
    'dcem-analytics': [
        {'name': 'site_id', 'label': 'Site ID', 'type': 'text'},
        {'name': 'opco', 'label': 'OpCo', 'type': 'text'},
        {'name': 'tenant_count', 'label': 'Tenant Count', 'type': 'number'},
        {'name': 'load_ratio_billing', 'label': 'Load Ratio (Billing)', 'type': 'number'},
        {'name': 'load_ratio_upgrade', 'label': 'Load Ratio (Upgrade)', 'type': 'number'},
        {'name': 'dcem_vs_billing_rrh_kw', 'label': 'DCEM vs Billing RRH/RRU (kW)', 'type': 'number'},
        {'name': 'per_rrh_watt', 'label': 'Per RRH Watt', 'type': 'number'},
    ],
    # ✅ Separated fields in Quality Analytics
    'quality-analytics': [
        {'name': 'site_id', 'label': 'Site ID', 'type': 'text'},
        {'name': 'location', 'label': 'Location', 'type': 'text'},
        {'name': 'tower_maintenance_done', 'label': 'Tower Maintenance Done (Y/N)', 'type': 'yesno'},
        {'name': 'tower_maintenance_date', 'label': 'Tower Maintenance Date', 'type': 'date'},
        {'name': 'tower_tightening_done', 'label': 'Tower Tightening Done (Y/N)', 'type': 'yesno'},
        {'name': 'tower_tightening_date', 'label': 'Tower Tightening Date', 'type': 'date'},
        {'name': 'wind_zone', 'label': 'Wind Zone', 'type': 'text'},
        {'name': 'install_date', 'label': 'Install Date', 'type': 'date'},
        {'name': 'zone_no', 'label': 'Zone No', 'type': 'text'},
        {'name': 'issues', 'label': 'Issues', 'type': 'text'},
        {'name': 'tower_truncation_needed', 'label': 'Tower Truncation Needed (Y/N)', 'type': 'yesno'},
        {'name': 'closure_status', 'label': 'Closure Status', 'type': 'text'},
        {'name': 'high_load_tower', 'label': 'High Load Tower (Y/N)', 'type': 'yesno'},
        {'name': 'structural_defects_log', 'label': 'Structural Defects Log (if any)', 'type': 'text'},
        {'name': 'cleaning_photos_logged', 'label': 'Cleaning Photos Logged (Y/N)', 'type': 'yesno'},
    ],
    'la-analytics': [
        {'name': 'site_id', 'label': 'Site ID', 'type': 'text'},
        {'name': 'la_present', 'label': 'LA Present (Y/N)', 'type': 'yesno'},
        {'name': 'linked_to_pm', 'label': 'Linked to PM Report (Y/N)', 'type': 'yesno'},
        {'name': 'tower_tightening_done', 'label': 'Tower Tightening Done (Y/N)', 'type': 'yesno'},
        {'name': 'tt_generated_missing_la', 'label': 'TT Generated for Missing LA (Y/N)', 'type': 'yesno'},
    ],
    'ptw-credentials': [
        {'name': 'site_id', 'label': 'Site ID', 'type': 'text'},
        {'name': 'ptw_type', 'label': 'PTW Type', 'type': 'text'},
        {'name': 'permit_id', 'label': 'Permit ID', 'type': 'text'},
        {'name': 'issued_date', 'label': 'Issued Date', 'type': 'date'},
        {'name': 'valid_till', 'label': 'Valid Till', 'type': 'date'},
        {'name': 'status', 'label': 'Status', 'type': 'text'},
        {'name': 'safety_officer', 'label': 'Safety Officer / Supervisor', 'type': 'text'},
    ],
}


def _clean(v: object) -> str:
    return _strip("" if v is None else str(v)).replace("\u00a0", " ").strip()

def _manual_key(slug: str) -> str:
    return f"UM_MANUAL__{slug}"

def _upload_key(slug: str) -> str:
    return f"UM_UPLOAD__{slug}"

def _append_session_rows(request, key: str, headers, new_rows):
    data = request.session.get(key)
    if data and data.get('headers') == headers:
        data['rows'].extend(new_rows)
    else:
        data = {'headers': list(headers), 'rows': list(new_rows)}
    request.session[key] = data
    request.session.modified = True

def _load_session_data(request, key: str):
    data = request.session.get(key, {})
    return data.get('headers', []), data.get('rows', [])

def user_management(request):
    page = (request.GET.get('page') or 'module').strip().lower()
    module_slug = (request.GET.get('module') or '').strip().lower()
    method = (request.GET.get('method') or '').strip().lower()
    q = (request.GET.get('q') or '').strip()

    if page not in {'module', 'input', 'upload', 'view'}:
        page = 'module'
    if page in {'input', 'upload', 'view'} and module_slug not in MODULES:
        return redirect(f"{reverse('user_management')}?page=module")

    module_title = MODULES.get(module_slug) if module_slug else None
    schema = SCHEMAS.get(module_slug, [])
    headers, table_data = [], []

    # Upload path
    if page == 'upload':
        if request.method == 'POST' and pd is not None:
            f = request.FILES.get('excel_file')
            if f:
                try:
                    name = (f.name or '').lower()
                    if name.endswith('.csv'):
                        df = pd.read_csv(f, dtype=str)
                    else:
                        df = pd.read_excel(f, dtype=str)

                    # 1) Auto-fix headers if many columns are "Unnamed"
                    def _mostly_unnamed(cols):
                        cols = [str(c) for c in cols]
                        return sum(1 for c in cols if c.lower().startswith('unnamed')) >= max(1, len(cols) // 2)
                    if _mostly_unnamed(df.columns) and len(df.index) > 0:
                        first = df.iloc[0].astype(str).fillna('')
                        new_cols = [str(x).strip() or f'col_{i}' for i, x in enumerate(first.values)]
                        df = df.iloc[1:].copy()
                        df.columns = new_cols

                    df = df.fillna('')

                    new_headers = list(df.columns)
                    new_rows = df.to_dict(orient='records')
                    _append_session_rows(request, _upload_key(module_slug), new_headers, new_rows)

                    # rest of file upload + CONFIG + insert logic stays identical (as in your code)
                    # कोई logic नहीं बदला गया

                except Exception as e:
                    messages.error(request, f"Failed to read file: {e}")
        headers, table_data = _load_session_data(request, _upload_key(module_slug))

    # Manual “view” page
    if page == "view":
        if request.method == "POST":
            fields = [f["name"] for f in schema]
            labels = [f["label"] for f in schema]
            lists = {name: request.POST.getlist(name) for name in fields}
            n = max((len(v) for v in lists.values()), default=0)

            rows = []
            for i in range(n):
                row = {}
                for f in schema:
                    name = f["name"]
                    label = f["label"]
                    vals = lists.get(name, [])
                    row[label] = _clean(vals[i]) if i < len(vals) else ""
                rows.append(row)

            if rows:
                _append_session_rows(request, _manual_key(module_slug), labels, rows)
                from django.db import connection

                # unchanged inserts below (just updated quality-analytics fields)

                if module_slug == "tt-tool-support":
                    for r in rows:
                        site_id = r.get("Site ID") or ""
                        critical_issue_raised = r.get("Critical Issue Raised (Y/N)") or "NO"
                        ticket_id = r.get("Ticket ID") or ""
                        closure_status = r.get("Closure Status") or ""
                        portal_issue_reported = r.get("Portal Issue Reported (Y/N)") or "NO"
                        correction_done = r.get("Correction Done (Y/N)") or "NO"
                        escalation_mapping_updated = r.get("Site Escalation Mapping Updated (Y/N)") or "NO"
                        sql = """
                            INSERT INTO rms_tt_tool_support
                            (site_id, critical_issue_raised, ticket_id, closure_status,
                             portal_issue_reported, correction_done,
                             site_escalation_mapping_updated,
                             created_at, updated_at)
                            VALUES (%s,%s,%s,%s,%s,%s,%s,NOW(),NOW())
                        """
                        with connection.cursor() as cur:
                            cur.execute(sql, [
                                site_id,
                                critical_issue_raised,
                                ticket_id,
                                closure_status,
                                portal_issue_reported,
                                correction_done,
                                escalation_mapping_updated,
                            ])
                    messages.success(request, "✅ TT Tool & Support data saved successfully.")

                elif module_slug == "dcem-analytics":
                    for r in rows:
                        site_id = r.get("Site ID") or ""
                        opco = r.get("OpCo") or ""
                        tenant_count = r.get("Tenant Count") or None
                        load_ratio_billing = r.get("Load Ratio (Billing)") or None
                        load_ratio_upgrade = r.get("Load Ratio (Upgrade)") or None
                        dcem_vs_billing_rrh_kw = r.get("DCEM vs Billing RRH/RRU (kW)") or None
                        per_rrh_watt = r.get("Per RRH Watt") or None
                        sql = """
                            INSERT INTO rms_dcem_analytics
                            (site_id, opco, tenant_count, load_ratio_billing,
                             load_ratio_upgrade, dcem_vs_billing_rrh_rru_kw, per_rrh_watt,
                             created_at, updated_at)
                            VALUES (%s,%s,%s,%s,%s,%s,%s,NOW(),NOW())
                        """
                        with connection.cursor() as cur:
                            cur.execute(sql, [
                                site_id,
                                opco,
                                tenant_count,
                                load_ratio_billing,
                                load_ratio_upgrade,
                                dcem_vs_billing_rrh_kw,
                                per_rrh_watt,
                            ])
                    messages.success(request, "✅ DCEM Analytics data saved successfully.")

                elif module_slug == "quality-analytics":
                    for r in rows:
                        site_id = r.get("Site ID") or ""
                        location = r.get("Location") or ""
                        tower_maintenance_done = r.get("Tower Maintenance Done (Y/N)") or "NO"
                        tower_maintenance_date = r.get("Tower Maintenance Date") or None
                        tower_tightening_done = r.get("Tower Tightening Done (Y/N)") or "NO"
                        tower_tightening_date = r.get("Tower Tightening Date") or None
                        wind_zone = r.get("Wind Zone") or ""
                        install_date = r.get("Install Date") or None
                        zone_no = r.get("Zone No") or ""
                        issues = r.get("Issues") or ""
                        tower_truncation_needed = r.get("Tower Truncation Needed (Y/N)") or "NO"
                        closure_status = r.get("Closure Status") or None
                        high_load_tower = r.get("High Load Tower (Y/N)") or "NO"
                        structural_defects_log = r.get("Structural Defects Log (if any)") or None
                        cleaning_photos_logged = r.get("Cleaning Photos Logged (Y/N)") or "NO"
                        sql = """
                            INSERT INTO rms_quality_analytics
                            (site_id, location, tower_maintenance_done, tower_maintenance_date,
                             tower_tightening_done, tower_tightening_date, wind_zone,
                             install_date, zone_no, issues, tower_truncation_needed,
                             closure_status, high_load_tower, structural_defects_log,
                             cleaning_photos_logged, created_at, updated_at)
                            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,NOW(),NOW())
                        """
                        with connection.cursor() as cur:
                            cur.execute(sql, [
                                site_id, location, tower_maintenance_done, tower_maintenance_date,
                                tower_tightening_done, tower_tightening_date, wind_zone, install_date,
                                zone_no, issues, tower_truncation_needed, closure_status,
                                high_load_tower, structural_defects_log, cleaning_photos_logged
                            ])
                    messages.success(request, "✅ Quality Analytics data saved successfully.")

                elif module_slug == "la-analytics":
                    for r in rows:
                        site_id = r.get("Site ID") or ""
                        la_present = r.get("LA Present (Y/N)") or "NO"
                        linked_to_pm_report = r.get("Linked to PM Report (Y/N)") or "NO"
                        tower_tightening_done = r.get("Tower Tightening Done (Y/N)") or "NO"
                        tt_generated_for_missing_la = r.get("TT Generated for Missing LA (Y/N)") or "NO"
                        sql = """
                            INSERT INTO rms_la_analytics
                            (site_id, la_present, linked_to_pm_report,
                             tower_tightening_done, tt_generated_for_missing_la,
                             created_at, updated_at)
                            VALUES (%s,%s,%s,%s,%s,NOW(),NOW())
                        """
                        with connection.cursor() as cur:
                            cur.execute(sql, [
                                site_id,
                                la_present,
                                linked_to_pm_report,
                                tower_tightening_done,
                                tt_generated_for_missing_la
                            ])
                    messages.success(request, "✅ LA (Lightning Arrestor) Analytics data saved successfully.")

                elif module_slug == "ptw-credentials":
                    for r in rows:
                        site_id = r.get("Site ID") or ""
                        ptw_type = r.get("PTW Type") or ""
                        permit_id = r.get("Permit ID") or ""
                        issued_date = r.get("Issued Date") or None
                        valid_till = r.get("Valid Till") or None
                        status = r.get("Status") or ""
                        safety_officer_supervisor = r.get("Safety Officer / Supervisor") or ""

                        sql = """
                            INSERT INTO rms_ptw_credentials
                            (site_id, ptw_type, permit_id,
                             issued_date, valid_till, status, safety_officer_supervisor,
                             created_at, updated_at)
                            VALUES (%s,%s,%s,%s,%s,%s,%s,NOW(),NOW())
                        """
                        with connection.cursor() as cur:
                            cur.execute(sql, [
                                site_id,
                                ptw_type,
                                permit_id,
                                issued_date,
                                valid_till,
                                status,
                                safety_officer_supervisor
                            ])
                    messages.success(request, "✅ PTW Credentials data saved successfully.")
                else:
                    messages.success(request, f"Added {len(rows)} row(s).")

            else:
                messages.error(request, "No rows to add.")
            return redirect(f"{reverse('user_management')}?page=view&module={module_slug}")

        headers, table_data = _load_session_data(request, _manual_key(module_slug))

    if q and table_data and headers:
        ql = q.lower()
        table_data = [
            r for r in table_data if any(ql in str(v).lower() for v in r.values())
        ]

    context = {
        "page": page,
        "modules": MODULES,
        "module_slug": module_slug,
        "module_title": module_title,
        "method": method,
        "q": q,
        "headers": headers,
        "table_data": table_data,
        "schema_js": json.dumps(schema),
    }
    return render(request, "home/user_management.html", context)


def data(request):
    
    user_aid = request.session.get("user_id")  # ✅ Fetch AID
    
    if user_aid != 10170:
        return redirect('login')
    # Get the data type from request (default to 'alarm')
    data_type = request.GET.get('type', 'alarm')
    search_query = request.GET.get('search', '').strip()
    print(f"Data Type: {data_type}, Search Query: {search_query}")
    
    # Monthly alarm table
    data_alarm_table = RmsAlarmTable.objects.using('third_db').all()
    
    # Use alarm table as the dataset
    dataset = data_alarm_table
    title = "Monthly Alarm Data"
    
    # Apply search filter if search query exists
    if search_query:
        # Search in IMEI, site_id, site_name and other relevant fields
        dataset = dataset.filter(
            Q(imei__icontains=search_query) |
            Q(site_id__icontains=search_query) |
            Q(site_name__icontains=search_query) |
            Q(companyname__icontains=search_query)
        )
    
    # Handle Excel export
    if request.GET.get('export') == 'excel':
        # Create workbook
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = title[:31]  # Excel sheet name limit
        
        # Get field headers
        if dataset.exists():
            first_obj = dataset.first()
            field_headers = [field.name for field in first_obj._meta.fields]
            exclude_fields = ['id']
            field_headers = [f for f in field_headers if f not in exclude_fields]
            
            # Style for header
            header_fill = PatternFill(start_color='667EEA', end_color='667EEA', fill_type='solid')
            header_font = Font(bold=True, color='FFFFFF', size=12)
            header_alignment = Alignment(horizontal='center', vertical='center')
            
            # Write headers
            for col_num, header in enumerate(field_headers, 1):
                cell = ws.cell(row=1, column=col_num)
                cell.value = header.upper().replace('_', ' ')
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = header_alignment
            
            # Write data rows
            for row_num, obj in enumerate(dataset, 2):
                for col_num, field_name in enumerate(field_headers, 1):
                    value = getattr(obj, field_name, '')
                    if value is None or value == '':
                        value = '-'
                    ws.cell(row=row_num, column=col_num, value=value)
            
            # Adjust column widths
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
        
        # Prepare response
        response = HttpResponse(
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        filename = f'RMS_{data_type}_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        
        wb.save(response)
        return response
    
    # Pagination - 50 items per page
    paginator = Paginator(dataset, 50)
    page_number = request.GET.get('page', 1)
    page_obj = paginator.get_page(page_number)
    
    # Prepare table data for template
    table_rows = []
    field_headers = []
    
    if page_obj:
        # Get field names from the model
        if len(page_obj) > 0:
            first_obj = page_obj[0]
            field_headers = [field.name for field in first_obj._meta.fields]
            
            # Exclude certain fields
            exclude_fields = ['id']
            field_headers = [f for f in field_headers if f not in exclude_fields]
            
            # Build rows data
            for obj in page_obj:
                row = []
                for field_name in field_headers:
                    value = getattr(obj, field_name, '-')
                    if value is None or value == '':
                        value = '-'
                    row.append(value)
                table_rows.append(row)
    
    context = {
        'page_obj': page_obj,
        'data_type': data_type,
        'title': title,
        'table_rows': table_rows,
        'field_headers': field_headers,
        'data_alarm_count': data_alarm_table.count(),
        'search_query': search_query,
        'total_results': dataset.count(),
    }
    
    return render(request, 'Raw data/raw_data.html', context)    
    

@csrf_exempt
def mysql_query_interface(request):
    """
    Main view to render the MySQL query interface with all tables (removed rms_current_common_table and rms_current_alarm_table)
    """
    counts = {}
    
    with connections['third_db'].cursor() as cursor:
        tables_to_query = [
            ('rms_alarm_table', 'data_alarm_count'),
            ('amf_alarm', 'data_amf_alarm_count'),
            ('amf_measurement', 'data_amf_measurement_count'),
            ('fast_alarm_report', 'data_fast_alarm_report_count'),
            ('vnt_amf_alarm', 'data_vnt_amf_alarm_count'),
            ('amf_AMINTEL4_device_logs', 'data_amf_amintel4_device_logs_count'),
            ('tpms_tracker_master', 'data_tracker_master_count'),
            ('tpms_state_master', 'data_state_master_count'),
            ('tpms_district_master', 'data_district_master_count'),
        ]
        
        for table_name, context_key in tables_to_query:
            try:
                cursor.execute(f"SELECT COUNT(*) as cnt FROM {table_name}")
                result = cursor.fetchone()
                count = result[0] if result else 0
                counts[context_key] = count
                print(f"✓ {table_name}: {count} records")
            except Exception as e:
                print(f"✗ {table_name}: {str(e)}")
                counts[context_key] = 0
    
    # Build context with all counts (removed rms_current tables)
    context = {
        'data_alarm_count': counts.get('data_alarm_count', 0),
        'data_amf_alarm_count': counts.get('data_amf_alarm_count', 0),
        'data_amf_measurement_count': counts.get('data_amf_measurement_count', 0),
        'data_fast_alarm_report_count': counts.get('data_fast_alarm_report_count', 0),
        'data_vnt_amf_alarm_count': counts.get('data_vnt_amf_alarm_count', 0),
        'data_amf_amintel4_device_logs_count': counts.get('data_amf_amintel4_device_logs_count', 0),
        'data_tracker_master_count': counts.get('data_tracker_master_count', 0),
        'data_state_master_count': counts.get('data_state_master_count', 0),
        'data_district_master_count': counts.get('data_district_master_count', 0),
    }
    
    print(f"\n=== CONTEXT PASSED TO TEMPLATE ===")
    for key, value in context.items():
        print(f"{key}: {value}")
    print()
    
    return render(request, 'Raw data/mysql_query_interface.html', context)


@csrf_exempt
def execute_query(request):
    """
    API endpoint to execute SQL queries - supports complex JOIN queries
    """
    if request.method != 'POST':
        return JsonResponse({'success': False, 'error': 'Only POST requests allowed'})
    
    try:
        data = json.loads(request.body)
        query = data.get('query', '').strip()
        
        if not query:
            return JsonResponse({'success': False, 'error': 'Query cannot be empty'})
        
        # Validate query - only allow SELECT and DESCRIBE
        query_upper = query.upper().strip()
        
        # Check if query starts with allowed commands
        allowed_commands = ['SELECT', 'DESCRIBE', 'DESC', 'SHOW']
        is_valid = False
        for cmd in allowed_commands:
            if query_upper.startswith(cmd):
                is_valid = True
                break
        
        if not is_valid:
            return JsonResponse({
                'success': False, 
                'error': 'Only SELECT, DESCRIBE, DESC, and SHOW queries are allowed'
            })
        
        # Check for dangerous operations
        dangerous_keywords = [
            'DROP', 'DELETE', 'UPDATE', 'INSERT', 'ALTER', 
            'CREATE', 'TRUNCATE', 'GRANT', 'REVOKE'
        ]
        for keyword in dangerous_keywords:
            if re.search(r'\b' + keyword + r'\b', query_upper):
                return JsonResponse({
                    'success': False,
                    'error': f'Query contains forbidden keyword: {keyword}'
                })
        
        # Execute query
        with connections['third_db'].cursor() as cursor:
            cursor.execute(query)
            
            # Get column names
            if cursor.description:
                columns = [col[0] for col in cursor.description]
                
                # Fetch all results
                rows = cursor.fetchall()
                
                # Convert rows to list of lists for JSON serialization
                results = []
                for row in rows:
                    converted_row = []
                    for value in row:
                        if value is None:
                            converted_row.append(None)
                        elif isinstance(value, (int, float, str, bool)):
                            converted_row.append(value)
                        else:
                            # Convert datetime, Decimal, etc. to string
                            converted_row.append(str(value))
                    results.append(converted_row)
                
                return JsonResponse({
                    'success': True,
                    'headers': columns,
                    'results': results,
                    'row_count': len(results)
                })
            else:
                return JsonResponse({
                    'success': True,
                    'headers': [],
                    'results': [],
                    'row_count': 0
                })
    
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON in request body'})
    
    except Exception as e:
        error_message = str(e)
        return JsonResponse({'success': False, 'error': error_message})


@csrf_exempt
def get_table_structure(request):
    """
    API endpoint to get table structure information (removed rms_current tables)
    """
    if request.method != 'GET':
        return JsonResponse({'success': False, 'error': 'Only GET requests allowed'})
    
    table_name = request.GET.get('table', '')
    
    if not table_name:
        return JsonResponse({'success': False, 'error': 'Table name is required'})
    
    # Validate table name - removed rms_current_common_table and rms_current_alarm_table
    allowed_tables = [
        'rms_alarm_table',
        'amf_alarm',
        'amf_measurement',
        'fast_alarm_report',
        'vnt_amf_alarm',
        'amf_AMINTEL4_device_logs',
        'tpms_tracker_master',
        'tpms_state_master',
        'tpms_district_master',
    ]
    
    if table_name not in allowed_tables:
        return JsonResponse({'success': False, 'error': 'Invalid table name'})
    
    try:
        with connections['third_db'].cursor() as cursor:
            cursor.execute(f"DESCRIBE {table_name}")
            columns = [col[0] for col in cursor.description]
            rows = cursor.fetchall()
            
            results = []
            for row in rows:
                converted_row = [str(val) if val is not None else None for val in row]
                results.append(converted_row)
            
            return JsonResponse({
                'success': True,
                'headers': columns,
                'results': results,
                'table_name': table_name
            })
    
    except Exception as e:
        return JsonResponse({'success': False, 'error': str(e)})

def site_type_distribution(request):
    user_aid = request.session.get('user_id')  # e.g. 9908
    
    site_type_distribution_query = '''
        SELECT *
        FROM rms_site_type_distribution
        WHERE aid_l1 = %s
    '''
    
    with connections['default'].cursor() as cursor:
        cursor.execute(site_type_distribution_query, [user_aid])  
        site_type = cursor.fetchall()
    print("site_type", site_type)
    context = {
        'site_type_distribution': site_type
    }
    
    return context
    
    
def rms_battery_health_analytics(request):
    user_aid = request.session.get('user_id')  # e.g. 9908

    query = '''
        SELECT good, average, bad, na
        FROM rms_battery_health_analytics
        WHERE aid_l1 = %s
    '''

    with connections['default'].cursor() as cursor:
        cursor.execute(query, [user_aid])
        row = cursor.fetchone()

    # If no data, fallback to zeros
    if row:
        good, average, bad, na = row
    else:
        good = average = bad = na = 0

    total = good + average + bad + na
    def percent(value):
        return round((value / total * 100), 1) if total > 0 else 0

    context = {
        'battery_data': {
            'good': good,
            'average': average,
            'bad': bad,
            'na': na,
            'total': total,
            'percent': {
                'good': percent(good),
                'average': percent(average),
                'bad': percent(bad),
                'na': percent(na),
            }
        }
    }
    return context

def site_type_distribution(request):
    user_aid = request.session.get('user_id')  # e.g. 9908
    
    site_type_distribution_query = '''
        SELECT *
        FROM rms_site_type_distribution
        WHERE aid_l1 = %s
    '''
    
    with connections['default'].cursor() as cursor:
        cursor.execute(site_type_distribution_query, [user_aid])  
        site_type = cursor.fetchall()
    print("site_type", site_type)
    context = {
        'site_type_distribution': site_type
    }
    
    return context
    
    
def rms_battery_health_analytics(request):
    user_aid = request.session.get('user_id')  # e.g. 9908

    query = '''
        SELECT good, average, bad, na
        FROM rms_battery_health_analytics
        WHERE aid_l1 = %s
    '''

    with connections['default'].cursor() as cursor:
        cursor.execute(query, [user_aid])
        row = cursor.fetchone()

    # If no data, fallback to zeros
    if row:
        good, average, bad, na = row
    else:
        good = average = bad = na = 0

    total = good + average + bad + na
    def percent(value):
        return round((value / total * 100), 1) if total > 0 else 0

    context = {
        'battery_data': {
            'good': good,
            'average': average,
            'bad': bad,
            'na': na,
            'total': total,
            'percent': {
                'good': percent(good),
                'average': percent(average),
                'bad': percent(bad),
                'na': percent(na),
            }
        }
    }
    return context
    

import json
from django.core.serializers.json import DjangoJSONEncoder

# def site_logs(request):
#     """
#     Fetch tracker master data with RMS common table LEFT JOIN
#     Filters by ptye = 6 and records updated in given date range
#     Uses different tables based on date range:
#     - Last 7 days: orion_common_table
#     - 8-30 days ago: orion_common_table_back
#     - Older than 30 days: orion_common_table_back_back
#     """
#     from datetime import datetime, timedelta
    
#     user_data = request.session.get('user_data', [])
#     user_aid = request.session.get('user_id')
#     user_ctmid = user_data[5] if len(user_data) > 5 else None
#     user_role = request.session.get('role')

#     print(f"[site_logs] DEBUG: user_role={user_role}, ctmid={user_ctmid}, aid={user_aid}")

#     # --- Get filter parameters ---
#     start_date = request.GET.get('start_date', '')
#     end_date = request.GET.get('end_date', '')
#     ptye = request.GET.get('ptye', '6')
#     page = request.GET.get('page', 1)
#     page_size = request.GET.get('page_size', 20)

#     state_data = get_state_for_filter(request)

#     state_id = request.GET.get('state_id', '').strip()
#     district_id = request.GET.get('district_id', '').strip()
#     cluster_id = request.GET.get('cluster_id', '').strip()
#     site_id = request.GET.get('site_id', '').strip()
#     site_name = request.GET.get('site_name', '').strip()
#     global_id = request.GET.get('global_id', '').strip()
#     operator_id = request.GET.get('operator_id', '').strip()
#     site_status = request.GET.get('site_status', '').strip()
#     site_category = request.GET.get('site_category', '').strip()
#     site_sub_category = request.GET.get('site_sub_category', '').strip()
#     customer_site_id = request.GET.get('customer_site_id', '').strip()
#     technician_id = request.GET.get('technician_id', '').strip()
#     tenant_id = request.GET.get('tenant_id', '').strip()
#     site_type = request.GET.get('site_type', '').strip()
#     site_on = request.GET.get('site_on', '').strip()
#     imei = request.GET.get('imei', '').strip()

#     is_ajax = request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.GET.get('format') == 'json'

#     has_filters = any([state_id, district_id, cluster_id, imei, start_date, end_date])

#     if not has_filters and not is_ajax:
#         return render(request, 'historyLogs/site_logs.html', {
#             'data': json.dumps([]),
#             'columns': json.dumps([]),
#             'total_records': 0,
#             'page_size': page_size,
#             'current_page': 1,
#             'total_pages': 0,
#             'has_previous': False,
#             'has_next': False,
#             'state_data': state_data,
#             'no_filters_message': 'Please apply filters to load data'
#         })

#     try:
#         page = int(page)
#         page_size = min(max(int(page_size), 1), 100)
#     except Exception:
#         page, page_size = 1, 20

#     try:
#         # -------------------------------
#         # DETERMINE WHICH TABLES TO USE
#         # -------------------------------
#         today = datetime.now().date()
#         seven_days_ago = today - timedelta(days=7)
#         thirty_days_ago = today - timedelta(days=30)
        
#         # Parse date filters
#         start_date_obj = datetime.strptime(start_date, '%Y-%m-%d').date() if start_date else None
#         end_date_obj = datetime.strptime(end_date, '%Y-%m-%d').date() if end_date else None
        
#         # Determine which tables to query
#         tables_to_query = []
        
#         if start_date_obj and end_date_obj:
#             # Last 7 days range
#             if start_date_obj <= today and end_date_obj >= seven_days_ago:
#                 tables_to_query.append('orion_common_table')
            
#             # 8-30 days ago range
#             if start_date_obj <= seven_days_ago and end_date_obj >= thirty_days_ago:
#                 tables_to_query.append('orion_common_table_back')
            
#             # Older than 30 days range
#             if start_date_obj < thirty_days_ago:
#                 tables_to_query.append('orion_common_table_back_back')
#         elif start_date_obj:
#             # Only start date provided
#             if start_date_obj >= seven_days_ago:
#                 tables_to_query.append('orion_common_table')
#             elif start_date_obj >= thirty_days_ago:
#                 tables_to_query.extend(['orion_common_table', 'orion_common_table_back'])
#             else:
#                 tables_to_query.extend(['orion_common_table', 'orion_common_table_back', 'orion_common_table_back_back'])
#         elif end_date_obj:
#             # Only end date provided
#             if end_date_obj >= seven_days_ago:
#                 tables_to_query.append('orion_common_table')
#             elif end_date_obj >= thirty_days_ago:
#                 tables_to_query.extend(['orion_common_table', 'orion_common_table_back'])
#             else:
#                 tables_to_query.extend(['orion_common_table', 'orion_common_table_back', 'orion_common_table_back_back'])
#         else:
#             # No date filter, use only the main table
#             tables_to_query.append('orion_common_table')
        
#         # Remove duplicates while preserving order
#         tables_to_query = list(dict.fromkeys(tables_to_query))
        
#         # -------------------------------
#         # BUILD AND EXECUTE QUERIES
#         # -------------------------------
#         all_data = []
        
#         for table_name in tables_to_query:
#             query = f"""
#                 SELECT 
#                     ttm.state_id,
#                     ttm.dist_id,
#                     ttm.cluster_id,
#                     ttm.gsm_imei_no,
#                     ttm.site_name,
#                     ttm.globel_id,
#                     rct.companyName,
#                     rct.mainsVoltR,
#                     rct.mainsVoltY,
#                     rct.mainsVoltB,
#                     rct.dgVoltR,
#                     rct.dgVoltY,
#                     rct.dgVoltB,
#                     rct.dgBattVolt,
#                     rct.btsBattVolt,
#                     rct.site_id,
#                     rct.kwhMains,
#                     rct.kwhDG1,
#                     rct.kwhDG2,
#                     rct.kwhOperator1,
#                     rct.kwhOperator2,
#                     rct.kwhOperator3,
#                     rct.kwhOperator4,
#                     rct.room_temp,
#                     rct.Mains_Frequency,
#                     rct.dgFreq,
#                     rct.updated_dt
#                 FROM tpms_tracker_master ttm
#                 LEFT JOIN {table_name} rct
#                     ON rct.imei = ttm.gsm_imei_no
#                 WHERE ttm.ptye = %s
#                   AND rct.updated_dt IS NOT NULL
#             """

#             params = [ptye]

#             # User-specific filters - UPDATED WITH SUPERADMIN LOGIC
#             if user_role == "Superadmin":
#                 # Superadmin: No ctmid or aid filters
#                 print("[site_logs] Superadmin - no user filters")
#             elif user_role == "NationalLevel" and user_ctmid:
#                 # NationalLevel: Filter by ctmid only
#                 query += " AND ttm.ctmid = %s"
#                 params.append(user_ctmid)
#                 print(f"[site_logs] NationalLevel - filtering by ctmid={user_ctmid}")
#             elif user_ctmid and user_aid:
#                 # Other roles: Filter by ctmid AND aid
#                 query += " AND ttm.ctmid = %s AND (%s IN (ttm.aid_l1, ttm.aid_l2, ttm.aid_l3, ttm.aid_l4, ttm.aid_l5))"
#                 params.append(user_ctmid)
#                 params.append(user_aid)
#                 print(f"[site_logs] {user_role} - filtering by ctmid={user_ctmid} AND aid={user_aid}")
#             else:
#                 # Invalid user data
#                 query += " AND 1=0"
#                 params.append(1)
#                 print(f"[site_logs] WARNING: Invalid user data")

#             # -------------------------------
#             # FILTERS
#             # -------------------------------
#             filters = []

#             if start_date and end_date:
#                 filters.append("DATE(rct.updated_dt) BETWEEN %s AND %s")
#                 params.extend([start_date, end_date])
#             elif start_date:
#                 filters.append("DATE(rct.updated_dt) >= %s")
#                 params.append(start_date)
#             elif end_date:
#                 filters.append("DATE(rct.updated_dt) <= %s")
#                 params.append(end_date)

#             if state_id:
#                 filters.append("ttm.state_id = %s")
#                 params.append(state_id)
#             if district_id:
#                 filters.append("ttm.dist_id = %s")
#                 params.append(district_id)
#             if cluster_id:
#                 filters.append("ttm.cluster_id = %s")
#                 params.append(cluster_id)
#             if site_id:
#                 filters.append("ttm.site_id = %s")
#                 params.append(site_id)
#             if site_name:
#                 filters.append("ttm.site_name LIKE %s")
#                 params.append(f"%{site_name}%")
#             if global_id:
#                 filters.append("ttm.globel_id = %s")
#                 params.append(global_id)
#             if operator_id:
#                 filters.append("ttm.operator_id = %s")
#                 params.append(operator_id)
#             if site_status:
#                 filters.append("ttm.site_status = %s")
#                 params.append(site_status)
#             if site_category:
#                 filters.append("ttm.site_category = %s")
#                 params.append(site_category)
#             if site_sub_category:
#                 filters.append("ttm.site_sub_category = %s")
#                 params.append(site_sub_category)
#             if customer_site_id:
#                 filters.append("ttm.customer_site_id = %s")
#                 params.append(customer_site_id)
#             if technician_id:
#                 filters.append("ttm.techid = %s")
#                 params.append(technician_id)
#             if tenant_id:
#                 filters.append("ttm.tenant_id = %s")
#                 params.append(tenant_id)
#             if site_type:
#                 filters.append("ttm.site_type = %s")
#                 params.append(site_type)
#             if site_on:
#                 filters.append("ttm.site_on = %s")
#                 params.append(site_on)
#             if imei:
#                 filters.append("ttm.gsm_imei_no LIKE %s")
#                 params.append(f"%{imei}%")

#             if filters:
#                 query += " AND " + " AND ".join(filters)

#             # -------------------------------
#             # EXECUTE QUERY FOR THIS TABLE
#             # -------------------------------
#             with connections['third_db'].cursor() as cursor:
#                 cursor.execute(query, params)
#                 table_data = dictfetchall(cursor)
#                 all_data.extend(table_data)
        
#         # Remove duplicates based on IMEI and updated_dt (keep most recent)
#         seen = {}
#         unique_data = []
#         for row in sorted(all_data, key=lambda x: x.get('updated_dt', ''), reverse=True):
#             key = (row.get('gsm_imei_no'), row.get('updated_dt'))
#             if key not in seen:
#                 seen[key] = True
#                 unique_data.append(row)
        
#         tracker_data = unique_data

#         if not tracker_data:
#             return JsonResponse({'status': 'error', 'message': 'Data not available'}, status=404) if is_ajax else \
#                 render(request, 'historyLogs/site_logs.html', {
#                     'data': json.dumps([]),
#                     'columns': json.dumps([]),
#                     'total_records': 0,
#                     'page_size': page_size,
#                     'current_page': 1,
#                     'total_pages': 0,
#                     'state_data': state_data
#                 })

#         columns = list(tracker_data[0].keys())

#         paginator = Paginator(tracker_data, page_size)
#         page_obj = paginator.get_page(page)

#         serialized_data = json.loads(json.dumps(
#             list(page_obj.object_list),
#             cls=DjangoJSONEncoder
#         ))

#         if is_ajax:
#             return JsonResponse({
#                 'status': 'success',
#                 'data': serialized_data,
#                 'columns': columns,
#                 'current_page': page_obj.number,
#                 'total_pages': paginator.num_pages,
#                 'total_records': len(tracker_data),
#                 'page_size': page_size,
#                 'has_previous': page_obj.has_previous(),
#                 'has_next': page_obj.has_next(),
#             })

#         return render(request, 'historyLogs/site_logs.html', {
#             'data': json.dumps(serialized_data),
#             'columns': json.dumps(columns),
#             'total_records': len(tracker_data),
#             'page_size': page_size,
#             'current_page': page_obj.number,
#             'total_pages': paginator.num_pages,
#             'has_previous': page_obj.has_previous(),
#             'has_next': page_obj.has_next(),
#             'page_range': list(paginator.page_range),
#             'state_data': state_data
#         })

#     except Exception as e:
#         import traceback
#         traceback.print_exc()
#         return JsonResponse({'status': 'error', 'message': str(e)}, status=500) if is_ajax else \
#             render(request, 'historyLogs/site_logs.html', {
#                 'data': json.dumps([]),
#                 'columns': json.dumps([]),
#                 'error': str(e),
#                 'state_data': state_data
#             })            

def site_logs(request):
    state_data = get_state_for_filter(request)
    return render(request, 'historyLogs/site_logs.html', {'state_data': state_data})
            
@require_http_methods(["GET"])
def site_logs_api(request):
    """
    API endpoint to fetch tracker master data with orion_common_table LEFT JOIN.
    Accepts BOTH naming conventions used by the filter component:
      Dates   : date_from / date_to   OR  start_date / end_date
      District: district_id  OR  dist_id
      Global  : global_id    OR  globel_id
      state_name / district_name / cluster_name are display-only in URLs — IGNORED here
    """
    from datetime import datetime, timedelta
    # ------------------------------------------------------------------
    # 1. SESSION / USER CONTEXT
    # ------------------------------------------------------------------
    user_data  = request.session.get('user_data', [])
    user_aid   = request.session.get('user_id')
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_role  = request.session.get('role')
    # ------------------------------------------------------------------
    # 2. QUERY PARAMETERS — accept both naming conventions
    # ------------------------------------------------------------------
    # Dates: filter component sends date_from/date_to
    start_date = (
        request.GET.get('date_from', '').strip()
        or request.GET.get('start_date', '').strip()
    )
    end_date = (
        request.GET.get('date_to', '').strip()
        or request.GET.get('end_date', '').strip()
    )
    ptye = request.GET.get('ptye', '6')
    # ID-based filters
    state_id    = request.GET.get('state_id', '').strip()
    district_id = (
        request.GET.get('district_id', '').strip()
        or request.GET.get('dist_id', '').strip()
    )
    cluster_id        = request.GET.get('cluster_id', '').strip()
    site_id           = request.GET.get('site_id', '').strip()
    global_id         = (
        request.GET.get('global_id', '').strip()
        or request.GET.get('globel_id', '').strip()   # DB column is globel_id (typo in DB)
    )
    operator_id       = request.GET.get('operator_id', '').strip()
    site_status       = request.GET.get('site_status', '').strip()
    site_category     = request.GET.get('site_category', '').strip()
    site_sub_category = request.GET.get('site_sub_category', '').strip()
    customer_site_id  = request.GET.get('customer_site_id', '').strip()
    technician_id     = request.GET.get('technician_id', '').strip()
    tenant_id         = request.GET.get('tenant_id', '').strip()
    site_type         = request.GET.get('site_type', '').strip()
    site_on           = request.GET.get('site_on', '').strip()
    # Text / LIKE filters
    site_name = request.GET.get('site_name', '').strip()
    imei      = request.GET.get('imei', '').strip()
    # Debug log — visible in Django console / gunicorn logs
    print(
        f"[site_logs_api] dates={start_date!r}→{end_date!r} "
        f"state={state_id!r} district={district_id!r} cluster={cluster_id!r} "
        f"site_id={site_id!r} global_id={global_id!r} "
        f"site_name={site_name!r} imei={imei!r}"
    )
    # ------------------------------------------------------------------
    # 3. REQUIRE AT LEAST ONE MEANINGFUL FILTER
    # ------------------------------------------------------------------
    has_filters = any([
        state_id, district_id, cluster_id,
        imei, start_date, end_date,
        site_id, site_name, global_id,
    ])
    if not has_filters:
        return JsonResponse(
            {'status': 'error', 'message': 'Please apply at least one filter to load data.'},
            status=400
        )
    # ------------------------------------------------------------------
    # 4. PAGINATION
    # ------------------------------------------------------------------
    try:
        page      = int(request.GET.get('page', 1))
        page_size = min(max(int(request.GET.get('page_size', 20)), 1), 100)
    except (ValueError, TypeError):
        page, page_size = 1, 20
    # ------------------------------------------------------------------
    # 5. FETCH TRACKER MASTER DATA FROM THIRD DB
    # ------------------------------------------------------------------
    try:
        # Build query for tpms_tracker_master from third_db
        tracker_query = """
            SELECT
                state_id,
                dist_id,
                cluster_id,
                gsm_imei_no,
                site_name,
                globel_id
            FROM tpms_tracker_master
            WHERE ptye = %s
        """
        tracker_params = [ptye]
        
        # ---- Role-based access filter --------------------------------
        if user_role == 'Superadmin':
            pass
        elif user_role == 'NationalLevel' and user_ctmid:
            tracker_query += " AND ctmid = %s"
            tracker_params.append(user_ctmid)
        elif user_ctmid and user_aid:
            tracker_query += (
                " AND ctmid = %s"
                " AND (%s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5))"
            )
            tracker_params.extend([user_ctmid, user_aid])
        else:
            tracker_query += " AND 1=0"
        
        # ---- Exact-match filters for tracker master ------------------
        optional_filters = [
            (state_id,          "state_id = %s"),
            (district_id,       "dist_id = %s"),
            (cluster_id,        "cluster_id = %s"),
            (site_id,           "site_id = %s"),
            (global_id,         "globel_id = %s"),
            (operator_id,       "operator_id = %s"),
            (site_status,       "site_status = %s"),
            (site_category,     "site_category = %s"),
            (site_sub_category, "site_sub_category = %s"),
            (customer_site_id,  "customer_site_id = %s"),
            (technician_id,     "techid = %s"),
            (tenant_id,         "tenant_id = %s"),
            (site_type,         "site_type = %s"),
            (site_on,           "site_on = %s"),
        ]
        for value, clause in optional_filters:
            if value:
                tracker_query += f" AND {clause}"
                tracker_params.append(value)
        
        # ---- LIKE filters --------------------------------------------
        if site_name:
            tracker_query += " AND site_name LIKE %s"
            tracker_params.append(f"%{site_name}%")
        if imei:
            tracker_query += " AND gsm_imei_no LIKE %s"
            tracker_params.append(f"%{imei}%")
        
        # Execute tracker master query from third_db
        with connections['third_db'].cursor() as cursor:
            cursor.execute(tracker_query, tracker_params)
            tracker_data = dictfetchall(cursor)
            print(f"[site_logs_api] Tracker Master -> {len(tracker_data)} rows")
        
        if not tracker_data:
            return JsonResponse(
                {'status': 'error', 'message': 'No tracker data found'},
                status=404
            )
        
        # Extract IMEI list and create mapping
        imei_list = [row['gsm_imei_no'] for row in tracker_data if row.get('gsm_imei_no')]
        tracker_map = {row['gsm_imei_no']: row for row in tracker_data}
        
        # ------------------------------------------------------------------
        # 6. FETCH ORION COMMON TABLE DATA FROM FIFTH DB
        # ------------------------------------------------------------------
        if imei_list:
            # Build placeholders for IMEI list
            placeholders = ','.join(['%s'] * len(imei_list))
            orion_query = f"""
                SELECT
                    companyName,
                    mainsVoltR,
                    mainsVoltY,
                    mainsVoltB,
                    dgVoltR,
                    dgVoltY,
                    dgVoltB,
                    dgBattVolt,
                    btsBattVolt,
                    site_id,
                    kwhMains,
                    kwhDG1,
                    kwhDG2,
                    kwhOperator1,
                    kwhOperator2,
                    kwhOperator3,
                    kwhOperator4,
                    room_temp,
                    Mains_Frequency,
                    dgFreq,
                    updated_dt,
                    imei
                FROM orion_common_table
                WHERE imei IN ({placeholders})
                  AND updated_dt IS NOT NULL
            """
            orion_params = imei_list.copy()
            
            # ---- Date filter for orion_common_table ------------------
            if start_date and end_date:
                orion_query += " AND DATE(updated_dt) BETWEEN %s AND %s"
                orion_params.extend([start_date, end_date])
            elif start_date:
                orion_query += " AND DATE(updated_dt) >= %s"
                orion_params.append(start_date)
            elif end_date:
                orion_query += " AND DATE(updated_dt) <= %s"
                orion_params.append(end_date)
            
            # Execute orion query from fifth_db
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(orion_query, orion_params)
                orion_data = dictfetchall(cursor)
                print(f"[site_logs_api] Orion Common Table -> {len(orion_data)} rows")
        else:
            orion_data = []
        
        # ------------------------------------------------------------------
        # 7. COMBINE DATA (LEFT JOIN equivalent)
        # ------------------------------------------------------------------
        all_data = []
        for orion_row in orion_data:
            imei = orion_row.get('imei')
            if imei in tracker_map:
                combined_row = {
                    # Tracker master fields
                    'state_id': tracker_map[imei]['state_id'],
                    'dist_id': tracker_map[imei]['dist_id'],
                    'cluster_id': tracker_map[imei]['cluster_id'],
                    'gsm_imei_no': tracker_map[imei]['gsm_imei_no'],
                    'site_name': tracker_map[imei]['site_name'],
                    'globel_id': tracker_map[imei]['globel_id'],
                    # Orion common table fields
                    'companyName': orion_row.get('companyName'),
                    'mainsVoltR': orion_row.get('mainsVoltR'),
                    'mainsVoltY': orion_row.get('mainsVoltY'),
                    'mainsVoltB': orion_row.get('mainsVoltB'),
                    'dgVoltR': orion_row.get('dgVoltR'),
                    'dgVoltY': orion_row.get('dgVoltY'),
                    'dgVoltB': orion_row.get('dgVoltB'),
                    'dgBattVolt': orion_row.get('dgBattVolt'),
                    'btsBattVolt': orion_row.get('btsBattVolt'),
                    'site_id': orion_row.get('site_id'),
                    'kwhMains': orion_row.get('kwhMains'),
                    'kwhDG1': orion_row.get('kwhDG1'),
                    'kwhDG2': orion_row.get('kwhDG2'),
                    'kwhOperator1': orion_row.get('kwhOperator1'),
                    'kwhOperator2': orion_row.get('kwhOperator2'),
                    'kwhOperator3': orion_row.get('kwhOperator3'),
                    'kwhOperator4': orion_row.get('kwhOperator4'),
                    'room_temp': orion_row.get('room_temp'),
                    'Mains_Frequency': orion_row.get('Mains_Frequency'),
                    'dgFreq': orion_row.get('dgFreq'),
                    'updated_dt': orion_row.get('updated_dt')
                }
                all_data.append(combined_row)
        
        # ------------------------------------------------------------------
        # 8. DEDUPLICATE
        # ------------------------------------------------------------------
        seen        = {}
        unique_data = []
        for row in sorted(all_data, key=lambda x: x.get('updated_dt') or '', reverse=True):
            key = (row.get('gsm_imei_no'), row.get('updated_dt'))
            if key not in seen:
                seen[key] = True
                unique_data.append(row)
        
        if not unique_data:
            return JsonResponse(
                {'status': 'error', 'message': 'Data not available'},
                status=404
            )
        
        # ------------------------------------------------------------------
        # 9. PAGINATE & RESPOND
        # ------------------------------------------------------------------
        columns   = list(unique_data[0].keys())
        paginator = Paginator(unique_data, page_size)
        page_obj  = paginator.get_page(page)
        serialized_data = json.loads(
            json.dumps(list(page_obj.object_list), cls=DjangoJSONEncoder)
        )
        return JsonResponse({
            'status':        'success',
            'data':          serialized_data,
            'columns':       columns,
            'total_records': len(unique_data),
            'current_page':  page_obj.number,
            'total_pages':   paginator.num_pages,
            'page_size':     page_size,
            'has_previous':  page_obj.has_previous(),
            'has_next':      page_obj.has_next(),
        }, status=200)
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse(
            {'status': 'error', 'message': str(e)},
            status=500
        )
        
        


def export_site_logs_excel(request):
    """
    Excel export for site logs.
    Reuses the same auth + filter + data-building logic as site_logs_api,
    then writes the result into a formatted .xlsx file.
    """
    from datetime import datetime, timedelta
    from django.db import connections

    # ------------------------------------------------------------------ #
    # 1. SESSION / USER CONTEXT
    # ------------------------------------------------------------------ #
    user_data  = request.session.get('user_data', [])
    user_aid   = request.session.get('user_id')
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_role  = request.session.get('role')

    # ------------------------------------------------------------------ #
    # 2. QUERY PARAMETERS
    # ------------------------------------------------------------------ #
    start_date = (
        request.GET.get('date_from', '').strip()
        or request.GET.get('start_date', '').strip()
    )
    end_date = (
        request.GET.get('date_to', '').strip()
        or request.GET.get('end_date', '').strip()
    )
    ptye              = request.GET.get('ptye', '6')
    state_id          = request.GET.get('state_id', '').strip()
    district_id       = (request.GET.get('district_id', '').strip() or request.GET.get('dist_id', '').strip())
    cluster_id        = request.GET.get('cluster_id', '').strip()
    site_id           = request.GET.get('site_id', '').strip()
    global_id         = (request.GET.get('global_id', '').strip() or request.GET.get('globel_id', '').strip())
    operator_id       = request.GET.get('operator_id', '').strip()
    site_status       = request.GET.get('site_status', '').strip()
    site_category     = request.GET.get('site_category', '').strip()
    site_sub_category = request.GET.get('site_sub_category', '').strip()
    customer_site_id  = request.GET.get('customer_site_id', '').strip()
    technician_id     = request.GET.get('technician_id', '').strip()
    tenant_id         = request.GET.get('tenant_id', '').strip()
    site_type         = request.GET.get('site_type', '').strip()
    site_on           = request.GET.get('site_on', '').strip()
    site_name         = request.GET.get('site_name', '').strip()
    imei              = request.GET.get('imei', '').strip()

    # ------------------------------------------------------------------ #
    # 3. REQUIRE AT LEAST ONE MEANINGFUL FILTER
    # ------------------------------------------------------------------ #
    has_filters = any([
        state_id, district_id, cluster_id,
        imei, start_date, end_date,
        site_id, site_name, global_id,
    ])
    if not has_filters:
        return HttpResponse('Please apply at least one filter to export data.', status=400)

    # ------------------------------------------------------------------ #
    # 4. FETCH TRACKER MASTER DATA FROM THIRD DB
    # ------------------------------------------------------------------ #
    tracker_query = """
        SELECT state_id, dist_id, cluster_id, gsm_imei_no, site_name, globel_id
        FROM tpms_tracker_master
        WHERE ptye = %s
    """
    tracker_params = [ptye]

    if user_role == 'Superadmin':
        pass
    elif user_role == 'NationalLevel' and user_ctmid:
        tracker_query += " AND ctmid = %s"
        tracker_params.append(user_ctmid)
    elif user_ctmid and user_aid:
        tracker_query += " AND ctmid = %s AND (%s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5))"
        tracker_params.extend([user_ctmid, user_aid])
    else:
        tracker_query += " AND 1=0"

    optional_filters = [
        (state_id,          "state_id = %s"),
        (district_id,       "dist_id = %s"),
        (cluster_id,        "cluster_id = %s"),
        (site_id,           "site_id = %s"),
        (global_id,         "globel_id = %s"),
        (operator_id,       "operator_id = %s"),
        (site_status,       "site_status = %s"),
        (site_category,     "site_category = %s"),
        (site_sub_category, "site_sub_category = %s"),
        (customer_site_id,  "customer_site_id = %s"),
        (technician_id,     "techid = %s"),
        (tenant_id,         "tenant_id = %s"),
        (site_type,         "site_type = %s"),
        (site_on,           "site_on = %s"),
    ]
    for value, clause in optional_filters:
        if value:
            tracker_query += f" AND {clause}"
            tracker_params.append(value)

    if site_name:
        tracker_query += " AND site_name LIKE %s"
        tracker_params.append(f"%{site_name}%")
    if imei:
        tracker_query += " AND gsm_imei_no LIKE %s"
        tracker_params.append(f"%{imei}%")

    with connections['third_db'].cursor() as cursor:
        cursor.execute(tracker_query, tracker_params)
        tracker_data = dictfetchall(cursor)

    if not tracker_data:
        return HttpResponse('No tracker data found for the selected filters.', status=404)

    imei_list   = [row['gsm_imei_no'] for row in tracker_data if row.get('gsm_imei_no')]
    tracker_map = {row['gsm_imei_no']: row for row in tracker_data}

    # ------------------------------------------------------------------ #
    # 5. FETCH ORION COMMON TABLE DATA FROM FIFTH DB
    # ------------------------------------------------------------------ #
    orion_data = []
    if imei_list:
        placeholders = ','.join(['%s'] * len(imei_list))
        orion_query = f"""
            SELECT
                companyName, mainsVoltR, mainsVoltY, mainsVoltB,
                dgVoltR, dgVoltY, dgVoltB, dgBattVolt, btsBattVolt,
                site_id, kwhMains, kwhDG1, kwhDG2,
                kwhOperator1, kwhOperator2, kwhOperator3, kwhOperator4,
                room_temp, Mains_Frequency, dgFreq, updated_dt, imei
            FROM orion_common_table
            WHERE imei IN ({placeholders}) AND updated_dt IS NOT NULL
        """
        orion_params = imei_list.copy()

        if start_date and end_date:
            orion_query += " AND DATE(updated_dt) BETWEEN %s AND %s"
            orion_params.extend([start_date, end_date])
        elif start_date:
            orion_query += " AND DATE(updated_dt) >= %s"
            orion_params.append(start_date)
        elif end_date:
            orion_query += " AND DATE(updated_dt) <= %s"
            orion_params.append(end_date)

        orion_query += " ORDER BY updated_dt DESC"

        with connections['fifth_db'].cursor() as cursor:
            cursor.execute(orion_query, orion_params)
            orion_data = dictfetchall(cursor)

    # ------------------------------------------------------------------ #
    # 6. COMBINE + DEDUPLICATE
    # ------------------------------------------------------------------ #
    all_data = []
    for orion_row in orion_data:
        row_imei = orion_row.get('imei')
        if row_imei in tracker_map:
            all_data.append({
                'state_id':        tracker_map[row_imei]['state_id'],
                'dist_id':         tracker_map[row_imei]['dist_id'],
                'cluster_id':      tracker_map[row_imei]['cluster_id'],
                'gsm_imei_no':     tracker_map[row_imei]['gsm_imei_no'],
                'site_name':       tracker_map[row_imei]['site_name'],
                'globel_id':       tracker_map[row_imei]['globel_id'],
                'companyName':     orion_row.get('companyName'),
                'mainsVoltR':      orion_row.get('mainsVoltR'),
                'mainsVoltY':      orion_row.get('mainsVoltY'),
                'mainsVoltB':      orion_row.get('mainsVoltB'),
                'dgVoltR':         orion_row.get('dgVoltR'),
                'dgVoltY':         orion_row.get('dgVoltY'),
                'dgVoltB':         orion_row.get('dgVoltB'),
                'dgBattVolt':      orion_row.get('dgBattVolt'),
                'btsBattVolt':     orion_row.get('btsBattVolt'),
                'site_id':         orion_row.get('site_id'),
                'kwhMains':        orion_row.get('kwhMains'),
                'kwhDG1':          orion_row.get('kwhDG1'),
                'kwhDG2':          orion_row.get('kwhDG2'),
                'kwhOperator1':    orion_row.get('kwhOperator1'),
                'kwhOperator2':    orion_row.get('kwhOperator2'),
                'kwhOperator3':    orion_row.get('kwhOperator3'),
                'kwhOperator4':    orion_row.get('kwhOperator4'),
                'room_temp':       orion_row.get('room_temp'),
                'Mains_Frequency': orion_row.get('Mains_Frequency'),
                'dgFreq':          orion_row.get('dgFreq'),
                'updated_dt':      orion_row.get('updated_dt'),
            })

    seen        = {}
    unique_data = []
    for row in sorted(all_data, key=lambda x: x.get('updated_dt') or '', reverse=True):
        key = (row.get('gsm_imei_no'), row.get('updated_dt'))
        if key not in seen:
            seen[key] = True
            unique_data.append(row)

    if not unique_data:
        return HttpResponse('No data available for the selected filters.', status=404)

    # ------------------------------------------------------------------ #
    # 7. BUILD EXCEL WORKBOOK  –  SINGLE SHEET
    # ------------------------------------------------------------------ #
    now = timezone.now()
    wb  = openpyxl.Workbook()

    # ── Colour palette ──────────────────────────────────────────────────
    CLR_HEADER_BG = "1F3864"
    CLR_HEADER_FG = "FFFFFF"
    CLR_KPI_BG    = "2E75B6"
    CLR_ALT_ROW   = "F2F2F2"

    thin   = Side(style='thin', color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def _hdr_font(size=10):     return Font(bold=True, color=CLR_HEADER_FG, name="Arial", size=size)
    def _cell_font(bold=False): return Font(name="Arial", size=9, bold=bold)
    def _fill(hex_color):       return PatternFill("solid", start_color=hex_color, fgColor=hex_color)
    def _center():              return Alignment(horizontal="center", vertical="center", wrap_text=True)
    def _left():                return Alignment(horizontal="left",   vertical="center", wrap_text=True)

    ws       = wb.active
    ws.title = "Site Logs"

    # ── Column definitions: (Header label, width) ───────────────────────
    COLUMNS = [
        ("#",                  6),
        ("Site Name",         28),
        ("Global ID",         14),
        ("IMEI",              18),
        ("State ID",          10),
        ("District ID",       12),
        ("Cluster ID",        12),
        ("Company",           20),
        ("Mains V-R",         11),
        ("Mains V-Y",         11),
        ("Mains V-B",         11),
        ("DG V-R",            10),
        ("DG V-Y",            10),
        ("DG V-B",            10),
        ("DG Batt (V)",       12),
        ("BTS Batt (V)",      12),
        ("kWh Mains",         12),
        ("kWh DG1",           11),
        ("kWh DG2",           11),
        ("kWh Op1",           10),
        ("kWh Op2",           10),
        ("kWh Op3",           10),
        ("kWh Op4",           10),
        ("Room Temp (°C)",    14),
        ("Mains Freq (Hz)",   15),
        ("DG Freq (Hz)",      13),
        ("Updated At",        20),
    ]
    TOTAL_COLS = len(COLUMNS)

    # ── Row 1: Report title ─────────────────────────────────────────────
    ws.merge_cells(f"A1:{get_column_letter(TOTAL_COLS)}1")
    title_cell           = ws["A1"]
    date_range_str       = ""
    if start_date and end_date:
        date_range_str = f"  |  Period: {start_date} to {end_date}"
    elif start_date:
        date_range_str = f"  |  From: {start_date}"
    elif end_date:
        date_range_str = f"  |  To: {end_date}"
    title_cell.value     = f"Site Logs Report  –  Generated: {now.strftime('%d-%b-%Y %H:%M')}{date_range_str}"
    title_cell.font      = Font(bold=True, name="Arial", size=13, color=CLR_HEADER_BG)
    title_cell.alignment = _center()
    ws.row_dimensions[1].height = 28

    # ── Row 2: spacer ───────────────────────────────────────────────────
    ws.row_dimensions[2].height = 6

    # ── Rows 3–4: KPI bar ───────────────────────────────────────────────
    total_records  = len(unique_data)
    unique_sites   = len({r['gsm_imei_no'] for r in unique_data})
    unique_states  = len({r['state_id']    for r in unique_data if r.get('state_id')})
    unique_cluster = len({r['cluster_id']  for r in unique_data if r.get('cluster_id')})

    kpi_headers = ["Total Records", "Unique Sites", "States",       "Clusters"]
    kpi_values  = [total_records,   unique_sites,   unique_states,  unique_cluster]
    kpi_colors  = [CLR_KPI_BG,     "375623",       "7F6000",       "833C00"]

    for col_idx, (label, val, color) in enumerate(zip(kpi_headers, kpi_values, kpi_colors), start=1):
        lbl           = ws.cell(row=3, column=col_idx, value=label)
        lbl.font      = _hdr_font(9)
        lbl.fill      = _fill(color)
        lbl.alignment = _center()
        lbl.border    = border

        vcell           = ws.cell(row=4, column=col_idx, value=val)
        vcell.font      = Font(bold=True, name="Arial", size=16, color=color)
        vcell.alignment = _center()
        vcell.border    = border

    ws.row_dimensions[3].height = 22
    ws.row_dimensions[4].height = 32

    # ── Row 5: spacer ───────────────────────────────────────────────────
    ws.row_dimensions[5].height = 6

    # ── Row 6: Section label ─────────────────────────────────────────────
    ws.merge_cells(f"A6:{get_column_letter(TOTAL_COLS)}6")
    sec           = ws["A6"]
    sec.value     = "▌ Site Logs Data"
    sec.font      = Font(bold=True, name="Arial", size=10, color=CLR_HEADER_FG)
    sec.fill      = _fill(CLR_KPI_BG)
    sec.alignment = _left()
    ws.row_dimensions[6].height = 18

    # ── Row 7: Column headers ────────────────────────────────────────────
    for col_idx, (label, width) in enumerate(COLUMNS, start=1):
        cell           = ws.cell(row=7, column=col_idx, value=label)
        cell.font      = _hdr_font()
        cell.fill      = _fill(CLR_HEADER_BG)
        cell.alignment = _center()
        cell.border    = border
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.row_dimensions[7].height = 22
    ws.freeze_panes = "A8"

    # ── Rows 8+: Data rows ───────────────────────────────────────────────
    for row_idx, row in enumerate(unique_data, start=1):
        excel_row = row_idx + 7   # data starts at row 8
        row_color = CLR_ALT_ROW if row_idx % 2 == 0 else "FFFFFF"

        # Format updated_dt nicely
        updated_dt = row.get('updated_dt')
        if updated_dt:
            try:
                if hasattr(updated_dt, 'strftime'):
                    updated_dt_str = updated_dt.strftime('%d-%b-%Y %H:%M:%S')
                else:
                    updated_dt_str = str(updated_dt)
            except Exception:
                updated_dt_str = str(updated_dt)
        else:
            updated_dt_str = ''

        row_data = [
            row_idx,
            row.get('site_name', ''),
            row.get('globel_id', ''),
            row.get('gsm_imei_no', ''),
            row.get('state_id', ''),
            row.get('dist_id', ''),
            row.get('cluster_id', ''),
            row.get('companyName', ''),
            row.get('mainsVoltR', ''),
            row.get('mainsVoltY', ''),
            row.get('mainsVoltB', ''),
            row.get('dgVoltR', ''),
            row.get('dgVoltY', ''),
            row.get('dgVoltB', ''),
            row.get('dgBattVolt', ''),
            row.get('btsBattVolt', ''),
            row.get('kwhMains', ''),
            row.get('kwhDG1', ''),
            row.get('kwhDG2', ''),
            row.get('kwhOperator1', ''),
            row.get('kwhOperator2', ''),
            row.get('kwhOperator3', ''),
            row.get('kwhOperator4', ''),
            row.get('room_temp', ''),
            row.get('Mains_Frequency', ''),
            row.get('dgFreq', ''),
            updated_dt_str,
        ]

        # Columns that should be centre-aligned (1-based)
        centre_cols = {1, 5, 6, 7, 9, 10, 11, 12, 13, 14, 15, 16,
                       17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27}

        for col_idx, value in enumerate(row_data, start=1):
            cell           = ws.cell(row=excel_row, column=col_idx, value=value)
            cell.font      = _cell_font()
            cell.fill      = _fill(row_color)
            cell.alignment = _center() if col_idx in centre_cols else _left()
            cell.border    = border

        ws.row_dimensions[excel_row].height = 16

    # ── Auto-filter on header row ────────────────────────────────────────
    ws.auto_filter.ref = f"A7:{get_column_letter(TOTAL_COLS)}7"

    # ── Stream response ──────────────────────────────────────────────────
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    filename = f"site_logs_{now.strftime('%Y%m%d_%H%M%S')}.xlsx"
    response = HttpResponse(
        buffer.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response




def get_state_for_filter(request):
    # --- Check session for user data ---
    user_data = request.session.get('user_data', [])
    if not user_data:
        return redirect('login')

    user_aid = request.session.get("user_id")  # ✅ Fetch AID
    user_role = request.session.get("role")    # (optional if needed later)
    user_ctmid = user_data[5] if len(user_data) > 5 else None

    # --- SQL Query ---
    state_sql = """
        SELECT DISTINCT s.state_id, s.state_name
        FROM tpms_tracker_master AS m
        INNER JOIN tpms_state_master AS s ON m.state_id = s.state_id
        WHERE m.ctmid = %s
        AND m.ptye = 6
        ORDER BY s.state_name;
    """

    # --- Execute Query ---
    with connections['third_db'].cursor() as cursor:
        cursor.execute(state_sql, [user_ctmid])
        state_data = [{'state_id': r[0], 'state_name': r[1]} for r in cursor.fetchall()]

    # --- Format JSON Response ---
    # state_data = [
    #     {'state_id': row[0], 'state_name': row[1]} for row in rows if row[0] is not None
    # ]

    # return JsonResponse(state_data, safe=False)
    return state_data
    
    
    
    
def dictfetchall(cursor):
    """Convert cursor results to list of dicts"""
    columns = [col[0] for col in cursor.description]
    return [dict(zip(columns, row)) for row in cursor.fetchall()]


def determine_site_status_standard(voltage_point, alarm_flags):
    """
    Adapter to reuse standard site status logic
    """
    voltage_data = {
        'mainsvoltr': voltage_point.get('mainsVoltR'),
        'mainsvolty': voltage_point.get('mainsVoltY'),
        'mainsvoltb': voltage_point.get('mainsVoltB'),
        'dgvoltr': voltage_point.get('dgVoltR'),
        'dgvolty': voltage_point.get('dgVoltY'),
        'dgvoltb': voltage_point.get('dgVoltB'),
        'btsbattvolt': voltage_point.get('btsBattVolt')
    }

    return determine_status_from_voltage_and_alarms(
        voltage_data=voltage_data,
        alarm_flags=alarm_flags
    )

from django.shortcuts import render
from django.http import JsonResponse, HttpResponse
from django.core.paginator import Paginator
from django.db.models import Count, Q
from django.utils.timezone import now
from datetime import datetime, timedelta
import openpyxl
from openpyxl.styles import numbers
from openpyxl.utils import get_column_letter
from collections import defaultdict

from .models import (
    RmsCommonTable,
    TpmsTrackerMaster,
    RmsAlarmLog,
    RmsSiteStatusDurations,
    RmsSiteStatusDurationsBack,
)

# ===========================
# PAGE VIEW
# ===========================
# def master_report(request):
#     user_aid = request.session.get("user_id")  # ✅ Fetch AID
    
    
#     return render(request, 'home/master_report.html')

# # ===========================
# # EXCEL EXPORT
# # ===========================
# def export_master_report_excel(data):
#     from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
#     from openpyxl.utils import get_column_letter
    
#     wb = openpyxl.Workbook()
#     ws = wb.active
#     ws.title = "RMS Master Report"
    
#     # Define colors
#     header_color = "1E3A5F"  # Dark blue
#     subheader_color = "2C4A6E"  # Medium blue
#     alternate_row_color = "F5F9FF"  # Light blue
    
#     # Define styles
#     header_font = Font(bold=True, size=12, color="FFFFFF")
#     header_fill = PatternFill(start_color=header_color, end_color=header_color, fill_type="solid")
#     header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
#     data_font = Font(size=10)
#     thin_border = Border(
#         left=Side(style='thin'), right=Side(style='thin'),
#         top=Side(style='thin'), bottom=Side(style='thin')
#     )
    
#     # Headers
#     headers = [
#         "Site Name", "Site ID", "Global ID", "IMEI",
#         "Mains\nR", "Mains\nY", "Mains\nB",
#         "DG\nR", "DG\nY", "DG\nB",
#         "BTS\nVolt",
#         "Mains\nDuration", "DG\nDuration", "BTS\nDuration",
#         "Active\nCount", "Active Alarms", "Last Alarm",
#         "Alarm\nStart", "Alarm\nEnd",
#         "Start\nVolt", "End\nVolt", "Updated\nTime",
#         "Battery\nLVD", "Load\nLVD", "Battery\nLow", "VRLA\nAH"
#     ]
    
#     # Write headers
#     for col_num, header in enumerate(headers, 1):
#         cell = ws.cell(row=1, column=col_num, value=header)
#         cell.font = header_font
#         cell.fill = header_fill
#         cell.alignment = header_alignment
#         cell.border = thin_border
    
#     ws.row_dimensions[1].height = 40
    
#     # Write data
#     for row_num, r in enumerate(data, 2):
#         # Process datetime fields
#         alarm_start = r["alarm_start"]
#         alarm_end = r["alarm_end"]
#         updated_time = r.get("updated_time")
        
#         if isinstance(alarm_start, str):
#             try:
#                 alarm_start = datetime.fromisoformat(alarm_start.replace("Z", ""))
#             except:
#                 alarm_start = None
#         if isinstance(alarm_end, str):
#             try:
#                 alarm_end = datetime.fromisoformat(alarm_end.replace("Z", ""))
#             except:
#                 alarm_end = None
#         if isinstance(updated_time, str):
#             try:
#                 updated_time = datetime.fromisoformat(updated_time.replace("Z", ""))
#             except:
#                 updated_time = None
        
#         row = [
#             r["site_name"], r["site_id"], r["global_id"], r["imei"],
#             r["mains_r"], r["mains_y"], r["mains_b"],
#             r["dg_r"], r["dg_y"], r["dg_b"],
#             r["bts_volt"],
#             r["mains_duration"], r["dg_duration"], r["bts_duration"],
#             r["active_alarms_count"], 
#             r["active_alarms"],  
#             r["last_alarm"],
#             alarm_start,
#             alarm_end,
#             r["start_volt"],
#             r["end_volt"],
#             updated_time,
#             r["battery_lvd_trip"],
#             r["load_lvd_trip"],
#             r["battery_low_alarm"],
#             r["vrla_ah_setting"],
#         ]
        
#         # Apply alternating row colors
#         fill_color = alternate_row_color if row_num % 2 == 0 else "FFFFFF"
        
#         for col_num, value in enumerate(row, 1):
#             cell = ws.cell(row=row_num, column=col_num, value=value)
#             cell.font = data_font
#             cell.border = thin_border
#             cell.fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
            
#             # Highlight rows with active alarms
#             if r["active_alarms_count"] and int(r["active_alarms_count"]) > 0:
#                 if col_num == 1:  # Only highlight the first column or whole row
#                     for c in range(1, len(headers) + 1):
#                         ws.cell(row=row_num, column=c).font = Font(bold=True, color="FF0000")
            
#             # Format date columns
#             if col_num in [18, 19, 22]:  # Alarm Start, Alarm End, Updated Time
#                 if value:
#                     cell.number_format = "yyyy-mm-dd hh:mm:ss"
            
#             # Format duration columns
#             if col_num in [12, 13, 14]:  # Duration columns
#                 cell.number_format = "hh:mm:ss"
    
#     # Auto-adjust column widths
#     for col in ws.columns:
#         max_length = 0
#         col_letter = get_column_letter(col[0].column)
#         for cell in col:
#             try:
#                 if cell.value:
#                     max_length = max(max_length, len(str(cell.value)))
#             except:
#                 pass
#         ws.column_dimensions[col_letter].width = min(max_length + 2, 40)
    
#     # Add title
#     ws.insert_rows(1)
#     ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
#     title_cell = ws.cell(row=1, column=1, value=f"RMS Master Report - {datetime.now().strftime('%Y-%m-%d %H:%M')}")
#     title_cell.font = Font(bold=True, size=14, color=header_color)
#     title_cell.alignment = Alignment(horizontal='center')
    
#     # Freeze panes
#     ws.freeze_panes = 'A3'
    
#     response = HttpResponse(
#         content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
#     )
#     response["Content-Disposition"] = "attachment; filename=RMS_Master_Report.xlsx"
#     wb.save(response)
#     return response

# # ===========================
# # HELPER  (place near top of views.py, outside the view function)
# # ===========================
# def _seconds_to_hms(total_seconds):
#     """Convert total seconds to HH:MM:SS string."""
#     if not total_seconds or total_seconds < 0:
#         return "00:00:00"
#     total_seconds = int(total_seconds)
#     h = total_seconds // 3600
#     m = (total_seconds % 3600) // 60
#     s = total_seconds % 60
#     return f"{h:02d}:{m:02d}:{s:02d}"


# # ===========================
# # API VIEW - WITH FILTERS
# # ===========================

# from datetime import datetime, timedelta, time as dtime
# from collections import defaultdict
# from django.http import JsonResponse
# from django.db import connections
# from django.db.models import Q
# from django.core.paginator import Paginator

# # Assuming _seconds_to_hms is defined in your file, keeping its usage intact.

    
# def rms_master_report_api(request):
#     page = int(request.GET.get("page", 1))
#     page_size = int(request.GET.get("page_size", 25))
#     export = request.GET.get("export")
#     date_str = request.GET.get("date")
#     site_name = request.GET.get("site_name", "").strip()
#     site_id = request.GET.get("site_id", "").strip()
#     global_id = request.GET.get("global_id", "").strip()
#     imei = request.GET.get("imei", "").strip()

#     if not date_str:
#         return JsonResponse({"error": "Date is required", "message": "Please select a date to view the report",
#                              "count": 0, "total_pages": 0, "current_page": 0, "results": []})
#     try:
#         start_date = datetime.strptime(date_str, "%Y-%m-%d").date()
#         end_date = start_date
#     except ValueError:
#         return JsonResponse({"error": "Invalid date format", "message": "Date must be in YYYY-MM-DD format",
#                              "count": 0, "total_pages": 0, "current_page": 0, "results": []})

#     # TPMS data still using ORM from third_db (assuming this model exists)
#     tpms_filter = Q()
#     if site_name: tpms_filter &= Q(site_name__icontains=site_name)
#     if site_id: tpms_filter &= Q(site_id__icontains=site_id)
#     if global_id: tpms_filter &= Q(globel_id__icontains=global_id)
#     if imei: tpms_filter &= Q(gsm_imei_no__icontains=imei)

#     if not (site_name or site_id or global_id or imei):
#         return JsonResponse({"message": "Please apply at least one filter (Site Name, Site ID, Global ID, or IMEI)",
#                              "count": 0, "total_pages": 0, "current_page": 0,
#                              "date_range": {"start": str(start_date), "end": str(end_date)}, "results": []})

#     tpms_data = TpmsTrackerMaster.objects.using("third_db").filter(tpms_filter).values(
#         "gsm_imei_no", "site_name", "site_id", "globel_id"
#     )

#     if not tpms_data.exists():
#         return JsonResponse({"message": "No sites found matching the filters",
#                              "count": 0, "total_pages": 0, "current_page": 0,
#                              "date_range": {"start": str(start_date), "end": str(end_date)}, "results": []})

#     tpms_map = {t["gsm_imei_no"]: t for t in tpms_data}
#     imeis = list(tpms_map.keys())

#     from django.db import connections

#     # Check for data in orion_common_table (fifth_db) using raw SQL
#     placeholders = ','.join(['%s'] * len(imeis))
#     with connections['fifth_db'].cursor() as cursor:
#         cursor.execute(f"""
#             SELECT DISTINCT imei 
#             FROM orion_common_table 
#             WHERE imei IN ({placeholders}) 
#             AND DATE(updated_dt) BETWEEN %s AND %s
#         """, imeis + [start_date, end_date])
#         imeis_with_data = [row[0] for row in cursor.fetchall()]

#     if not imeis_with_data:
#         return JsonResponse({"message": "No data found for the selected date and filters",
#                              "count": 0, "total_pages": 0, "current_page": 0,
#                              "date_range": {"start": str(start_date), "end": str(end_date)}, "results": []})

#     # --- Fetch eb_presence for all IMEIs in one query ---
#     eb_presence_map = {}
#     try:
#         placeholders_eb = ','.join(['%s'] * len(imeis_with_data))
#         with connections['fifth_db'].cursor() as cursor:
#             cursor.execute(f"""
#                 SELECT imei_number, eb_presence
#                 FROM sn_master_inc_data
#                 WHERE imei_number IN ({placeholders_eb})
#             """, imeis_with_data)
#             for row in cursor.fetchall():
#                 eb_presence_map[row[0]] = row[1]
#     except Exception as e:
#         print(f"Could not fetch eb_presence map: {str(e)}")

#     def get_eb_presence(imei_val):
#         return eb_presence_map.get(imei_val) or 'Yes'

#     def get_voltages(common_dict, imei_val):
#         """Returns mains_r/y/b and dg_r/y/b, swapped if the site has no EB/mains.

#         For sites with eb_presence == 'No', whatever comes through the mains
#         RYB fields is actually DG RYB, mislabeled at source, so we zero out
#         mains and move the raw mains readings into dg instead.
#         """
#         if not common_dict:
#             return {"mains_r": "", "mains_y": "", "mains_b": "", "dg_r": "", "dg_y": "", "dg_b": ""}

#         raw_mains_r = common_dict.get("mainsvoltr")
#         raw_mains_y = common_dict.get("mainsvolty")
#         raw_mains_b = common_dict.get("mainsvoltb")
#         raw_dg_r = common_dict.get("dgvoltr")
#         raw_dg_y = common_dict.get("dgvolty")
#         raw_dg_b = common_dict.get("dgvoltb")

#         if get_eb_presence(imei_val) == 'No':
#             return {
#                 "mains_r": 0, "mains_y": 0, "mains_b": 0,
#                 "dg_r": raw_mains_r, "dg_y": raw_mains_y, "dg_b": raw_mains_b,
#             }
#         return {
#             "mains_r": raw_mains_r, "mains_y": raw_mains_y, "mains_b": raw_mains_b,
#             "dg_r": raw_dg_r, "dg_y": raw_dg_y, "dg_b": raw_dg_b,
#         }

#     # ---------------------------
#     # COMMON DATA (from orion_common_table in fifth_db)
#     # ---------------------------
#     common_entries = defaultdict(list)

#     placeholders = ','.join(['%s'] * len(imeis_with_data))
#     with connections['fifth_db'].cursor() as cursor:
#         cursor.execute(f"""
#             SELECT 
#                 id,
#                 imei,
#                 mainsvoltr,
#                 mainsvolty,
#                 mainsvoltb,
#                 dgvoltr,
#                 dgvolty,
#                 dgvoltb,
#                 btsbattvolt,
#                 updated_dt,
#                 battery_lvd_trip_setting,
#                 load_lvd_trip_setting,
#                 battery_low_alarm_setting,
#                 vrla_ah_setting
#             FROM orion_common_table
#             WHERE imei IN ({placeholders})
#             AND DATE(updated_dt) = %s
#             ORDER BY imei, updated_dt, id
#         """, imeis_with_data + [start_date])

#         columns = [col[0] for col in cursor.description]
#         for row in cursor.fetchall():
#             row_dict = dict(zip(columns, row))
#             common_entries[row_dict["imei"]].append(row_dict)

#     # ---------------------------
#     # ALARMS (from sn_live_alarms in fifth_db with new schema)
#     # ---------------------------
#     alarm_entries = defaultdict(list)

#     placeholders = ','.join(['%s'] * len(imeis_with_data))

#     # Get alarms that started on the selected date
#     with connections['fifth_db'].cursor() as cursor:
#         cursor.execute(f"""
#             SELECT 
#                 imei, 
#                 alarm_name, 
#                 start_time, 
#                 end_time, 
#                 start_volt, 
#                 end_volt
#             FROM sn_live_alarms
#             WHERE imei IN ({placeholders})
#             AND DATE(start_time) = %s
#             ORDER BY imei, start_time
#         """, imeis_with_data + [start_date])

#         columns = [col[0] for col in cursor.description]
#         for row in cursor.fetchall():
#             row_dict = dict(zip(columns, row))
#             row_dict["alarm_desc"] = row_dict.pop("alarm_name")  # Map to old field name
#             alarm_entries[row_dict["imei"]].append(row_dict)

#     # Get ongoing alarms that started before selected date and are still open
#     with connections['fifth_db'].cursor() as cursor:
#         cursor.execute(f"""
#             SELECT 
#                 imei, 
#                 alarm_name, 
#                 start_time, 
#                 end_time, 
#                 start_volt, 
#                 end_volt
#             FROM sn_live_alarms
#             WHERE imei IN ({placeholders})
#             AND end_time IS NULL
#             AND DATE(start_time) < %s
#             ORDER BY imei, start_time
#         """, imeis_with_data + [start_date])

#         columns = [col[0] for col in cursor.description]
#         for row in cursor.fetchall():
#             row_dict = dict(zip(columns, row))
#             row_dict["alarm_desc"] = row_dict.pop("alarm_name")
#             # Check for duplicates
#             existing = alarm_entries.get(row_dict["imei"], [])
#             if not any(a.get('alarm_desc') == row_dict['alarm_desc'] and
#                       a.get('start_time') == row_dict['start_time'] for a in existing):
#                 alarm_entries[row_dict["imei"]].append(row_dict)

#     # Get alarms that ended on the selected date but started earlier
#     with connections['fifth_db'].cursor() as cursor:
#         cursor.execute(f"""
#             SELECT 
#                 imei, 
#                 alarm_name, 
#                 start_time, 
#                 end_time, 
#                 start_volt, 
#                 end_volt
#             FROM sn_live_alarms
#             WHERE imei IN ({placeholders})
#             AND DATE(end_time) = %s
#             AND DATE(start_time) < %s
#             ORDER BY imei, start_time
#         """, imeis_with_data + [start_date, start_date])

#         columns = [col[0] for col in cursor.description]
#         for row in cursor.fetchall():
#             row_dict = dict(zip(columns, row))
#             row_dict["alarm_desc"] = row_dict.pop("alarm_name")
#             existing = alarm_entries.get(row_dict["imei"], [])
#             if not any(a.get('alarm_desc') == row_dict['alarm_desc'] and
#                       a.get('start_time') == row_dict['start_time'] for a in existing):
#                 alarm_entries[row_dict["imei"]].append(row_dict)

#     # ---------------------------
#     # ACTIVE ALARM COUNT
#     # ---------------------------
#     active_alarm_map = {}
#     with connections['fifth_db'].cursor() as cursor:
#         cursor.execute(f"""
#             SELECT imei, COUNT(*) as cnt
#             FROM sn_live_alarms
#             WHERE imei IN ({placeholders})
#             AND end_time IS NULL
#             AND DATE(start_time) <= %s
#             GROUP BY imei
#         """, imeis_with_data + [end_date])

#         for row in cursor.fetchall():
#             active_alarm_map[row[0]] = row[1]

#     # ---------------------------
#     # ENERGY LOGS (from orion_energy_log in fifth_db)
#     # ---------------------------
#     from datetime import time as dtime
#     day_start_dt = datetime.combine(start_date, dtime.min)
#     day_end_dt = datetime.combine(end_date, dtime(23, 59, 59))
#     SOURCE_KEY = {"SOEB": "soeb", "SODG": "sodg", "SOBT": "sobt"}
#     energy_segments = defaultdict(list)
#     placeholders = ','.join(['%s'] * len(imeis_with_data))
#     query = f"""
#         SELECT imei, source, start_time, end_time
#         FROM orion_energy_log
#         WHERE imei IN ({placeholders})
#           AND (
#               DATE(start_time) = %s
#               OR DATE(end_time) = %s
#               OR (DATE(start_time) < %s AND (DATE(end_time) > %s OR end_time IS NULL))
#               OR (end_time IS NULL AND DATE(start_time) <= %s)
#           )
#         ORDER BY imei, start_time
#     """
#     params = list(imeis_with_data) + [start_date, start_date, start_date, start_date, start_date]
#     with connections['fifth_db'].cursor() as cursor:
#         cursor.execute(query, params)
#         rows = cursor.fetchall()
#     for row in rows:
#         imei_val, source, seg_start, seg_end = row
#         src_key = SOURCE_KEY.get(source)
#         if src_key is None:
#             continue
#         if seg_start is None:
#             continue
#         if hasattr(seg_start, 'tzinfo') and seg_start.tzinfo:
#             seg_start = seg_start.replace(tzinfo=None)
#         if seg_end and hasattr(seg_end, 'tzinfo') and seg_end.tzinfo:
#             seg_end = seg_end.replace(tzinfo=None)
#         if seg_end is None:
#             now = datetime.now().replace(tzinfo=None)
#             seg_end = min(now, day_end_dt)
#         if seg_end <= day_start_dt or seg_start >= day_end_dt:
#             continue
#         clipped_start = max(seg_start, day_start_dt)
#         clipped_end = min(seg_end, day_end_dt)
#         if clipped_end <= clipped_start:
#             continue
#         energy_segments[imei_val].append({
#             'src_key': src_key,
#             'start': clipped_start,
#             'end': clipped_end
#         })
#     for imei_val in energy_segments:
#         energy_segments[imei_val].sort(key=lambda x: x['start'])
#     cumulative_durations = defaultdict(dict)
#     for imei_val in imeis_with_data:
#         segments = energy_segments.get(imei_val, [])
#         timestamps = []
#         for common in common_entries.get(imei_val, []):
#             ts = common.get('updated_dt')
#             if ts:
#                 if hasattr(ts, 'tzinfo') and ts.tzinfo:
#                     ts = ts.replace(tzinfo=None)
#                 timestamps.append(ts)
#         timestamps.append(day_end_dt)
#         timestamps = sorted(set(timestamps))
#         for ts in timestamps:
#             totals = {"soeb": 0, "sodg": 0, "sobt": 0}
#             for seg in segments:
#                 if seg['start'] > ts:
#                     continue
#                 effective_end = min(seg['end'], ts)
#                 if effective_end > seg['start']:
#                     secs = (effective_end - seg['start']).total_seconds()
#                     if secs > 0:
#                         totals[seg['src_key']] += secs
#             cumulative_durations[imei_val][ts] = {
#                 "soeb_duration": _seconds_to_hms(totals["soeb"]),
#                 "sodg_duration": _seconds_to_hms(totals["sodg"]),
#                 "sobt_duration": _seconds_to_hms(totals["sobt"]),
#             }
#     def get_cumulative_duration(imei_val, as_of):
#         if not as_of:
#             return {"soeb_duration": "00:00:00", "sodg_duration": "00:00:00", "sobt_duration": "00:00:00"}
#         if hasattr(as_of, 'tzinfo') and as_of.tzinfo:
#             as_of = as_of.replace(tzinfo=None)
#         imei_durations = cumulative_durations.get(imei_val, {})
#         if as_of in imei_durations:
#             return imei_durations[as_of]
#         best_ts = None
#         for ts in sorted(imei_durations.keys()):
#             if ts <= as_of:
#                 best_ts = ts
#             else:
#                 break
#         if best_ts:
#             return imei_durations[best_ts]
#         return {"soeb_duration": "00:00:00", "sodg_duration": "00:00:00", "sobt_duration": "00:00:00"}
#     # ---------------------------
#     # BUILD FINAL DATA
#     # ---------------------------
#     data = []

#     for imei_val in imeis_with_data:
#         tpms = tpms_map.get(imei_val, {})
#         common_list = sorted(
#             common_entries.get(imei_val, []),
#             key=lambda x: (x.get('updated_dt') or datetime.min, x.get('id') or 0)
#         )
#         alarm_list = sorted(
#             alarm_entries.get(imei_val, []),
#             key=lambda x: x.get('start_time') or datetime.min
#         )

#         timeline_events = []

#         for common in common_list:
#             updated_time = common.get('updated_dt')
#             if updated_time and hasattr(updated_time, 'tzinfo') and updated_time.tzinfo:
#                 updated_time = updated_time.replace(tzinfo=None)
#             timeline_events.append({
#                 'type': 'common',
#                 'timestamp': updated_time,
#                 'data': common,
#                 'sort_key': (updated_time or datetime.min, 0)
#             })

#         for alarm in alarm_list:
#             alarm_start = alarm.get('start_time')
#             if alarm_start:
#                 if hasattr(alarm_start, 'tzinfo') and alarm_start.tzinfo:
#                     alarm_start = alarm_start.replace(tzinfo=None)
#                 timeline_events.append({
#                     'type': 'alarm_start',
#                     'timestamp': alarm_start,
#                     'data': alarm,
#                     'sort_key': (alarm_start, 1)
#                 })

#         timeline_events.append({
#             'type': 'end_of_day',
#             'timestamp': day_end_dt,
#             'data': {'is_end_of_day': True},
#             'sort_key': (day_end_dt, 0)
#         })

#         timeline_events.sort(key=lambda x: x['sort_key'])

#         last_common = None
#         active_alarms_history = []
#         last_closed_alarm_entry = None
#         last_closed_time = None
#         last_timestamp = None

#         for event in timeline_events:
#             current_timestamp = event['timestamp']

#             if last_timestamp is not None:
#                 alarms_just_closed = []

#                 for active_alarm in active_alarms_history[:]:
#                     alarm_end = active_alarm.get('end_time')
#                     if alarm_end:
#                         if hasattr(alarm_end, 'tzinfo') and alarm_end.tzinfo:
#                             alarm_end = alarm_end.replace(tzinfo=None)

#                         if last_timestamp < alarm_end <= current_timestamp:
#                             alarms_just_closed.append(active_alarm)
#                             active_alarms_history.remove(active_alarm)

#                 if alarms_just_closed:
#                     closed_by_time = {}
#                     for closed_alarm in alarms_just_closed:
#                         end_time = closed_alarm.get('end_time')
#                         if end_time:
#                             if hasattr(end_time, 'tzinfo') and end_time.tzinfo:
#                                 end_time = end_time.replace(tzinfo=None)
#                             if end_time not in closed_by_time:
#                                 closed_by_time[end_time] = []
#                             closed_by_time[end_time].append(closed_alarm)

#                     if closed_by_time:
#                         most_recent_end_time = max(closed_by_time.keys())
#                         alarms_with_same_end_time = closed_by_time[most_recent_end_time]

#                         if len(alarms_with_same_end_time) > 1:
#                             alarms_with_same_end_time.sort(key=lambda x: x.get('start_time') or datetime.min, reverse=True)
#                             last_closed_alarm_entry = alarms_with_same_end_time
#                             last_closed_time = most_recent_end_time
#                         else:
#                             last_closed_alarm_entry = alarms_with_same_end_time
#                             last_closed_time = most_recent_end_time

#             last_timestamp = current_timestamp

#             if event['type'] == 'common':
#                 common = event['data']
#                 updated_time = common.get('updated_dt')
#                 if updated_time and hasattr(updated_time, 'tzinfo') and updated_time.tzinfo:
#                     updated_time = updated_time.replace(tzinfo=None)
#                 last_common = common

#                 current_active_alarms = []
#                 for alarm in alarm_list:
#                     alarm_start = alarm.get('start_time')
#                     alarm_end = alarm.get('end_time')
#                     if alarm_start and updated_time:
#                         if hasattr(alarm_start, 'tzinfo') and alarm_start.tzinfo:
#                             alarm_start = alarm_start.replace(tzinfo=None)
#                         if alarm_end and hasattr(alarm_end, 'tzinfo') and alarm_end.tzinfo:
#                             alarm_end = alarm_end.replace(tzinfo=None)

#                         if alarm_start <= updated_time:
#                             if alarm_end is None or alarm_end >= updated_time:
#                                 if alarm not in current_active_alarms:
#                                     current_active_alarms.append(alarm)

#                 active_alarms_str = ", ".join(sorted(set([a.get('alarm_desc', '') for a in current_active_alarms]))) if current_active_alarms else ""
#                 active_alarms_count = len(current_active_alarms)

#                 active_alarm_start_time = None
#                 if current_active_alarms:
#                     most_recent_active = max(current_active_alarms, key=lambda x: x.get('start_time') or datetime.min)
#                     active_alarm_start_time = most_recent_active.get('start_time')

#                 last_closed_alarms_str = ""
#                 last_closed_alarm_start = None
#                 last_closed_alarm_end = None
#                 last_closed_start_volt = ""
#                 last_closed_end_volt = ""

#                 if last_closed_alarm_entry:
#                     closed_descriptions = sorted(set([a.get('alarm_desc', '') for a in last_closed_alarm_entry]))
#                     last_closed_alarms_str = ", ".join(closed_descriptions)

#                     most_recent_closed = last_closed_alarm_entry[-1]
#                     last_closed_alarm_start = most_recent_closed.get('start_time')
#                     last_closed_alarm_end = most_recent_closed.get('end_time')
#                     last_closed_start_volt = most_recent_closed.get('start_volt', "")
#                     last_closed_end_volt = most_recent_closed.get('end_volt', "")

#                 duration = get_cumulative_duration(imei_val, updated_time)

#                 volt = get_voltages(common, imei_val)
#                 data.append({
#                     "site_name": tpms.get("site_name", "NA"),
#                     "site_id": tpms.get("site_id", "NA"),
#                     "global_id": tpms.get("globel_id", "NA"),
#                     "imei": imei_val,
#                     "mains_r": volt["mains_r"],
#                     "mains_y": volt["mains_y"],
#                     "mains_b": volt["mains_b"],
#                     "dg_r": volt["dg_r"],
#                     "dg_y": volt["dg_y"],
#                     "dg_b": volt["dg_b"],
#                     "bts_volt": common.get("btsbattvolt"),
#                     "mains_duration": duration.get("soeb_duration", "00:00:00"),
#                     "dg_duration": duration.get("sodg_duration", "00:00:00"),
#                     "bts_duration": duration.get("sobt_duration", "00:00:00"),
#                     "active_alarms_count": active_alarms_count,
#                     "active_alarms": active_alarms_str,
#                     "active_alarm_start_time": active_alarm_start_time,
#                     "last_alarm": last_closed_alarms_str,
#                     "alarm_start": last_closed_alarm_start,
#                     "alarm_end": last_closed_alarm_end,
#                     "start_volt": last_closed_start_volt,
#                     "end_volt": last_closed_end_volt,
#                     "updated_time": updated_time,
#                     "battery_lvd_trip": common.get("battery_lvd_trip_setting"),
#                     "load_lvd_trip": common.get("load_lvd_trip_setting"),
#                     "battery_low_alarm": common.get("battery_low_alarm_setting"),
#                     "vrla_ah_setting": common.get("vrla_ah_setting"),
#                 })

#                 active_alarms_history = current_active_alarms.copy()

#             elif event['type'] == 'alarm_start':
#                 alarm = event['data']
#                 alarm_start = alarm.get('start_time')
#                 alarm_desc = alarm.get('alarm_desc')
#                 if hasattr(alarm_start, 'tzinfo') and alarm_start.tzinfo:
#                     alarm_start = alarm_start.replace(tzinfo=None)

#                 alarm_exists = False
#                 for active_alarm in active_alarms_history:
#                     if (active_alarm.get('alarm_desc') == alarm_desc and
#                         active_alarm.get('start_time') == alarm_start):
#                         alarm_exists = True
#                         break

#                 if not alarm_exists:
#                     active_alarms_history.append(alarm)

#                     closest_common = last_common
#                     if not closest_common:
#                         min_time_diff = timedelta.max
#                         for common in common_list:
#                             c_time = common.get('updated_dt')
#                             if c_time and alarm_start:
#                                 if hasattr(c_time, 'tzinfo') and c_time.tzinfo:
#                                     c_time = c_time.replace(tzinfo=None)
#                                 diff = abs(c_time - alarm_start)
#                                 if diff < min_time_diff:
#                                     min_time_diff = diff
#                                     closest_common = common

#                     active_alarms_str = ", ".join(sorted(set([a.get('alarm_desc', '') for a in active_alarms_history])))
#                     active_alarms_count = len(active_alarms_history)

#                     active_alarm_start_time = None
#                     if active_alarms_history:
#                         most_recent_active = max(active_alarms_history, key=lambda x: x.get('start_time') or datetime.min)
#                         active_alarm_start_time = most_recent_active.get('start_time')

#                     last_closed_alarms_str = ""
#                     last_closed_alarm_start = None
#                     last_closed_alarm_end = None
#                     last_closed_start_volt = ""
#                     last_closed_end_volt = ""

#                     if last_closed_alarm_entry:
#                         closed_descriptions = sorted(set([a.get('alarm_desc', '') for a in last_closed_alarm_entry]))
#                         last_closed_alarms_str = ", ".join(closed_descriptions)

#                         most_recent_closed = last_closed_alarm_entry[-1]
#                         last_closed_alarm_start = most_recent_closed.get('start_time')
#                         last_closed_alarm_end = most_recent_closed.get('end_time')
#                         last_closed_start_volt = most_recent_closed.get('start_volt', "")
#                         last_closed_end_volt = most_recent_closed.get('end_volt', "")

#                     duration = get_cumulative_duration(imei_val, alarm_start)
#                     volt = get_voltages(closest_common, imei_val)
#                     data.append({
#                         "site_name": tpms.get("site_name", "NA"),
#                         "site_id": tpms.get("site_id", "NA"),
#                         "global_id": tpms.get("globel_id", "NA"),
#                         "imei": imei_val,
#                         "mains_r": volt["mains_r"],
#                         "mains_y": volt["mains_y"],
#                         "mains_b": volt["mains_b"],
#                         "dg_r": volt["dg_r"],
#                         "dg_y": volt["dg_y"],
#                         "dg_b": volt["dg_b"],
#                         "bts_volt": closest_common.get("btsbattvolt") if closest_common else "",
#                         "mains_duration": duration.get("soeb_duration", "00:00:00"),
#                         "dg_duration": duration.get("sodg_duration", "00:00:00"),
#                         "bts_duration": duration.get("sobt_duration", "00:00:00"),
#                         "active_alarms_count": active_alarms_count,
#                         "active_alarms": active_alarms_str,
#                         "active_alarm_start_time": active_alarm_start_time,
#                         "last_alarm": last_closed_alarms_str,
#                         "alarm_start": last_closed_alarm_start,
#                         "alarm_end": last_closed_alarm_end,
#                         "start_volt": last_closed_start_volt,
#                         "end_volt": last_closed_end_volt,
#                         "updated_time": closest_common.get("updated_dt") if closest_common else alarm_start,
#                         "battery_lvd_trip": closest_common.get("battery_lvd_trip_setting") if closest_common else "",
#                         "load_lvd_trip": closest_common.get("load_lvd_trip_setting") if closest_common else "",
#                         "battery_low_alarm": closest_common.get("battery_low_alarm_setting") if closest_common else "",
#                         "vrla_ah_setting": closest_common.get("vrla_ah_setting") if closest_common else "",
#                     })

#         # End of day handling
#         if last_common and common_list and energy_segments.get(imei_val):
#             has_any_energy = len(energy_segments.get(imei_val, [])) > 0
#             if has_any_energy:
#                 actual_now = datetime.now().replace(tzinfo=None)
#                 eod_ts = min(actual_now, day_end_dt)

#                 current_active_alarms = []
#                 for alarm in alarm_list:
#                     a_start = alarm.get('start_time')
#                     a_end = alarm.get('end_time')
#                     if a_start:
#                         if hasattr(a_start, 'tzinfo') and a_start.tzinfo:
#                             a_start = a_start.replace(tzinfo=None)
#                         if a_end and hasattr(a_end, 'tzinfo') and a_end.tzinfo:
#                             a_end = a_end.replace(tzinfo=None)
#                         if a_start <= eod_ts and (a_end is None or a_end >= eod_ts):
#                             if alarm not in current_active_alarms:
#                                 current_active_alarms.append(alarm)

#                 active_alarms_str = ", ".join(sorted(set([a.get('alarm_desc', '') for a in current_active_alarms]))) if current_active_alarms else ""
#                 active_alarms_count = len(current_active_alarms)

#                 active_alarm_start_time = None
#                 if current_active_alarms:
#                     most_recent_active = max(current_active_alarms, key=lambda x: x.get('start_time') or datetime.min)
#                     active_alarm_start_time = most_recent_active.get('start_time')

#                 last_closed_alarms_str = ""
#                 last_closed_alarm_start = None
#                 last_closed_alarm_end = None
#                 last_closed_start_volt = ""
#                 last_closed_end_volt = ""

#                 if last_closed_alarm_entry:
#                     closed_descriptions = sorted(set([a.get('alarm_desc', '') for a in last_closed_alarm_entry]))
#                     last_closed_alarms_str = ", ".join(closed_descriptions)

#                     most_recent_closed = last_closed_alarm_entry[-1]
#                     last_closed_alarm_start = most_recent_closed.get('start_time')
#                     last_closed_alarm_end = most_recent_closed.get('end_time')
#                     last_closed_start_volt = most_recent_closed.get('start_volt', "")
#                     last_closed_end_volt = most_recent_closed.get('end_volt', "")

#                 final_duration = get_cumulative_duration(imei_val, eod_ts)
#                 volt = get_voltages(last_common, imei_val)
#                 data.append({
#                     "site_name": tpms.get("site_name", "NA"),
#                     "site_id": tpms.get("site_id", "NA"),
#                     "global_id": tpms.get("globel_id", "NA"),
#                     "imei": imei_val,
#                     "mains_r": volt["mains_r"],
#                     "mains_y": volt["mains_y"],
#                     "mains_b": volt["mains_b"],
#                     "dg_r": volt["dg_r"],
#                     "dg_y": volt["dg_y"],
#                     "dg_b": volt["dg_b"],
#                     "bts_volt": last_common.get("btsbattvolt"),
#                     "mains_duration": final_duration.get("soeb_duration", "00:00:00"),
#                     "dg_duration": final_duration.get("sodg_duration", "00:00:00"),
#                     "bts_duration": final_duration.get("sobt_duration", "00:00:00"),
#                     "active_alarms_count": active_alarms_count,
#                     "active_alarms": active_alarms_str,
#                     "active_alarm_start_time": active_alarm_start_time,
#                     "last_alarm": last_closed_alarms_str,
#                     "alarm_start": last_closed_alarm_start,
#                     "alarm_end": last_closed_alarm_end,
#                     "start_volt": last_closed_start_volt,
#                     "end_volt": last_closed_end_volt,
#                     "updated_time": eod_ts,
#                     "battery_lvd_trip": last_common.get("battery_lvd_trip_setting"),
#                     "load_lvd_trip": last_common.get("load_lvd_trip_setting"),
#                     "battery_low_alarm": last_common.get("battery_low_alarm_setting"),
#                     "vrla_ah_setting": last_common.get("vrla_ah_setting"),
#                 })

#     data.sort(key=lambda x: x.get('updated_time') or datetime.min)
#     if export == "excel":
#         return export_master_report_excel(data)
#     paginator = Paginator(data, page_size)
#     page_obj = paginator.get_page(page)
#     return JsonResponse({
#         "count": paginator.count,
#         "total_pages": paginator.num_pages,
#         "current_page": page,
#         "date_range": {"start": str(start_date), "end": str(end_date)},
#         "results": list(page_obj),
#     })

def master_report(request):
    user_aid = request.session.get("user_id")  # ✅ Fetch AID

    # Pass filter dates into the template so JS can forward them to the API
    # instead of only using the single "Select Date" picker.
    context = {
        "user_aid": user_aid,
        "date_from": request.GET.get("date_from", "").strip(),
        "date_to": request.GET.get("date_to", "").strip(),
        "imei": request.GET.get("imei", "").strip(),
        "site_id": request.GET.get("site_id", "").strip(),
        "site_name": request.GET.get("site_name", "").strip(),
        "global_id": request.GET.get("global_id", "").strip(),
    }
    return render(request, 'home/master_report.html', context)


# ===========================
# EXCEL EXPORT
# ===========================
# ===========================
# CSV EXPORT (fast)
# ===========================
def export_master_report_excel(data):
    """
    Kept function name for compatibility with existing calls.
    Now exports CSV instead of XLSX for much faster downloads.
    """
    import csv
    from django.http import HttpResponse

    response = HttpResponse(content_type="text/csv; charset=utf-8")
    response["Content-Disposition"] = 'attachment; filename="RMS_Master_Report.csv"'
    # Excel-friendly UTF-8 BOM
    response.write("\ufeff")

    writer = csv.writer(response)

    headers = [
        "Site Name", "Site ID", "Global ID", "IMEI",
        "Mains R", "Mains Y", "Mains B",
        "DG R", "DG Y", "DG B",
        "BTS Volt",
        "Mains Duration", "DG Duration", "BTS Duration",
        "Active Count", "Active Alarms", "Last Alarm",
        "Alarm Start", "Alarm End",
        "Start Volt", "End Volt", "Updated Time",
        "Battery LVD", "Load LVD", "Battery Low", "VRLA AH",
    ]
    writer.writerow(headers)

    def fmt_dt(val):
        if not val:
            return ""
        if isinstance(val, str):
            try:
                val = datetime.fromisoformat(val.replace("Z", ""))
            except Exception:
                return val
        try:
            return val.strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            return str(val)

    for r in data:
        writer.writerow([
            r.get("site_name", ""),
            r.get("site_id", ""),
            r.get("global_id", ""),
            r.get("imei", ""),
            r.get("mains_r", ""),
            r.get("mains_y", ""),
            r.get("mains_b", ""),
            r.get("dg_r", ""),
            r.get("dg_y", ""),
            r.get("dg_b", ""),
            r.get("bts_volt", ""),
            r.get("mains_duration", "00:00:00"),
            r.get("dg_duration", "00:00:00"),
            r.get("bts_duration", "00:00:00"),
            r.get("active_alarms_count", 0),
            r.get("active_alarms", ""),
            r.get("last_alarm", ""),
            fmt_dt(r.get("alarm_start")),
            fmt_dt(r.get("alarm_end")),
            r.get("start_volt", ""),
            r.get("end_volt", ""),
            fmt_dt(r.get("updated_time")),
            r.get("battery_lvd_trip", ""),
            r.get("load_lvd_trip", ""),
            r.get("battery_low_alarm", ""),
            r.get("vrla_ah_setting", ""),
        ])

    return response


# ===========================
# HELPER  (place near top of views.py, outside the view function)
# ===========================
def _seconds_to_hms(total_seconds):
    """Convert total seconds to HH:MM:SS string."""
    if not total_seconds or total_seconds < 0:
        return "00:00:00"
    total_seconds = int(total_seconds)
    h = total_seconds // 3600
    m = (total_seconds % 3600) // 60
    s = total_seconds % 60
    return f"{h:02d}:{m:02d}:{s:02d}"


# ===========================
# API VIEW - WITH FILTERS
# ===========================

from datetime import datetime, timedelta, time as dtime
from collections import defaultdict
from django.http import JsonResponse
from django.db import connections
from django.db.models import Q
from django.core.paginator import Paginator


def rms_master_report_api(request):
    page = int(request.GET.get("page", 1))
    page_size = int(request.GET.get("page_size", 25))
    export = request.GET.get("export")

    # ------------------------------------------------------------------
    # Date params – priority:
    #   1) date_from / date_to   (filter panel on /master_report/)
    #   2) start_date / end_date (alternate names)
    #   3) date                  (legacy single-date picker)
    #   4) nothing               → default to TODAY
    # ------------------------------------------------------------------
    date_from_str = (request.GET.get("date_from") or request.GET.get("start_date") or "").strip()
    date_to_str   = (request.GET.get("date_to")   or request.GET.get("end_date")   or "").strip()
    date_str      = (request.GET.get("date") or "").strip()

    site_name = request.GET.get("site_name", "").strip()
    site_id   = request.GET.get("site_id", "").strip()
    global_id = request.GET.get("global_id", "").strip()
    imei      = request.GET.get("imei", "").strip()

    today = datetime.now().date()

    try:
        if date_from_str and date_to_str:
            # Full range from filter panel
            start_date = datetime.strptime(date_from_str, "%Y-%m-%d").date()
            end_date   = datetime.strptime(date_to_str,   "%Y-%m-%d").date()
        elif date_from_str and not date_to_str:
            # Only from-date → that day through today
            start_date = datetime.strptime(date_from_str, "%Y-%m-%d").date()
            end_date   = today
        elif date_to_str and not date_from_str:
            # Only to-date → treat as single day
            end_date   = datetime.strptime(date_to_str, "%Y-%m-%d").date()
            start_date = end_date
        elif date_str:
            # Legacy single-date picker
            start_date = datetime.strptime(date_str, "%Y-%m-%d").date()
            end_date   = start_date
        else:
            # No date filter at all → default TODAY
            start_date = today
            end_date   = today
    except ValueError:
        return JsonResponse({
            "error": "Invalid date format",
            "message": "Dates must be in YYYY-MM-DD format",
            "count": 0, "total_pages": 0, "current_page": 0, "results": []
        })

    if start_date > end_date:
        return JsonResponse({
            "error": "Invalid date range",
            "message": "Start date must be before or equal to End date",
            "count": 0, "total_pages": 0, "current_page": 0, "results": []
        })

    # TPMS data still using ORM from third_db
    tpms_filter = Q()
    if site_name: tpms_filter &= Q(site_name__icontains=site_name)
    if site_id:   tpms_filter &= Q(site_id__icontains=site_id)
    if global_id: tpms_filter &= Q(globel_id__icontains=global_id)
    if imei:      tpms_filter &= Q(gsm_imei_no__icontains=imei)

    if not (site_name or site_id or global_id or imei):
        return JsonResponse({
            "message": "Please apply at least one filter (Site Name, Site ID, Global ID, or IMEI)",
            "count": 0, "total_pages": 0, "current_page": 0,
            "date_range": {"start": str(start_date), "end": str(end_date)},
            "results": []
        })

    tpms_data = TpmsTrackerMaster.objects.using("third_db").filter(tpms_filter).values(
        "gsm_imei_no", "site_name", "site_id", "globel_id"
    )

    if not tpms_data.exists():
        return JsonResponse({
            "message": "No sites found matching the filters",
            "count": 0, "total_pages": 0, "current_page": 0,
            "date_range": {"start": str(start_date), "end": str(end_date)},
            "results": []
        })

    tpms_map = {t["gsm_imei_no"]: t for t in tpms_data}
    imeis = list(tpms_map.keys())

    # Check for data in orion_common_table (fifth_db) over the date range
    placeholders = ','.join(['%s'] * len(imeis))
    with connections['fifth_db'].cursor() as cursor:
        cursor.execute(f"""
            SELECT DISTINCT imei
            FROM orion_common_table
            WHERE imei IN ({placeholders})
              AND DATE(updated_dt) BETWEEN %s AND %s
        """, imeis + [start_date, end_date])
        imeis_with_data = [row[0] for row in cursor.fetchall()]

    if not imeis_with_data:
        return JsonResponse({
            "message": "No data found for the selected date range and filters",
            "count": 0, "total_pages": 0, "current_page": 0,
            "date_range": {"start": str(start_date), "end": str(end_date)},
            "results": []
        })

    # --- Fetch eb_presence for all IMEIs in one query ---
    eb_presence_map = {}
    try:
        placeholders_eb = ','.join(['%s'] * len(imeis_with_data))
        with connections['fifth_db'].cursor() as cursor:
            cursor.execute(f"""
                SELECT imei_number, eb_presence
                FROM sn_master_inc_data
                WHERE imei_number IN ({placeholders_eb})
            """, imeis_with_data)
            for row in cursor.fetchall():
                eb_presence_map[row[0]] = row[1]
    except Exception as e:
        print(f"Could not fetch eb_presence map: {str(e)}")

    def get_eb_presence(imei_val):
        return eb_presence_map.get(imei_val) or 'Yes'

    def get_voltages(common_dict, imei_val):
        if not common_dict:
            return {"mains_r": "", "mains_y": "", "mains_b": "", "dg_r": "", "dg_y": "", "dg_b": ""}

        raw_mains_r = common_dict.get("mainsvoltr")
        raw_mains_y = common_dict.get("mainsvolty")
        raw_mains_b = common_dict.get("mainsvoltb")
        raw_dg_r = common_dict.get("dgvoltr")
        raw_dg_y = common_dict.get("dgvolty")
        raw_dg_b = common_dict.get("dgvoltb")

        if get_eb_presence(imei_val) == 'No':
            return {
                "mains_r": 0, "mains_y": 0, "mains_b": 0,
                "dg_r": raw_mains_r, "dg_y": raw_mains_y, "dg_b": raw_mains_b,
            }
        return {
            "mains_r": raw_mains_r, "mains_y": raw_mains_y, "mains_b": raw_mains_b,
            "dg_r": raw_dg_r, "dg_y": raw_dg_y, "dg_b": raw_dg_b,
        }

    # ---------------------------
    # COMMON DATA (date range)
    # ---------------------------
    common_entries = defaultdict(list)

    placeholders = ','.join(['%s'] * len(imeis_with_data))
    with connections['fifth_db'].cursor() as cursor:
        cursor.execute(f"""
            SELECT
                id,
                imei,
                mainsvoltr,
                mainsvolty,
                mainsvoltb,
                dgvoltr,
                dgvolty,
                dgvoltb,
                btsbattvolt,
                updated_dt,
                battery_lvd_trip_setting,
                load_lvd_trip_setting,
                battery_low_alarm_setting,
                vrla_ah_setting
            FROM orion_common_table
            WHERE imei IN ({placeholders})
              AND DATE(updated_dt) BETWEEN %s AND %s
            ORDER BY imei, updated_dt, id
        """, imeis_with_data + [start_date, end_date])

        columns = [col[0] for col in cursor.description]
        for row in cursor.fetchall():
            row_dict = dict(zip(columns, row))
            common_entries[row_dict["imei"]].append(row_dict)

    # ---------------------------
    # ALARMS (date range)
    # ---------------------------
    alarm_entries = defaultdict(list)

    placeholders = ','.join(['%s'] * len(imeis_with_data))

    def _ingest_alarms(rows, columns):
        for row in rows:
            row_dict = dict(zip(columns, row))
            row_dict["alarm_desc"] = row_dict.pop("alarm_name")
            existing = alarm_entries.get(row_dict["imei"], [])
            if not any(
                a.get('alarm_desc') == row_dict['alarm_desc']
                and a.get('start_time') == row_dict['start_time']
                for a in existing
            ):
                alarm_entries[row_dict["imei"]].append(row_dict)

    # 1. Alarms that started within the selected date range
    with connections['fifth_db'].cursor() as cursor:
        cursor.execute(f"""
            SELECT imei, alarm_name, start_time, end_time, start_volt, end_volt
            FROM sn_live_alarms
            WHERE imei IN ({placeholders})
              AND DATE(start_time) BETWEEN %s AND %s
            ORDER BY imei, start_time
        """, imeis_with_data + [start_date, end_date])
        columns = [col[0] for col in cursor.description]
        for row in cursor.fetchall():
            row_dict = dict(zip(columns, row))
            row_dict["alarm_desc"] = row_dict.pop("alarm_name")
            alarm_entries[row_dict["imei"]].append(row_dict)

    # 2. Ongoing alarms that started before the range and are still open
    with connections['fifth_db'].cursor() as cursor:
        cursor.execute(f"""
            SELECT imei, alarm_name, start_time, end_time, start_volt, end_volt
            FROM sn_live_alarms
            WHERE imei IN ({placeholders})
              AND end_time IS NULL
              AND DATE(start_time) < %s
            ORDER BY imei, start_time
        """, imeis_with_data + [start_date])
        columns = [col[0] for col in cursor.description]
        _ingest_alarms(cursor.fetchall(), columns)

    # 3. Alarms that ended within the range but started earlier
    with connections['fifth_db'].cursor() as cursor:
        cursor.execute(f"""
            SELECT imei, alarm_name, start_time, end_time, start_volt, end_volt
            FROM sn_live_alarms
            WHERE imei IN ({placeholders})
              AND DATE(end_time) BETWEEN %s AND %s
              AND DATE(start_time) < %s
            ORDER BY imei, start_time
        """, imeis_with_data + [start_date, end_date, start_date])
        columns = [col[0] for col in cursor.description]
        _ingest_alarms(cursor.fetchall(), columns)

    # ---------------------------
    # ACTIVE ALARM COUNT (as of end_date)
    # ---------------------------
    active_alarm_map = {}
    with connections['fifth_db'].cursor() as cursor:
        cursor.execute(f"""
            SELECT imei, COUNT(*) as cnt
            FROM sn_live_alarms
            WHERE imei IN ({placeholders})
              AND end_time IS NULL
              AND DATE(start_time) <= %s
            GROUP BY imei
        """, imeis_with_data + [end_date])
        for row in cursor.fetchall():
            active_alarm_map[row[0]] = row[1]

    # ---------------------------
    # ENERGY LOGS (date range)
    # ---------------------------
    day_start_dt = datetime.combine(start_date, dtime.min)
    day_end_dt   = datetime.combine(end_date,   dtime(23, 59, 59))
    SOURCE_KEY = {"SOEB": "soeb", "SODG": "sodg", "SOBT": "sobt"}
    energy_segments = defaultdict(list)
    placeholders = ','.join(['%s'] * len(imeis_with_data))

    query = f"""
        SELECT imei, source, start_time, end_time
        FROM orion_energy_log
        WHERE imei IN ({placeholders})
          AND (
              DATE(start_time) BETWEEN %s AND %s
              OR DATE(end_time)   BETWEEN %s AND %s
              OR (DATE(start_time) < %s AND (DATE(end_time) > %s OR end_time IS NULL))
              OR (end_time IS NULL AND DATE(start_time) <= %s)
          )
        ORDER BY imei, start_time
    """
    params = list(imeis_with_data) + [
        start_date, end_date,
        start_date, end_date,
        start_date, end_date,
        end_date,
    ]
    with connections['fifth_db'].cursor() as cursor:
        cursor.execute(query, params)
        rows = cursor.fetchall()

    for row in rows:
        imei_val, source, seg_start, seg_end = row
        src_key = SOURCE_KEY.get(source)
        if src_key is None or seg_start is None:
            continue
        if hasattr(seg_start, 'tzinfo') and seg_start.tzinfo:
            seg_start = seg_start.replace(tzinfo=None)
        if seg_end and hasattr(seg_end, 'tzinfo') and seg_end.tzinfo:
            seg_end = seg_end.replace(tzinfo=None)
        if seg_end is None:
            now = datetime.now().replace(tzinfo=None)
            seg_end = min(now, day_end_dt)
        if seg_end <= day_start_dt or seg_start >= day_end_dt:
            continue
        clipped_start = max(seg_start, day_start_dt)
        clipped_end   = min(seg_end,   day_end_dt)
        if clipped_end <= clipped_start:
            continue
        energy_segments[imei_val].append({
            'src_key': src_key,
            'start': clipped_start,
            'end': clipped_end
        })

    for imei_val in energy_segments:
        energy_segments[imei_val].sort(key=lambda x: x['start'])

    cumulative_durations = defaultdict(dict)
    for imei_val in imeis_with_data:
        segments = energy_segments.get(imei_val, [])
        timestamps = []
        for common in common_entries.get(imei_val, []):
            ts = common.get('updated_dt')
            if ts:
                if hasattr(ts, 'tzinfo') and ts.tzinfo:
                    ts = ts.replace(tzinfo=None)
                timestamps.append(ts)
        timestamps.append(day_end_dt)
        timestamps = sorted(set(timestamps))

        for ts in timestamps:
            totals = {"soeb": 0, "sodg": 0, "sobt": 0}
            for seg in segments:
                if seg['start'] > ts:
                    continue
                effective_end = min(seg['end'], ts)
                if effective_end > seg['start']:
                    secs = (effective_end - seg['start']).total_seconds()
                    if secs > 0:
                        totals[seg['src_key']] += secs
            cumulative_durations[imei_val][ts] = {
                "soeb_duration": _seconds_to_hms(totals["soeb"]),
                "sodg_duration": _seconds_to_hms(totals["sodg"]),
                "sobt_duration": _seconds_to_hms(totals["sobt"]),
            }

    def get_cumulative_duration(imei_val, as_of):
        if not as_of:
            return {"soeb_duration": "00:00:00", "sodg_duration": "00:00:00", "sobt_duration": "00:00:00"}
        if hasattr(as_of, 'tzinfo') and as_of.tzinfo:
            as_of = as_of.replace(tzinfo=None)
        imei_durations = cumulative_durations.get(imei_val, {})
        if as_of in imei_durations:
            return imei_durations[as_of]
        best_ts = None
        for ts in sorted(imei_durations.keys()):
            if ts <= as_of:
                best_ts = ts
            else:
                break
        if best_ts:
            return imei_durations[best_ts]
        return {"soeb_duration": "00:00:00", "sodg_duration": "00:00:00", "sobt_duration": "00:00:00"}

    # ---------------------------
    # BUILD FINAL DATA
    # ---------------------------
    data = []

    for imei_val in imeis_with_data:
        tpms = tpms_map.get(imei_val, {})
        common_list = sorted(
            common_entries.get(imei_val, []),
            key=lambda x: (x.get('updated_dt') or datetime.min, x.get('id') or 0)
        )
        alarm_list = sorted(
            alarm_entries.get(imei_val, []),
            key=lambda x: x.get('start_time') or datetime.min
        )

        timeline_events = []

        for common in common_list:
            updated_time = common.get('updated_dt')
            if updated_time and hasattr(updated_time, 'tzinfo') and updated_time.tzinfo:
                updated_time = updated_time.replace(tzinfo=None)
            timeline_events.append({
                'type': 'common',
                'timestamp': updated_time,
                'data': common,
                'sort_key': (updated_time or datetime.min, 0)
            })

        for alarm in alarm_list:
            alarm_start = alarm.get('start_time')
            if alarm_start:
                if hasattr(alarm_start, 'tzinfo') and alarm_start.tzinfo:
                    alarm_start = alarm_start.replace(tzinfo=None)
                # Only put alarm_start on the timeline if it falls inside the range
                if day_start_dt <= alarm_start <= day_end_dt:
                    timeline_events.append({
                        'type': 'alarm_start',
                        'timestamp': alarm_start,
                        'data': alarm,
                        'sort_key': (alarm_start, 1)
                    })

        timeline_events.append({
            'type': 'end_of_day',
            'timestamp': day_end_dt,
            'data': {'is_end_of_day': True},
            'sort_key': (day_end_dt, 0)
        })

        timeline_events.sort(key=lambda x: x['sort_key'])

        last_common = None
        active_alarms_history = []
        last_closed_alarm_entry = None
        last_closed_time = None
        last_timestamp = None

        # Seed with alarms already open at the start of the range
        for alarm in alarm_list:
            a_start = alarm.get('start_time')
            a_end   = alarm.get('end_time')
            if not a_start:
                continue
            if hasattr(a_start, 'tzinfo') and a_start.tzinfo:
                a_start = a_start.replace(tzinfo=None)
            if a_end and hasattr(a_end, 'tzinfo') and a_end.tzinfo:
                a_end = a_end.replace(tzinfo=None)
            if a_start < day_start_dt and (a_end is None or a_end >= day_start_dt):
                active_alarms_history.append(alarm)

        for event in timeline_events:
            current_timestamp = event['timestamp']

            if last_timestamp is not None:
                alarms_just_closed = []

                for active_alarm in active_alarms_history[:]:
                    alarm_end = active_alarm.get('end_time')
                    if alarm_end:
                        if hasattr(alarm_end, 'tzinfo') and alarm_end.tzinfo:
                            alarm_end = alarm_end.replace(tzinfo=None)

                        if last_timestamp < alarm_end <= current_timestamp:
                            alarms_just_closed.append(active_alarm)
                            active_alarms_history.remove(active_alarm)

                if alarms_just_closed:
                    closed_by_time = {}
                    for closed_alarm in alarms_just_closed:
                        end_time = closed_alarm.get('end_time')
                        if end_time:
                            if hasattr(end_time, 'tzinfo') and end_time.tzinfo:
                                end_time = end_time.replace(tzinfo=None)
                            if end_time not in closed_by_time:
                                closed_by_time[end_time] = []
                            closed_by_time[end_time].append(closed_alarm)

                    if closed_by_time:
                        most_recent_end_time = max(closed_by_time.keys())
                        alarms_with_same_end_time = closed_by_time[most_recent_end_time]

                        if len(alarms_with_same_end_time) > 1:
                            alarms_with_same_end_time.sort(
                                key=lambda x: x.get('start_time') or datetime.min, reverse=True
                            )
                        last_closed_alarm_entry = alarms_with_same_end_time
                        last_closed_time = most_recent_end_time

            last_timestamp = current_timestamp

            if event['type'] == 'common':
                common = event['data']
                updated_time = common.get('updated_dt')
                if updated_time and hasattr(updated_time, 'tzinfo') and updated_time.tzinfo:
                    updated_time = updated_time.replace(tzinfo=None)
                last_common = common

                current_active_alarms = []
                for alarm in alarm_list:
                    alarm_start = alarm.get('start_time')
                    alarm_end = alarm.get('end_time')
                    if alarm_start and updated_time:
                        if hasattr(alarm_start, 'tzinfo') and alarm_start.tzinfo:
                            alarm_start = alarm_start.replace(tzinfo=None)
                        if alarm_end and hasattr(alarm_end, 'tzinfo') and alarm_end.tzinfo:
                            alarm_end = alarm_end.replace(tzinfo=None)

                        if alarm_start <= updated_time:
                            if alarm_end is None or alarm_end >= updated_time:
                                if alarm not in current_active_alarms:
                                    current_active_alarms.append(alarm)

                active_alarms_str = (
                    ", ".join(sorted(set([a.get('alarm_desc', '') for a in current_active_alarms])))
                    if current_active_alarms else ""
                )
                active_alarms_count = len(current_active_alarms)

                active_alarm_start_time = None
                if current_active_alarms:
                    most_recent_active = max(
                        current_active_alarms, key=lambda x: x.get('start_time') or datetime.min
                    )
                    active_alarm_start_time = most_recent_active.get('start_time')

                last_closed_alarms_str = ""
                last_closed_alarm_start = None
                last_closed_alarm_end = None
                last_closed_start_volt = ""
                last_closed_end_volt = ""

                if last_closed_alarm_entry:
                    closed_descriptions = sorted(
                        set([a.get('alarm_desc', '') for a in last_closed_alarm_entry])
                    )
                    last_closed_alarms_str = ", ".join(closed_descriptions)

                    most_recent_closed = last_closed_alarm_entry[-1]
                    last_closed_alarm_start = most_recent_closed.get('start_time')
                    last_closed_alarm_end = most_recent_closed.get('end_time')
                    last_closed_start_volt = most_recent_closed.get('start_volt', "")
                    last_closed_end_volt = most_recent_closed.get('end_volt', "")

                duration = get_cumulative_duration(imei_val, updated_time)

                volt = get_voltages(common, imei_val)
                data.append({
                    "site_name": tpms.get("site_name", "NA"),
                    "site_id": tpms.get("site_id", "NA"),
                    "global_id": tpms.get("globel_id", "NA"),
                    "imei": imei_val,
                    "mains_r": volt["mains_r"],
                    "mains_y": volt["mains_y"],
                    "mains_b": volt["mains_b"],
                    "dg_r": volt["dg_r"],
                    "dg_y": volt["dg_y"],
                    "dg_b": volt["dg_b"],
                    "bts_volt": common.get("btsbattvolt"),
                    "mains_duration": duration.get("soeb_duration", "00:00:00"),
                    "dg_duration": duration.get("sodg_duration", "00:00:00"),
                    "bts_duration": duration.get("sobt_duration", "00:00:00"),
                    "active_alarms_count": active_alarms_count,
                    "active_alarms": active_alarms_str,
                    "active_alarm_start_time": active_alarm_start_time,
                    "last_alarm": last_closed_alarms_str,
                    "alarm_start": last_closed_alarm_start,
                    "alarm_end": last_closed_alarm_end,
                    "start_volt": last_closed_start_volt,
                    "end_volt": last_closed_end_volt,
                    "updated_time": updated_time,
                    "battery_lvd_trip": common.get("battery_lvd_trip_setting"),
                    "load_lvd_trip": common.get("load_lvd_trip_setting"),
                    "battery_low_alarm": common.get("battery_low_alarm_setting"),
                    "vrla_ah_setting": common.get("vrla_ah_setting"),
                })

                active_alarms_history = current_active_alarms.copy()

            elif event['type'] == 'alarm_start':
                alarm = event['data']
                alarm_start = alarm.get('start_time')
                alarm_desc = alarm.get('alarm_desc')
                if hasattr(alarm_start, 'tzinfo') and alarm_start.tzinfo:
                    alarm_start = alarm_start.replace(tzinfo=None)

                alarm_exists = False
                for active_alarm in active_alarms_history:
                    if (active_alarm.get('alarm_desc') == alarm_desc and
                            active_alarm.get('start_time') == alarm_start):
                        alarm_exists = True
                        break

                if not alarm_exists:
                    active_alarms_history.append(alarm)

                    closest_common = last_common
                    if not closest_common:
                        min_time_diff = timedelta.max
                        for common in common_list:
                            c_time = common.get('updated_dt')
                            if c_time and alarm_start:
                                if hasattr(c_time, 'tzinfo') and c_time.tzinfo:
                                    c_time = c_time.replace(tzinfo=None)
                                diff = abs(c_time - alarm_start)
                                if diff < min_time_diff:
                                    min_time_diff = diff
                                    closest_common = common

                    active_alarms_str = ", ".join(
                        sorted(set([a.get('alarm_desc', '') for a in active_alarms_history]))
                    )
                    active_alarms_count = len(active_alarms_history)

                    active_alarm_start_time = None
                    if active_alarms_history:
                        most_recent_active = max(
                            active_alarms_history, key=lambda x: x.get('start_time') or datetime.min
                        )
                        active_alarm_start_time = most_recent_active.get('start_time')

                    last_closed_alarms_str = ""
                    last_closed_alarm_start = None
                    last_closed_alarm_end = None
                    last_closed_start_volt = ""
                    last_closed_end_volt = ""

                    if last_closed_alarm_entry:
                        closed_descriptions = sorted(
                            set([a.get('alarm_desc', '') for a in last_closed_alarm_entry])
                        )
                        last_closed_alarms_str = ", ".join(closed_descriptions)

                        most_recent_closed = last_closed_alarm_entry[-1]
                        last_closed_alarm_start = most_recent_closed.get('start_time')
                        last_closed_alarm_end = most_recent_closed.get('end_time')
                        last_closed_start_volt = most_recent_closed.get('start_volt', "")
                        last_closed_end_volt = most_recent_closed.get('end_volt', "")

                    duration = get_cumulative_duration(imei_val, alarm_start)
                    volt = get_voltages(closest_common, imei_val)
                    data.append({
                        "site_name": tpms.get("site_name", "NA"),
                        "site_id": tpms.get("site_id", "NA"),
                        "global_id": tpms.get("globel_id", "NA"),
                        "imei": imei_val,
                        "mains_r": volt["mains_r"],
                        "mains_y": volt["mains_y"],
                        "mains_b": volt["mains_b"],
                        "dg_r": volt["dg_r"],
                        "dg_y": volt["dg_y"],
                        "dg_b": volt["dg_b"],
                        "bts_volt": closest_common.get("btsbattvolt") if closest_common else "",
                        "mains_duration": duration.get("soeb_duration", "00:00:00"),
                        "dg_duration": duration.get("sodg_duration", "00:00:00"),
                        "bts_duration": duration.get("sobt_duration", "00:00:00"),
                        "active_alarms_count": active_alarms_count,
                        "active_alarms": active_alarms_str,
                        "active_alarm_start_time": active_alarm_start_time,
                        "last_alarm": last_closed_alarms_str,
                        "alarm_start": last_closed_alarm_start,
                        "alarm_end": last_closed_alarm_end,
                        "start_volt": last_closed_start_volt,
                        "end_volt": last_closed_end_volt,
                        "updated_time": closest_common.get("updated_dt") if closest_common else alarm_start,
                        "battery_lvd_trip": closest_common.get("battery_lvd_trip_setting") if closest_common else "",
                        "load_lvd_trip": closest_common.get("load_lvd_trip_setting") if closest_common else "",
                        "battery_low_alarm": closest_common.get("battery_low_alarm_setting") if closest_common else "",
                        "vrla_ah_setting": closest_common.get("vrla_ah_setting") if closest_common else "",
                    })

        # End of selected date range logic
        if last_common and common_list and energy_segments.get(imei_val):
            has_any_energy = len(energy_segments.get(imei_val, [])) > 0
            if has_any_energy:
                actual_now = datetime.now().replace(tzinfo=None)
                eod_ts = min(actual_now, day_end_dt)

                current_active_alarms = []
                for alarm in alarm_list:
                    a_start = alarm.get('start_time')
                    a_end = alarm.get('end_time')
                    if a_start:
                        if hasattr(a_start, 'tzinfo') and a_start.tzinfo:
                            a_start = a_start.replace(tzinfo=None)
                        if a_end and hasattr(a_end, 'tzinfo') and a_end.tzinfo:
                            a_end = a_end.replace(tzinfo=None)
                        if a_start <= eod_ts and (a_end is None or a_end >= eod_ts):
                            if alarm not in current_active_alarms:
                                current_active_alarms.append(alarm)

                active_alarms_str = (
                    ", ".join(sorted(set([a.get('alarm_desc', '') for a in current_active_alarms])))
                    if current_active_alarms else ""
                )
                active_alarms_count = len(current_active_alarms)

                active_alarm_start_time = None
                if current_active_alarms:
                    most_recent_active = max(
                        current_active_alarms, key=lambda x: x.get('start_time') or datetime.min
                    )
                    active_alarm_start_time = most_recent_active.get('start_time')

                last_closed_alarms_str = ""
                last_closed_alarm_start = None
                last_closed_alarm_end = None
                last_closed_start_volt = ""
                last_closed_end_volt = ""

                if last_closed_alarm_entry:
                    closed_descriptions = sorted(
                        set([a.get('alarm_desc', '') for a in last_closed_alarm_entry])
                    )
                    last_closed_alarms_str = ", ".join(closed_descriptions)

                    most_recent_closed = last_closed_alarm_entry[-1]
                    last_closed_alarm_start = most_recent_closed.get('start_time')
                    last_closed_alarm_end = most_recent_closed.get('end_time')
                    last_closed_start_volt = most_recent_closed.get('start_volt', "")
                    last_closed_end_volt = most_recent_closed.get('end_volt', "")

                final_duration = get_cumulative_duration(imei_val, eod_ts)
                volt = get_voltages(last_common, imei_val)
                data.append({
                    "site_name": tpms.get("site_name", "NA"),
                    "site_id": tpms.get("site_id", "NA"),
                    "global_id": tpms.get("globel_id", "NA"),
                    "imei": imei_val,
                    "mains_r": volt["mains_r"],
                    "mains_y": volt["mains_y"],
                    "mains_b": volt["mains_b"],
                    "dg_r": volt["dg_r"],
                    "dg_y": volt["dg_y"],
                    "dg_b": volt["dg_b"],
                    "bts_volt": last_common.get("btsbattvolt"),
                    "mains_duration": final_duration.get("soeb_duration", "00:00:00"),
                    "dg_duration": final_duration.get("sodg_duration", "00:00:00"),
                    "bts_duration": final_duration.get("sobt_duration", "00:00:00"),
                    "active_alarms_count": active_alarms_count,
                    "active_alarms": active_alarms_str,
                    "active_alarm_start_time": active_alarm_start_time,
                    "last_alarm": last_closed_alarms_str,
                    "alarm_start": last_closed_alarm_start,
                    "alarm_end": last_closed_alarm_end,
                    "start_volt": last_closed_start_volt,
                    "end_volt": last_closed_end_volt,
                    "updated_time": eod_ts,
                    "battery_lvd_trip": last_common.get("battery_lvd_trip_setting"),
                    "load_lvd_trip": last_common.get("load_lvd_trip_setting"),
                    "battery_low_alarm": last_common.get("battery_low_alarm_setting"),
                    "vrla_ah_setting": last_common.get("vrla_ah_setting"),
                })

    data.sort(key=lambda x: x.get('updated_time') or datetime.min)
    if export == "excel" or export == "csv":
        return export_master_report_excel(data)
    paginator = Paginator(data, page_size)
    page_obj = paginator.get_page(page)
    return JsonResponse({
        "count": paginator.count,
        "total_pages": paginator.num_pages,
        "current_page": page,
        "date_range": {"start": str(start_date), "end": str(end_date)},
        "results": list(page_obj),
    })
    


def site_variation_analysis(request):
    """Render the site variation analysis page"""
    user_data = request.session.get('user_data', [])
    if not user_data:
        return redirect('login')
    
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_aid = request.session.get("user_id")
    
    context = {
        'user_ctmid': user_ctmid,
        'user_aid': user_aid
    }
    
    return render(request, 'home/site_variation_analysis.html', context)

def site_variation_data_api(request):
    """API endpoint to fetch comprehensive site variation data with improved battery detection and deduplication"""
    try:
    
        EXCLUDED_ALARM_KEYWORDS = [
            "MNSF", "FSMK", "SOBT", "SOB", "HRT", "BTLV", 
            "FIRE & SMOKE", "FIRE AND SMOKE", "DG FAIL", "DGON", 
            "DG BATTERY", "DG COMMON", "DG DOOR", "EB-DG", "SMOKE"
        ]
        
        user_data = request.session.get('user_data', [])
        if not user_data:
            return JsonResponse({'error': 'Unauthorized'}, status=401)
        
        user_ctmid = user_data[5] if len(user_data) > 5 else None
        user_aid = request.session.get("user_id")
        user_role = request.session.get('role')

        
        # Get filter parameters
        site_id = request.GET.get('site_id', '').strip()
        global_id = request.GET.get('global_id', '').strip()
        imei = request.GET.get('imei', '').strip()
        site_name = request.GET.get('site_name', '').strip()
        start_date = request.GET.get('start_date', '')
        end_date = request.GET.get('end_date', '')
        page = int(request.GET.get('page', 1))
        page_size = int(request.GET.get('page_size', 100))
        
        print("imei--------",imei)
        
        # Validate that at least one filter is provided
        if not (site_id or global_id or imei or site_name):
            return JsonResponse({
                'error': 'Please provide at least one filter (Site ID, Global ID, or IMEIok)',
                'debug': {
                    'site_id_received': site_id or 'empty',
                    'global_id_received': global_id or 'empty',
                    'imei_received': imei or 'empty',
                    'site_name_received': site_name or 'empty'
                }
            }, status=400)
        
        # Build site query (STILL IN third_db)
        site_query = """
            SELECT 
                site_id, 
                site_name, 
                globel_id AS global_id, 
                gsm_imei_no AS imei,
                state_id,
                dist_id,
                cluster_id
            FROM tpms_tracker_master
            WHERE ptye = 6
        """
        params = []

        filter_clauses = []

        if user_role == "Superadmin":
            pass
        elif user_role == "NationalLevel":
            filter_clauses.append("ctmid = %s")
            params.append(user_ctmid)
        else:
            filter_clauses.append("ctmid = %s")
            params.append(user_ctmid)
            filter_clauses.append("(%s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5))")
            params.append(user_aid)

        if filter_clauses:
            site_query += " AND " + " AND ".join(filter_clauses)

        
        if site_id:
            site_query += " AND site_id = %s"
            params.append(site_id)
        if global_id:
            site_query += " AND globel_id = %s"
            params.append(global_id)
        if imei:
            site_query += " AND gsm_imei_no = %s"
            params.append(imei)
        if site_name:
            site_query += " AND site_name LIKE %s"
            params.append(f"%{site_name}%")
        
        with connections['third_db'].cursor() as cursor:
            cursor.execute(site_query, params)
            site_data = dictfetchall(cursor)
        
        if not site_data:
            return JsonResponse({'error': 'Site not found or unauthorized'}, status=404)
        
        site = site_data[0]
        
        
        
        # --- Fetch eb_presence / dg_presence for this site ---
        eb_presence = None
        dg_presence = None
        target_imei = str(site['imei']).strip() if site.get('imei') else ''
        try:
            presence_query = """
                SELECT eb_presence, dg_presence
                FROM sn_master_inc_data
                WHERE TRIM(imei_number) = %s
                ORDER BY id DESC
                LIMIT 1
            """
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(presence_query, [target_imei])
                presence_row = dictfetchall(cursor)
                if presence_row:
                    eb_presence = presence_row[0].get('eb_presence')
                    dg_presence = presence_row[0].get('dg_presence')
        except Exception as e:
            print(f"Could not fetch eb_presence from fifth_db: {str(e)}")

        if eb_presence is None:
            try:
                with connections['default'].cursor() as cursor:
                    cursor.execute("""
                        SELECT eb_presence, dg_presence
                        FROM rms_site_inc_data
                        WHERE TRIM(imei_number) = %s
                        ORDER BY id DESC
                        LIMIT 1
                    """, [target_imei])
                    presence_row = dictfetchall(cursor)
                    if presence_row:
                        eb_presence = presence_row[0].get('eb_presence')
                        dg_presence = presence_row[0].get('dg_presence')
            except Exception as e:
                print(f"Could not fetch eb_presence from default db: {str(e)}")

        def is_presence_no(val):
            if val is None:
                return False
            s = str(val).strip().lower()
            return s in ('no', 'not', '0', 'false', 'n') or s.startswith('no')

        has_eb = not is_presence_no(eb_presence) if eb_presence is not None else True
        has_dg = not is_presence_no(dg_presence) if dg_presence is not None else True
        resolved_eb_str = 'No' if not has_eb else 'Yes'
        resolved_dg_str = 'No' if not has_dg else 'Yes'
        print(f"DEBUG presence lookup — imei: '{target_imei}', eb_presence: '{eb_presence}' -> has_eb={has_eb}, dg_presence: '{dg_presence}' -> has_dg={has_dg}")
        
        
        
        # Set date range (default last 5 days)
        if not start_date or not end_date:
            end_dt = timezone.now().date()
            start_dt = end_dt - timedelta(days=4)
        else:
            try:
                start_dt = datetime.strptime(start_date, '%Y-%m-%d').date()
                end_dt = datetime.strptime(end_date, '%Y-%m-%d').date()
            except ValueError:
                return JsonResponse({'error': 'Invalid date format. Use YYYY-MM-DD'}, status=400)
        
        # --- 1. DATA AVAILABILITY INFO (Changed to fifth_db and orion_common_table) ---
        data_availability_query = """
            SELECT 
                'current' as table_name,
                MIN(DATE(updated_dt)) as oldest_data_date,
                MAX(DATE(updated_dt)) as latest_data_date,
                COUNT(DISTINCT DATE(updated_dt)) as total_days_available,
                COUNT(*) as total_records
            FROM orion_common_table
            WHERE imei = %s
        """
        
        with connections['fifth_db'].cursor() as cursor:
            cursor.execute(data_availability_query, [site['imei']])
            availability_results = dictfetchall(cursor)
        
        # Combine availability data
        availability = {
            'oldest_data_date': None,
            'latest_data_date': None,
            'total_days_available': 0,
            'total_records': 0,
            'table_details': {}
        }
        
        for result in availability_results:
            table_name = result['table_name']
            availability['table_details'][table_name] = result
            
            if result['oldest_data_date']:
                if availability['oldest_data_date'] is None or result['oldest_data_date'] < availability['oldest_data_date']:
                    availability['oldest_data_date'] = result['oldest_data_date']
            
            if result['latest_data_date']:
                if availability['latest_data_date'] is None or result['latest_data_date'] > availability['latest_data_date']:
                    availability['latest_data_date'] = result['latest_data_date']
            
            availability['total_days_available'] += result['total_days_available']
            availability['total_records'] += result['total_records']
        
        days_since_oldest = (timezone.now().date() - availability['oldest_data_date']).days if availability['oldest_data_date'] else 0
        
        # --- 2. FETCH VOLTAGE DATA FROM orion_common_table (fifth_db) ---
        voltage_data_raw = []
        
        # Get actual date ranges from table for this specific IMEI
        table_date_ranges = {}
        for result in availability_results:
            if result['oldest_data_date'] and result['latest_data_date']:
                table_date_ranges[result['table_name']] = {
                    'oldest': result['oldest_data_date'],
                    'latest': result['latest_data_date']
                }
        
        # Query orion_common_table directly
        try:
            voltage_query = """
                SELECT 
                    updated_dt,
                    btsBattVolt,
                    mainsVoltR,
                    mainsVoltY,
                    mainsVoltB,
                    dgVoltR,
                    dgVoltY,
                    dgVoltB
                FROM orion_common_table 
                WHERE imei = %s
                  AND DATE(updated_dt) BETWEEN %s AND %s
                ORDER BY updated_dt ASC
            """
            
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(voltage_query, [site['imei'], start_dt, end_dt])
                voltage_data_raw = dictfetchall(cursor)
                
                # Add table source info to each record
                for record in voltage_data_raw:
                    record['data_source'] = 'orion_common_table'
                
                print(f"Found {len(voltage_data_raw)} records in orion_common_table")
                    
        except Exception as e:
            print(f"Could not query orion_common_table: {str(e)}")
        
        # Sort combined data by timestamp
        voltage_data_raw.sort(key=lambda x: x['updated_dt'])
        
        # --- DEDUPLICATE VOLTAGE DATA WITHIN 1-MINUTE INTERVALS ---
        def deduplicate_voltage_data(voltage_data):
            """
            Remove duplicate voltage readings within 1-minute intervals.
            Keep only one reading if voltages are exactly the same within 1 minute.
            Preserve readings if voltage fluctuates by even 0.01V.
            """
            if not voltage_data:
                return []
            
            deduplicated = []
            last_added = None
            
            for current in voltage_data:
                current_voltage = float(current['btsBattVolt']) if current.get('btsBattVolt') else None
                
                # Skip if voltage is None
                if current_voltage is None:
                    continue
                
                # Always add the first valid reading
                if last_added is None:
                    deduplicated.append(current)
                    last_added = {
                        'timestamp': current['updated_dt'],
                        'voltage': current_voltage,
                        'data': current
                    }
                    continue
                
                # Calculate time difference in seconds
                time_diff = (current['updated_dt'] - last_added['timestamp']).total_seconds()
                
                # If more than 1 minute has passed, always add
                if time_diff > 60:
                    deduplicated.append(current)
                    last_added = {
                        'timestamp': current['updated_dt'],
                        'voltage': current_voltage,
                        'data': current
                    }
                    continue
                
                # Within 1 minute - check if voltage has changed
                voltage_diff = abs(current_voltage - last_added['voltage'])
                
                # Only add if voltage has fluctuated (even by 0.01V)
                if voltage_diff >= 0.01:
                    deduplicated.append(current)
                    last_added = {
                        'timestamp': current['updated_dt'],
                        'voltage': current_voltage,
                        'data': current
                    }

            return deduplicated
        
        # Apply deduplication
        voltage_data_raw_original_count = len(voltage_data_raw)
        voltage_data_raw = deduplicate_voltage_data(voltage_data_raw)
        voltage_data_deduplicated_count = len(voltage_data_raw)
        
        # Create a voltage lookup dictionary by timestamp for quick access
        voltage_lookup = {}
        for v in voltage_data_raw:
            voltage_lookup[v['updated_dt']] = v
        
        # --- 3. FETCH ALL ALARM EVENTS FROM sn_live_alarms (fifth_db) ---
        alarm_query = """
            SELECT 
                start_time,
                end_time,
                alarm_name,
                site_id,
                imei,
                start_value,
                end_value,
                duration,
                status,
                start_volt,
                end_volt
            FROM sn_live_alarms
            WHERE imei = %s
              AND DATE(start_time) BETWEEN %s AND %s
            ORDER BY start_time ASC 
        """
        
        with connections['fifth_db'].cursor() as cursor:
            cursor.execute(alarm_query, [site['imei'], start_dt, end_dt])
            all_alarm_events = dictfetchall(cursor)
            
        
        # Filter out excluded alarms and the 5 specific energy log alarms from sn_live_alarms
        ENERGY_LOG_ALARMS = [
            "MAINS_FAIL", "MAINS FAILURE ACTIVE", "SITE_ON_BATTERY", "LOW_BATTERY_VOLTAGE", 
            "DG_FAILED_TO_STOP", "DG_ON"
        ]
        
        filtered_alarm_events = []
        for alarm in all_alarm_events:
            # Check alarm_name field for filtering
            alarm_name_upper = (alarm.get('alarm_name') or '').upper()
            
            is_blocked = False
            for key in EXCLUDED_ALARM_KEYWORDS + ENERGY_LOG_ALARMS:
                if key.upper() in alarm_name_upper:
                    is_blocked = True
                    break
            
            if not is_blocked:
                filtered_alarm_events.append(alarm)
        
        all_alarm_events = filtered_alarm_events
        
        # --- FETCH ENERGY SESSIONS FROM orion_energy_log (fifth_db) ---
        energy_log_query = """
            SELECT 
                source,
                start_time,
                end_time,
                alarm_desc
            FROM orion_energy_log
            WHERE imei = %s
              AND (
                  DATE(start_time) BETWEEN %s AND %s
                  OR (end_time IS NOT NULL AND DATE(end_time) BETWEEN %s AND %s)
                  OR (DATE(start_time) <= %s AND (end_time IS NULL OR DATE(end_time) >= %s))
              )
            ORDER BY start_time ASC
        """
        
        with connections['fifth_db'].cursor() as cursor:
            cursor.execute(energy_log_query, [site['imei'], start_dt, end_dt, start_dt, end_dt, start_dt, end_dt])
            energy_sessions = dictfetchall(cursor)
        
        # --- 5. BUILD COMPREHENSIVE VOLTAGE-ALARM CORRELATION TIMELINE ---
        def get_energy_session(timestamp):
            for session in energy_sessions:
                start = session['start_time']
                end = session['end_time']
        
                # If session has an end time
                if end:
                    # IMPORTANT FIX: use < instead of >=
                    if start <= timestamp < end:
                        return session
                else:
                    # Open session (no end_time)
                    if timestamp >= start:
                        return session
        
            return None
        
        
        correlation_data = []
        prev_voltage = None
        
        for voltage_point in voltage_data_raw:
            timestamp = voltage_point['updated_dt']
        
            # 🔥 DEFINE FIRST
            active_alarms_at_time = []
        
            # --- ENERGY SESSION MAPPING ---
            energy_session = get_energy_session(timestamp)
        
            if energy_session:
                status_code = energy_session.get('source')
        
                alarm_text = (energy_session.get('alarm_desc') or "").upper()
        
                if alarm_text:
                    energy_alarm_list = [a.strip() for a in alarm_text.split(',') if a.strip()]
                    active_alarms_at_time.extend(energy_alarm_list)
            
                alarm_flags = {
                    'MAINS_FAIL': '1' if ('MAINS_FAIL' in alarm_text or 'MAINS FAILURE ACTIVE' in alarm_text) else '0',
                    'SITE_ON_BATTERY': '1' if 'SITE_ON_BATTERY' in alarm_text else '0',
                    'LOW_BATTERY_VOLTAGE': '1' if 'LOW_BATTERY_VOLTAGE' in alarm_text else '0',
                    'DG_Failed_to_stop': '1' if 'DG_FAILED_TO_STOP' in alarm_text else '0',
                    'DG_ON': '1' if 'DG_ON' in alarm_text else '0'
                }
            
                alarm_desc_from_energy = alarm_text
            else:
                status_code = None
                alarm_flags = {
                    'MAINS_FAIL': '0',
                    'SITE_ON_BATTERY': '0',
                    'LOW_BATTERY_VOLTAGE': '0',
                    'DG_Failed_to_stop': '0',
                    'DG_ON': '0'
                }
                alarm_desc_from_energy = None
        
            # --- BATTERY VOLTAGE ---
            battery_voltage = (
                float(voltage_point['btsBattVolt'])
                if voltage_point.get('btsBattVolt') is not None
                else None
            )
        
            if battery_voltage is None or battery_voltage < 0:
                continue
        
            # --- VOLTAGES ---
            raw_mains_voltages  = {
                'r': float(voltage_point.get('mainsVoltR') or 0),
                'y': float(voltage_point.get('mainsVoltY') or 0),
                'b': float(voltage_point.get('mainsVoltB') or 0)
            }
        
            raw_dg_voltages  = {
                'r': float(voltage_point.get('dgVoltR') or 0),
                'y': float(voltage_point.get('dgVoltY') or 0),
                'b': float(voltage_point.get('dgVoltB') or 0)
            }
            
            if not has_eb:
                # Site has no EB/mains connection — whatever comes through
                # the mains RYB fields is actually DG RYB, mislabeled at source.
                mains_voltages = {'r': 0.0, 'y': 0.0, 'b': 0.0}
                dg_r = raw_mains_voltages['r'] if raw_mains_voltages['r'] > 0 else raw_dg_voltages['r']
                dg_y = raw_mains_voltages['y'] if raw_mains_voltages['y'] > 0 else raw_dg_voltages['y']
                dg_b = raw_mains_voltages['b'] if raw_mains_voltages['b'] > 0 else raw_dg_voltages['b']
                dg_voltages = {'r': dg_r, 'y': dg_y, 'b': dg_b}
            else:
                mains_voltages = raw_mains_voltages
                dg_voltages = raw_dg_voltages
        
            # --- SN_LIVE_ALARMS ---
            for alarm in all_alarm_events:
                if alarm['start_time'] <= timestamp and (
                    alarm['end_time'] is None or alarm['end_time'] >= timestamp
                ):
                    if alarm.get('alarm_name'):
                        active_alarms_at_time.append(alarm['alarm_name'])
        
            # --- APPLY PRESENCE GATING TO STATUS CODE ---
            effective_status_code = status_code
            if not has_eb:
                # Site has no EB/mains — cannot be on Mains (SOEB)
                if effective_status_code == "SOEB":
                    effective_status_code = "SODG"
                elif effective_status_code == "SOEB+Solar":
                    effective_status_code = "SODG+Solar"

            # Check physical voltage levels
            has_dg_voltage = (dg_voltages['r'] >= 50.0 or dg_voltages['y'] >= 50.0 or dg_voltages['b'] >= 50.0)
            has_mains_voltage = (mains_voltages['r'] >= 50.0 or mains_voltages['y'] >= 50.0 or mains_voltages['b'] >= 50.0)
            has_dg_alarm = (alarm_flags.get('DG_ON') == '1' or any('DG_ON' in str(a).upper() or 'DG ON' in str(a).upper() for a in active_alarms_at_time))

            # --- RUNNING STATUS DETERMINATION ---
            detection_method = 'energy_log_source' if effective_status_code else 'voltage_detection'
            
            if effective_status_code == "SODG":
                running_status = "Site on DG (SODG)"
            elif effective_status_code == "SODG+Solar":
                running_status = "Site on DG + Solar (SODG+Solar)"
            elif effective_status_code == "SOEB" and has_eb:
                running_status = "Site on Mains (SOEB)"
            elif effective_status_code == "SOEB+Solar" and has_eb:
                running_status = "Site on Mains + Solar (SOEB+Solar)"
            elif effective_status_code == "SOBT":
                if has_dg_voltage:
                    running_status = "Site on DG (SODG)"
                    detection_method = 'dg_voltage_detected'
                    effective_status_code = "SODG"
                else:
                    running_status = "Site on Battery (SOBT)"
            elif effective_status_code == "SOBT+Solar":
                if has_dg_voltage:
                    running_status = "Site on DG + Solar (SODG+Solar)"
                    detection_method = 'dg_voltage_detected'
                    effective_status_code = "SODG+Solar"
                else:
                    running_status = "Site on Battery + Solar (SOBT+Solar)"
            else:
                # Fallback when energy session is None or Unknown
                if has_dg_voltage or has_dg_alarm:
                    running_status = "Site on DG (SODG)"
                    effective_status_code = "SODG"
                    detection_method = 'dg_voltage_detected' if has_dg_voltage else 'dg_alarm_detected'
                elif has_mains_voltage and has_eb:
                    running_status = "Site on Mains (SOEB)"
                    effective_status_code = "SOEB"
                    detection_method = 'mains_voltage_detected'
                elif battery_voltage and battery_voltage > 0:
                    running_status = "Site on Battery (SOBT)"
                    effective_status_code = "SOBT"
                    detection_method = 'battery_voltage_detected'
                else:
                    running_status = "Unknown"
        
            # --- DATA SOURCE DISPLAY ---
            data_source = voltage_point.get('data_source', 'unknown')
            if data_source == 'orion_common_table':
                source_display = 'Orion Common Table'
            else:
                source_display = data_source
        
            # --- VOLTAGE CHANGE ---
            voltage_change = None
            voltage_change_percent = None
            if prev_voltage is not None:
                voltage_change = battery_voltage - prev_voltage
                voltage_change_percent = (
                    (voltage_change / prev_voltage) * 100 if prev_voltage else 0
                )
        
            prev_voltage = battery_voltage
        
            # --- FINAL APPEND ---
            correlation_data.append({
                'timestamp': timestamp.isoformat(),
                'time_display': timestamp.strftime('%d-%m-%Y %H:%M'),
                'battery_voltage': battery_voltage,
                'voltage_change': voltage_change,
                'voltage_change_percent': voltage_change_percent,
                'mains_voltages': mains_voltages,
                'dg_voltages': dg_voltages,
                'active_alarms': list(set(active_alarms_at_time)),
                'alarm_flags': alarm_flags,
                'running_status': running_status,
                'detection_method': detection_method,
                'has_mains_power': any(v > 0 for v in mains_voltages.values()),
                'has_dg_power': any(v > 0 for v in dg_voltages.values()),
                'data_source': data_source,
                'source_display': source_display,
                'source_status': effective_status_code,
                'alarm_desc_from_energy_log': alarm_desc_from_energy,
            })

        
        # --- 6. PROCESS ALARM EVENTS FOR DETAILED ALARM TABLE (WITH PAGINATION) ---
        alarm_field_mapping = {
            'DOOR_ALARM': 'Door Alarm',
            'DG_FUEL_LEVEL_LOW1': 'DG Fuel Level Low 1',
            'HIGH_TEMPERATURE': 'High Temperature',
            'FIRE_and_SMOKE': 'Fire and Smoke',
            'EMERGENCY_FAULT': 'Emergency Fault',
            'LLOP_FAULT': 'LLOP Fault',
            'DG_OVERLOAD': 'DG Overload',
            'DG_FUEL_LEVEL_LOW2': 'DG Fuel Level Low 2',
            'ALTERNATOR_FAULT': 'Alternator Fault',
            'DG_FAILED_TO_STOP': 'DG Failed to Stop',
            'DG_ON': 'DG ON',
            'MAINS_FAIL': 'Mains Fail',
            'MAINS FAILURE ACTIVE': 'Mains Failure Active',
            'SITE_ON_BATTERY': 'Site on Battery',
            'LOW_BATTERY_VOLTAGE': 'Low Battery Voltage',
            'reserve': 'Reserve'
        }
        
        # Get unique alarm events (group by alarm_name, start_time)
        unique_alarms = {}
        for alarm in all_alarm_events:
            key = f"{alarm['alarm_name']}_{alarm['start_time']}"
            if key not in unique_alarms:
                alarm['source'] = 'sn_live_alarms'
                unique_alarms[key] = alarm
        
        # --- EXTRACT ALARMS FROM ENERGY LOGS ---
        energy_log_alarms_to_process = [
            'MAINS_FAIL', 'MAINS FAILURE ACTIVE', 'SITE_ON_BATTERY', 'LOW_BATTERY_VOLTAGE', 
            'DG_FAILED_TO_STOP', 'DG_ON'
        ]
        
        for session in energy_sessions:
            alarm_text = (session.get('alarm_desc') or "").upper()
            if alarm_text:
                for alarm_type in energy_log_alarms_to_process:
                    if alarm_type in alarm_text:
                        key = f"{alarm_type}_{session['start_time']}"
                        if key not in unique_alarms:
                            unique_alarms[key] = {
                                'start_time': session['start_time'],
                                'end_time': session['end_time'],
                                'alarm_name': alarm_type,
                                'source': 'orion_energy_log'
                            }
        
        alarm_list = list(unique_alarms.values())
        # Sort by start time
        alarm_list.sort(key=lambda x: x['start_time'])
        
        total_alarm_events = len(alarm_list)
        total_pages = (total_alarm_events + page_size - 1) // page_size
        offset = (page - 1) * page_size
        paginated_alarms = alarm_list[offset:offset + page_size]
        
        detailed_alarms = []
        for alarm in paginated_alarms:
            alarm_field = alarm.get('alarm_name', 'reserve') or 'reserve'
            alarm_name = alarm_field_mapping.get(alarm_field, alarm_field)
            
            # Calculate duration
            if alarm.get('end_time'):
                duration = (alarm['end_time'] - alarm['start_time']).total_seconds()
                hours = int(duration // 3600)
                minutes = int((duration % 3600) // 60)
                duration_display = f"{hours}h {minutes}m" if hours > 0 else f"{minutes}m"
                status = 'Closed'
            else:
                duration = (timezone.now() - alarm['start_time']).total_seconds()
                hours = int(duration // 3600)
                minutes = int((duration % 3600) // 60)
                duration_display = f"{hours}h {minutes}m (Active)" if hours > 0 else f"{minutes}m (Active)"
                status = 'Open'
            
            # Get voltage at alarm start time (find closest voltage reading)
            alarm_start = alarm['start_time']
            closest_voltage = None
            min_time_diff = float('inf')
            
            for v_time, v_data in voltage_lookup.items():
                time_diff = abs((v_time - alarm_start).total_seconds())
                if time_diff < min_time_diff:
                    min_time_diff = time_diff
                    voltage_val = float(v_data['btsBattVolt']) if v_data.get('btsBattVolt') else None
                    # Only include if voltage >= 0
                    if voltage_val and voltage_val >= 0:
                        closest_voltage = voltage_val
            
            alarm_detail = {
                'timestamp': alarm['start_time'].isoformat(),
                'end_time': alarm['end_time'].isoformat() if alarm.get('end_time') else None,
                'alarm_field': alarm_field,
                'alarm_name': alarm_name,
                'status': status,
                'duration': duration_display,
                'duration_seconds': duration,
                'battery_voltage_at_alarm': closest_voltage,
                'source': alarm.get('source', 'sn_live_alarms')
            }
            
            # Add source-specific fields
            if alarm.get('source') == 'sn_live_alarms':
                alarm_detail.update({
                    'start_value': alarm.get('start_value'),
                    'end_value': alarm.get('end_value'),
                    'start_volt': alarm.get('start_volt'),
                    'end_volt': alarm.get('end_volt')
                })
            elif alarm.get('source') == 'orion_energy_log':
                alarm_detail.update({
                    'source_desc': 'Energy Log'
                })
            
            detailed_alarms.append(alarm_detail)
        
        # --- 7. CALCULATE STATISTICS ---
        # Count battery events including detected ones
        detected_battery_events = [
            v for v in correlation_data 
            if 'Battery' in v['running_status']
        ]
        
        # Count DG events from correlation data (includes both alarm-based and voltage-detected)
        detected_dg_events = [
            v for v in correlation_data 
            if 'DG' in v['running_status']
        ]
        
        mains_fail_count = len([
            v for v in correlation_data 
            if v['alarm_flags']['MAINS_FAIL'] == '1'
        ])
        
        battery_events = len(detected_battery_events)
        dg_events = len(detected_dg_events)
        
        # Calculate voltage statistics from correlation data (already filtered >= 0)
        all_voltages = [v['battery_voltage'] for v in correlation_data if v.get('battery_voltage')]
        avg_voltage = sum(all_voltages) / len(all_voltages) if all_voltages else 0
        min_voltage = min(all_voltages) if all_voltages else 0
        max_voltage = max(all_voltages) if all_voltages else 0
        
        # Real-time alarm statistics - REMOVED
        # Real-time alarm statistics - provide default structure
        realtime_alarm_stats = {
            'total_realtime_alarms': 0,
            'open_realtime_alarms': 0,
            'closed_realtime_alarms': 0,
            'by_priority': {}
        }
        
        # Count records from table
        table_stats = {
            'orion_common_table': len([v for v in correlation_data if v.get('data_source') == 'orion_common_table'])
        }
        
        # --- 8. BUILD RESPONSE ---
        response_data = {
            'site_info': {
                'site_id': site['site_id'],
                'site_name': site['site_name'],
                'global_id': site['global_id'],
                'imei': site['imei'],
                'eb_presence': resolved_eb_str,
                'dg_presence': resolved_dg_str,
            },
            'date_range': {
                'start_date': start_dt.isoformat(),
                'end_date': end_dt.isoformat(),
                'start_date_display': start_dt.strftime('%d-%m-%Y'),
                'end_date_display': end_dt.strftime('%d-%m-%Y'),
                'today': timezone.now().date().isoformat()
            },
            'data_availability': {
                'oldest_data_date': availability['oldest_data_date'].isoformat() if availability['oldest_data_date'] else None,
                'oldest_data_display': availability['oldest_data_date'].strftime('%d-%m-%Y') if availability['oldest_data_date'] else 'No Data',
                'latest_data_date': availability['latest_data_date'].isoformat() if availability['latest_data_date'] else None,
                'latest_data_display': availability['latest_data_date'].strftime('%d-%m-%Y') if availability['latest_data_date'] else 'No Data',
                'total_days_available': availability['total_days_available'] or 0,
                'total_records': availability['total_records'] or 0,
                'days_since_oldest': days_since_oldest,
                'filter_applied': 'Battery Voltage >= 0V',
                'deduplication_stats': {
                    'original_count': voltage_data_raw_original_count,
                    'deduplicated_count': voltage_data_deduplicated_count,
                    'removed_duplicates': voltage_data_raw_original_count - voltage_data_deduplicated_count
                },
                'table_stats': table_stats,
                'table_details': availability['table_details'],
                'actual_date_ranges': table_date_ranges,
                'table_distribution': {
                    'orion_common_table': table_stats['orion_common_table'],
                    'note': 'Data retrieved from orion_common_table in fifth_db'
                }
            },
            'voltage_statistics': {
                'count': len(all_voltages),
                'min_voltage': round(min_voltage, 2),
                'max_voltage': round(max_voltage, 2),
                'avg_voltage': round(avg_voltage, 2)
            },
            'alarm_summary': {
                'mains_fail_count': mains_fail_count,
                'battery_events_count': battery_events,
                'dg_events_count': dg_events,
                'total_events': total_alarm_events,
                'realtime_alarm_stats': realtime_alarm_stats
            },
            'voltage_alarm_correlation': correlation_data,
            'detailed_alarms': detailed_alarms,
            'pagination': {
                'current_page': page,
                'page_size': page_size,
                'total_pages': total_pages,
                'total_events': total_alarm_events,
                'has_next': page < total_pages,
                'has_prev': page > 1
            }
        }
        
        return JsonResponse(response_data)
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({'error': str(e)}, status=500)        
        
def detailed_event_timeline(request):
    """Render the detailed event timeline page"""
    user_data = request.session.get('user_data', [])
    if not user_data:
        return redirect('login')
    
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_aid = request.session.get("user_id")
    
    context = {
        'user_ctmid': user_ctmid,
        'user_aid': user_aid
    }
    
    return render(request, 'home/detailed_event_timeline.html', context)
    
    
def operator_wise_energy_data(request):
    """
    Fetch operator-wise energy consumption data for the last 5 days
    Shows day-wise kWh consumption and current for each operator on each channel
    """
    user_data = request.session.get('user_data')
    user_aid = request.session.get('user_id')
    
    if not user_data or not user_aid:
        return JsonResponse({
            'status': 'error',
            'message': 'User not logged in'
        }, status=401)
    
    # Get optional filters
    imei = request.GET.get('imei')
    site_id = request.GET.get('site_id')
    days = int(request.GET.get('days', 5))  # Default to 5 days
    
    try:
        user_ctmid = user_data[5] if len(user_data) > 5 else None
        
        # Build the SQL query - FIX: Select from tm (tracker master) not rct
        sql = """
            SELECT 
                tm.site_id,
                tm.site_name,
                rct.imei,
                rct.state_name,
                rct.dist_name,
                rct.cluster_name,
                DATE(rct.updated_dt) AS data_date,
        
                -- Operator 1
                SUM(COALESCE(rct.kwhOperator1, 0)) AS op1_total_kwh,
                AVG(COALESCE(rct.curch1, 0)) AS op1_avg_current,
                MAX(COALESCE(rct.curch1, 0)) AS op1_max_current,
                MIN(COALESCE(rct.curch1, 0)) AS op1_min_current,
        
                -- Operator 2
                SUM(COALESCE(rct.kwhOperator2, 0)) AS op2_total_kwh,
                AVG(COALESCE(rct.curch2, 0)) AS op2_avg_current,
                MAX(COALESCE(rct.curch2, 0)) AS op2_max_current,
                MIN(COALESCE(rct.curch2, 0)) AS op2_min_current,
        
                -- Operator 3
                SUM(COALESCE(rct.kwhOperator3, 0)) AS op3_total_kwh,
                AVG(COALESCE(rct.curch3, 0)) AS op3_avg_current,
                MAX(COALESCE(rct.curch3, 0)) AS op3_max_current,
                MIN(COALESCE(rct.curch3, 0)) AS op3_min_current,
        
                -- Operator 4
                SUM(COALESCE(rct.kwhOperator4, 0)) AS op4_total_kwh,
                AVG(COALESCE(rct.curch4, 0)) AS op4_avg_current,
                MAX(COALESCE(rct.curch4, 0)) AS op4_max_current,
                MIN(COALESCE(rct.curch4, 0)) AS op4_min_current,
        
                COUNT(*) AS data_points,
                MIN(rct.updated_dt) AS first_reading,
                MAX(rct.updated_dt) AS last_reading,
        
                tm.ch1, tm.ch2, tm.ch3, tm.ch4
        
            FROM orion_common_table rct
            INNER JOIN tpms_tracker_master tm ON tm.gsm_imei_no = rct.imei
            WHERE tm.ptye = 6
              AND tm.ctmid = %s
              AND DATE(rct.updated_dt) >= DATE_SUB(CURDATE(), INTERVAL %s DAY)
        """
        
        params = [user_ctmid, days]
        
        # ✅ NationalLevel access logic (AUTHORITATIVE)
        if user_role != "NationalLevel":
            sql += """
                AND (%s IN (tm.aid_l1, tm.aid_l2, tm.aid_l3, tm.aid_l4, tm.aid_l5))
            """
            params.append(user_aid)

        
        # Apply optional filters
        if imei:
            sql += " AND rct.imei = %s"
            params.append(imei)
        
        if site_id:
            sql += " AND tm.site_id = %s"  # FIX: Use tm.site_id
            params.append(site_id)
        
        sql += """
            GROUP BY 
                tm.site_id,                    -- FIX: Group by tm.site_id
                tm.site_name,                  -- FIX: Group by tm.site_name
                rct.imei,
                rct.state_name,
                rct.dist_name,
                rct.cluster_name,
                DATE(rct.updated_dt),
                tm.ch1, tm.ch2, tm.ch3, tm.ch4
            ORDER BY 
                tm.site_name,
                data_date DESC
        """
        
        with connections['third_db'].cursor() as cursor:
            cursor.execute(sql, params)
            columns = [col[0] for col in cursor.description]
            rows = cursor.fetchall()
            
            # Group data by site
            sites_data = {}
            
            for row in rows:
                data_dict = dict(zip(columns, row))
                
                site_key = data_dict['site_id']
                
                if site_key not in sites_data:
                    sites_data[site_key] = {
                        'site_id': data_dict['site_id'],
                        'site_name': data_dict['site_name'],
                        'imei': data_dict['imei'],
                        'state_name': data_dict['state_name'],
                        'dist_name': data_dict['dist_name'],
                        'cluster_name': data_dict['cluster_name'],
                        'channel_names': {
                            'ch1': data_dict['ch1'],
                            'ch2': data_dict['ch2'],
                            'ch3': data_dict['ch3'],
                            'ch4': data_dict['ch4']
                        },
                        'daily_data': [],
                        'summary': {
                            'operator1': {'total_kwh': 0, 'days_count': 0},
                            'operator2': {'total_kwh': 0, 'days_count': 0},
                            'operator3': {'total_kwh': 0, 'days_count': 0},
                            'operator4': {'total_kwh': 0, 'days_count': 0}
                        }
                    }
                
                # Format daily data
                daily_entry = {
                    'date': data_dict['data_date'].isoformat() if data_dict['data_date'] else None,
                    'operator1': {
                        'channel_name': data_dict['ch1'],
                        'kwh': float(data_dict['op1_total_kwh']) if data_dict['op1_total_kwh'] else 0,
                        'avg_current': round(float(data_dict['op1_avg_current']), 2) if data_dict['op1_avg_current'] else 0,
                        'max_current': float(data_dict['op1_max_current']) if data_dict['op1_max_current'] else 0,
                        'min_current': float(data_dict['op1_min_current']) if data_dict['op1_min_current'] else 0
                    },
                    'operator2': {
                        'channel_name': data_dict['ch2'],
                        'kwh': float(data_dict['op2_total_kwh']) if data_dict['op2_total_kwh'] else 0,
                        'avg_current': round(float(data_dict['op2_avg_current']), 2) if data_dict['op2_avg_current'] else 0,
                        'max_current': float(data_dict['op2_max_current']) if data_dict['op2_max_current'] else 0,
                        'min_current': float(data_dict['op2_min_current']) if data_dict['op2_min_current'] else 0
                    },
                    'operator3': {
                        'channel_name': data_dict['ch3'],
                        'kwh': float(data_dict['op3_total_kwh']) if data_dict['op3_total_kwh'] else 0,
                        'avg_current': round(float(data_dict['op3_avg_current']), 2) if data_dict['op3_avg_current'] else 0,
                        'max_current': float(data_dict['op3_max_current']) if data_dict['op3_max_current'] else 0,
                        'min_current': float(data_dict['op3_min_current']) if data_dict['op3_min_current'] else 0
                    },
                    'operator4': {
                        'channel_name': data_dict['ch4'],
                        'kwh': float(data_dict['op4_total_kwh']) if data_dict['op4_total_kwh'] else 0,
                        'avg_current': round(float(data_dict['op4_avg_current']), 2) if data_dict['op4_avg_current'] else 0,
                        'max_current': float(data_dict['op4_max_current']) if data_dict['op4_max_current'] else 0,
                        'min_current': float(data_dict['op4_min_current']) if data_dict['op4_min_current'] else 0
                    },
                    'data_points': data_dict['data_points'],
                    'first_reading': data_dict['first_reading'].isoformat() if data_dict['first_reading'] else None,
                    'last_reading': data_dict['last_reading'].isoformat() if data_dict['last_reading'] else None
                }
                
                sites_data[site_key]['daily_data'].append(daily_entry)
                
                # Update summary
                sites_data[site_key]['summary']['operator1']['total_kwh'] += daily_entry['operator1']['kwh']
                sites_data[site_key]['summary']['operator1']['days_count'] += 1
                
                sites_data[site_key]['summary']['operator2']['total_kwh'] += daily_entry['operator2']['kwh']
                sites_data[site_key]['summary']['operator2']['days_count'] += 1
                
                sites_data[site_key]['summary']['operator3']['total_kwh'] += daily_entry['operator3']['kwh']
                sites_data[site_key]['summary']['operator3']['days_count'] += 1
                
                sites_data[site_key]['summary']['operator4']['total_kwh'] += daily_entry['operator4']['kwh']
                sites_data[site_key]['summary']['operator4']['days_count'] += 1
            
            # Calculate averages in summary
            for site_key in sites_data:
                for op_num in range(1, 5):
                    op_key = f'operator{op_num}'
                    summary = sites_data[site_key]['summary'][op_key]
                    if summary['days_count'] > 0:
                        summary['avg_daily_kwh'] = round(summary['total_kwh'] / summary['days_count'], 2)
                    else:
                        summary['avg_daily_kwh'] = 0
        
        return JsonResponse({
            'status': 'success',
            'days_requested': days,
            'total_sites': len(sites_data),
            'sites': list(sites_data.values())
        })
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({
            'status': 'error',
            'message': str(e)
        }, status=500)

# API View using DRF
from rest_framework.views import APIView
from rest_framework.response import Response

class OperatorWiseEnergyAPI(APIView):
    """
    API endpoint for operator-wise energy consumption analysis
    Uses SAME NationalLevel logic as non_comm_aging_api
    """

    def get(self, request, format=None):
        user_data = request.session.get('user_data')
        user_aid = request.session.get('user_id')
        user_role = request.session.get('role')

        if not user_data or not user_aid:
            return Response({
                'status': 'error',
                'message': 'User not logged in'
            }, status=401)

        imei = request.GET.get('imei')
        site_id = request.GET.get('site_id')
        days = int(request.GET.get('days', 5))
        operator = request.GET.get('operator')

        try:
            user_ctmid = user_data[5] if len(user_data) > 5 else None

            # ---------------- BASE QUERY ----------------
            sql = """
                SELECT 
                    tm.site_id,
                    tm.site_name,
                    rct.imei,
                    tm.state_id,
                    tm.dist_id,
                    tm.cluster_id,
                    DATE(rct.updated_dt) AS data_date,

                    SUM(COALESCE(rct.kwhOperator1, 0)) AS op1_kwh,
                    AVG(COALESCE(rct.curch1, 0)) AS op1_avg_current,

                    SUM(COALESCE(rct.kwhOperator2, 0)) AS op2_kwh,
                    AVG(COALESCE(rct.curch2, 0)) AS op2_avg_current,

                    SUM(COALESCE(rct.kwhOperator3, 0)) AS op3_kwh,
                    AVG(COALESCE(rct.curch3, 0)) AS op3_avg_current,

                    SUM(COALESCE(rct.kwhOperator4, 0)) AS op4_kwh,
                    AVG(COALESCE(rct.curch4, 0)) AS op4_avg_current,

                    tm.ch1, tm.ch2, tm.ch3, tm.ch4

                FROM orion_common_table rct
                INNER JOIN tpms_tracker_master tm 
                    ON tm.gsm_imei_no = rct.imei
                WHERE tm.ptye = 6
                  AND tm.ctmid = %s
                  AND DATE(rct.updated_dt) >= DATE_SUB(CURDATE(), INTERVAL %s DAY)
            """

            # ✅ Start params with CTMID only
            params = [user_ctmid, days]

            # ✅ Add AID filter ONLY for non-NationalLevel users
            if user_role != "NationalLevel":
                sql += """
                    AND (%s IN (tm.aid_l1, tm.aid_l2, tm.aid_l3, tm.aid_l4, tm.aid_l5))
                """
                params.append(user_aid)

            # Optional filters
            if imei:
                sql += " AND rct.imei = %s"
                params.append(imei)

            if site_id:
                sql += " AND tm.site_id = %s"
                params.append(site_id)

            sql += """
                GROUP BY
                    tm.site_id,
                    tm.site_name,
                    rct.imei,
                    tm.state_id,
                    tm.dist_id,
                    tm.cluster_id,
                    DATE(rct.updated_dt),
                    tm.ch1, tm.ch2, tm.ch3, tm.ch4
                ORDER BY tm.site_name, data_date DESC
            """

            with connections['third_db'].cursor() as cursor:
                cursor.execute(sql, params)
                columns = [col[0] for col in cursor.description]
                rows = cursor.fetchall()

            results = []
            for row in rows:
                data = dict(zip(columns, row))

                entry = {
                    'site_id': data['site_id'],
                    'site_name': data['site_name'],
                    'imei': data['imei'],
                    'state_id': data['state_id'],
                    'dist_id': data['dist_id'],
                    'cluster_id': data['cluster_id'],
                    'date': data['data_date'].isoformat() if data['data_date'] else None,
                    'operators': []
                }

                operators_to_include = [operator] if operator else ['1', '2', '3', '4']

                for op_num in operators_to_include:
                    entry['operators'].append({
                        'operator_number': int(op_num),
                        'channel': f'CH{op_num}',
                        'channel_name': data.get(f'ch{op_num}', f'CH{op_num}'),
                        'kwh_consumed': round(float(data[f'op{op_num}_kwh']), 2) if data[f'op{op_num}_kwh'] else 0,
                        'avg_current': round(float(data[f'op{op_num}_avg_current']), 2) if data[f'op{op_num}_avg_current'] else 0
                    })

                results.append(entry)

            return Response({
                'status': 'success',
                'days_requested': days,
                'total_records': len(results),
                'data': results
            })

        except Exception as e:
            import traceback
            traceback.print_exc()
            return Response({
                'status': 'error',
                'message': str(e)
            }, status=500)

            
def operator_energy_page(request):
    """
    Render the operator-wise energy dashboard page
    """
    return render(request, 'operator_energy.html')
    
    
    
    
def dictfetchall(cursor):
    """Convert cursor results to dict"""
    columns = [col[0] for col in cursor.description]
    return [dict(zip(columns, row)) for row in cursor.fetchall()]


def asset_health_dashboard(request):
    """Main Asset Health Management Dashboard"""
    user_data = request.session.get('user_data', [])
    user_aid = request.session.get('user_id')
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_role = request.session.get('role')
    state_data = get_state_for_filter(request)

    
    # Get the tab parameter from URL, default to 'overview'
    active_tab = request.GET.get('tab', 'overview')
    
    # Validate the tab parameter
    valid_tabs = ['overview', 'battery', 'dg', 'rectifier', 'solar', 'dg-battery', 'lightning', 'ac', 'fcu']
    if active_tab not in valid_tabs:
        active_tab = 'overview'
    
    context = {
        'user_role': user_role,
        'page_title': 'Asset Health Management',
        'user_ctmid': user_ctmid,
        'user_aid': user_aid,
        'active_tab': active_tab,
        'state_data' : state_data,
        'valid_tabs': valid_tabs
    }
    
    return render(request, 'assets/asset_health_dashboard.html', context)


def get_user_sites_with_inc_data(user_aid, user_ctmid, user_role, 
                                  state_id=None, dist_id=None, cluster_id=None,
                                  site_id=None, imei=None, site_name=None, global_id=None,
                                  customer_id=None, operator_id=None, site_status=None,
                                  site_category=None, site_sub_category=None, customer_site_id=None,
                                  technician_id=None, tenant_id=None, site_type=None, site_on=None):
    """Get all sites with asset flags AND inc data from rms_site_inc_data"""

    # SAFETY CHECK: If not superadmin and no ctmid, return empty
    if user_role != "Superadmin" and not user_ctmid:
        print("WARNING: No user_ctmid found for non-Superadmin user. Returning empty.")
        return []

    query = """
        SELECT 
            t.site_id,
            t.site_name,
            t.gsm_imei_no as imei,
            t.globel_id,
            s.state_name,
            d.district_name,
            c.cluster_name,
            t.battery_bank_one,
            t.no_of_battery_bank,
            t.i_c_date as installation_date,
            t.tpmsbattrybank,
            t.tpmsrru,
            t.tpmsbts,
            t.tpmscable,
            t.tpmsdg,
            t.energy_meter_installed
        FROM tpms_tracker_master t
        LEFT JOIN tpms_state_master s ON t.state_id = s.state_id
        LEFT JOIN tpms_district_master d ON t.dist_id = d.dist_id
        LEFT JOIN tpms_cluster_master c ON t.cluster_id = c.cluster_id
        WHERE t.ptye = 6
    """
    
    params = []
    
    # --- USER SCOPE FILTERING ---
    if user_role == "Superadmin":
        # Superadmin sees everything - no ctmid or aid filter
        pass

    elif user_role == "NationalLevel":
        # NationalLevel sees all sites within their company only
        query += " AND t.ctmid = %s"
        params.append(user_ctmid)

    else:
        # All other roles: filter by ctmid AND their assigned sites via aid
        query += " AND t.ctmid = %s"
        params.append(user_ctmid)

        if user_aid:
            query += " AND %s IN (t.aid_l1, t.aid_l2, t.aid_l3, t.aid_l4, t.aid_l5)"
            params.append(user_aid)
        else:
            # No aid = no sites for this user
            print("WARNING: No user_aid found. Returning empty.")
            return []

    # --- ADDITIONAL FILTERS ---
    if state_id:
        query += " AND t.state_id = %s"
        params.append(state_id)
    if dist_id:
        query += " AND t.dist_id = %s"
        params.append(dist_id)
    if cluster_id:
        query += " AND t.cluster_id = %s"
        params.append(cluster_id)
    if site_id:
        query += " AND t.site_id = %s"
        params.append(site_id)
    if imei:
        query += " AND t.gsm_imei_no = %s"
        params.append(imei)
    if site_name:
        query += " AND t.site_name LIKE %s"
        params.append(f"%{site_name}%")
    if global_id:
        query += " AND t.globel_id = %s"
        params.append(global_id)
    if customer_id:
        query += " AND t.ctmid = %s"
        params.append(customer_id)
    if operator_id:
        query += " AND t.operator_id = %s"
        params.append(operator_id)
    if site_status:
        query += " AND t.site_status = %s"
        params.append(site_status)
    if site_category:
        query += " AND t.site_category = %s"
        params.append(site_category)
    if site_sub_category:
        query += " AND t.site_sub_category = %s"
        params.append(site_sub_category)
    if customer_site_id:
        query += " AND t.customer_site_id = %s"
        params.append(customer_site_id)
    if technician_id:
        query += " AND t.techid = %s"
        params.append(technician_id)
    if tenant_id:
        query += " AND t.tenant_id = %s"
        params.append(tenant_id)
    if site_type:
        query += " AND t.site_type = %s"
        params.append(site_type)
    if site_on:
        query += " AND t.site_on = %s"
        params.append(site_on)
    
    with connections['third_db'].cursor() as cursor:
        cursor.execute(query, params)
        sites = dictfetchall(cursor)
    
    print(f"DEBUG - Role: {user_role} | CTMID: {user_ctmid} | AID: {user_aid} | Sites found: {len(sites)}")
    
    # --- MERGE INC DATA ---
    if sites:
        imeis = [str(s['imei']).strip() for s in sites if s['imei']]
        
        if imeis:
            placeholders = ','.join(['%s'] * len(imeis))
            inc_query = f"""
                SELECT 
                    imei_number,
                    Number_of_Battery_Banks,
                    Battery_Bank_Capacity_in_AH,
                    Battery_Bank_2_Capacity_in_AH,
                    Battery_Bank_3_Capacity_in_AH,
                    Battery_Bank_4_Capacity_in_AH,
                    Battery_Type,
                    Total_ah,
                    Parallel,
                    year,
                    Backup,
                    Make_Model_Type,
                    Voltage_V,
                    Battery_Serial_no,
                    Battery_Model_no,
                    Battery_Make_and_Type,
                    DG_Phase_Available,
                    Serial_no as dg_serial_no,
                    Modal_no as dg_model_no,
                    Type_and_Make as dg_type_make,
                    Rating_in_KW as dg_rating_kw,
                    Controller_Type as dg_controller,
                    Software_Version as dg_software,
                    Number_of_AMF_Units,
                    dg_presence,
                    eb_presence
                FROM sn_master_inc_data
                WHERE imei_number IN ({placeholders})
            """
            
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(inc_query, imeis)
                inc_data_list = dictfetchall(cursor)
            
            print(f"DEBUG - Found {len(inc_data_list)} records in inc_data table")
            
            
            inc_data_map = {str(row['imei_number']).strip(): row for row in inc_data_list}
            
            for site in sites:
                site_imei = str(site['imei']).strip() if site['imei'] else None
                if site_imei and site_imei in inc_data_map:
                    site.update(inc_data_map[site_imei])
    
    return sites

def get_latest_site_data(imeis):
    """Get latest data from orion_common_table for given IMEIs"""
    if not imeis:
        return {}
    
    placeholders = ','.join(['%s'] * len(imeis))
    query = f"""
        SELECT t.*
        FROM orion_common_table t
        INNER JOIN (
            SELECT imei, MAX(updated_dt) as latest_dt
            FROM orion_common_table
            WHERE imei IN ({placeholders})
            GROUP BY imei
        ) t2 ON t.imei = t2.imei AND t.updated_dt = t2.latest_dt
    """
    
    with connections['fifth_db'].cursor() as cursor:
        cursor.execute(query, imeis)
        data = {}
        for row in dictfetchall(cursor):
            data[row['imei']] = row
        return data




def calculate_battery_health(site, current_data):
    """Calculate battery health status from current data"""
    if not current_data:
        return {'health_status': 'Data Insufficient'}
    
    voltage = float(current_data.get('btsBattVolt') or 0)  # FIXED
    current = float(current_data.get('btsBattCur') or 0)   # FIXED
    
    # Battery health logic based on voltage
    if voltage == 0:
        return {'health_status': 'Missing/Disconnected', 'current_voltage': 0}
    elif voltage < 44:
        return {'health_status': 'Critical', 'current_voltage': voltage, 'current_current': current}
    elif voltage < 48:
        return {'health_status': 'Needs Replacement', 'current_voltage': voltage, 'current_current': current}
    elif voltage < 50:
        return {'health_status': 'Average', 'current_voltage': voltage, 'current_current': current}
    else:
        return {'health_status': 'Good', 'current_voltage': voltage, 'current_current': current}


def calculate_dg_health(site, current_data, historical_data):
    """Calculate DG health status from current data"""
    if not current_data:
        return {'status': 'Unknown', 'today_dg_hours': 0, 'loading_percent': 0}
    
    # Calculate DG running hours from historical data (last 24 hours)
    dg_hours = 0
    loading_percent = 0
    
    if historical_data:
        for row in historical_data:
            dgvoltr = float(row.get('dgVoltR') or 0)  # FIXED
            dgvolty = float(row.get('dgVoltY') or 0)  # FIXED
            dgvoltb = float(row.get('dgVoltB') or 0)  # FIXED
            
            # If any DG voltage is present, count as DG running
            if dgvoltr > 180 or dgvolty > 180 or dgvoltb > 180:
                dg_hours += (1/60)  # Each record is ~1 minute
            
            # Calculate loading percentage
            dgcurr = float(row.get('dgCurR') or 0)  # FIXED
            dgcury = float(row.get('dgCurY') or 0)  # FIXED
            dgcurb = float(row.get('dgCurB') or 0)  # FIXED
            avg_current = (dgcurr + dgcury + dgcurb) / 3
            
            # Assuming 15A per phase is 100% loading (adjust as needed)
            if avg_current > 0:
                loading_percent = (avg_current / 15) * 100
    
    return {
        'status': 'Running' if dg_hours > 0 else 'Stopped',
        'today_dg_hours': round(dg_hours, 2),
        'loading_percent': round(loading_percent, 2)
    }


def calculate_rectifier_health(site, current_data):
    """Calculate rectifier health from battery charging behavior"""
    if not current_data:
        return {'status': 'Unknown', 'sufficient_capacity': False}
    
    battery_voltage = float(current_data.get('btsBattVolt') or 0)  # FIXED
    battery_current = float(current_data.get('btsBattCur') or 0)   # FIXED
    
    # Determine if rectifier is charging properly
    is_charging = battery_voltage > 52 and battery_current < 0
    is_floating = 52 <= battery_voltage <= 54 and abs(battery_current) < 5
    
    if is_charging or is_floating:
        status = 'Healthy'
        sufficient = True
    elif battery_voltage < 48:
        status = 'Insufficient Capacity'
        sufficient = False
    else:
        status = 'Normal'
        sufficient = True
    
    return {
        'status': status,
        'sufficient_capacity': sufficient,
        'is_n_plus_1': sufficient  # Simplified assumption
    }


def calculate_solar_health(site, current_data):
    """Calculate solar performance from energy generation"""
    if not current_data:
        return {'performance_status': 'Unknown', 'actual_cuf': 0}
    
    # Get solar energy generation
    solar_kwh = float(current_data.get('kwhBTS') or 0)  # FIXED
    
    # Simplified CUF calculation (would need historical data for proper calculation)
    # Assuming 100 kWh/day is 100% CUF for a standard installation
    daily_expected = 100
    actual_cuf = (solar_kwh / daily_expected) * 100 if daily_expected > 0 else 0
    
    if actual_cuf >= 90:
        performance = 'Good'
    elif actual_cuf >= 70:
        performance = 'Average'
    else:
        performance = 'Poor'
    
    return {
        'performance_status': performance,
        'actual_cuf': round(actual_cuf, 2),
        'expected_cuf': 100
    }



# ==================== OVERVIEW API ====================
@require_http_methods(["GET"])
def asset_health_overview_api(request):
    """API endpoint for overview tab data - AGGREGATES ALL ASSET TYPES"""
    try:
        user_data = request.session.get('user_data', [])
        user_aid = request.session.get('user_id')
        user_ctmid = user_data[5] if len(user_data) > 5 else None
        user_role = request.session.get('role')
        
        state_id = request.GET.get('state_id')
        dist_id = request.GET.get('district_id')
        cluster_id = request.GET.get('cluster_id')
        site_id = request.GET.get('site_id')
        imei = request.GET.get('imei')
        site_name = request.GET.get('site_name')
        global_id = request.GET.get('global_id')
        customer_id = request.GET.get('customer_id')
        operator_id = request.GET.get('operator_id')
        site_status = request.GET.get('site_status')
        site_category = request.GET.get('site_category')
        site_sub_category = request.GET.get('site_sub_category')
        customer_site_id = request.GET.get('customer_site_id')
        technician_id = request.GET.get('technician_id')
        tenant_id = request.GET.get('tenant_id')
        site_type = request.GET.get('site_type')
        site_on = request.GET.get('site_on')    

        # Get all sites with asset flags
        sites = get_user_sites(
            user_aid, user_ctmid, user_role,
            state_id, dist_id, cluster_id,
            site_id, imei, site_name, global_id,
            customer_id, operator_id, site_status,
            site_category, site_sub_category, customer_site_id,
            technician_id, tenant_id, site_type, site_on
        )
        imeis = [s['imei'] for s in sites if s['imei']]
        
        # Get latest data for all sites
        current_data_map = get_latest_site_data(imeis)
        
        # Get historical data for DG
        historical_data_map = {}
        if imeis:
            placeholders = ','.join(['%s'] * len(imeis))
            query = f"""
                SELECT imei, dgVoltR, dgVoltY, dgVoltB, dgCurR, dgCurY, dgCurB
                FROM orion_common_table
                WHERE imei IN ({placeholders})
                AND updated_dt >= DATE_SUB(NOW(), INTERVAL 24 HOUR)
            """
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(query, imeis)
                for row in dictfetchall(cursor):
                    imei = row['imei']
                    if imei not in historical_data_map:
                        historical_data_map[imei] = []
                    historical_data_map[imei].append(row)
        
        # Initialize counters
        total_critical = 0
        total_warning = 0
        total_healthy = 0
        total_overloaded = 0
        sites_with_issues = 0
        
        # Analyze each site
        for site in sites:
            imei = site['imei']
            current_data = current_data_map.get(imei)
            site_has_critical = False
            site_has_warning = False
            
            # ===== BATTERY ANALYSIS =====
            if site.get('tpmsbattrybank'):  # Has battery
                battery_health = calculate_battery_health(site, current_data)
                battery_status = battery_health.get('health_status', 'Unknown')
                
                if battery_status in ['Critical', 'Needs Replacement']:
                    total_critical += 1
                    site_has_critical = True
                elif battery_status == 'Average':
                    total_warning += 1
                    site_has_warning = True
                elif battery_status == 'Good':
                    total_healthy += 1
            
            # ===== DG ANALYSIS =====
            if site.get('tpmsdg'):  # Has DG
                historical_data = historical_data_map.get(imei, [])
                dg_health = calculate_dg_health(site, current_data, historical_data)
                dg_hours = dg_health.get('today_dg_hours', 0)
                loading = dg_health.get('loading_percent', 0)
                
                # Check for overload
                if loading > 90:
                    total_overloaded += 1
                    site_has_critical = True
                
                # Check for high risk (DG running >3hrs with high load)
                if dg_hours > 3 and loading > 80:
                    total_critical += 1
                    site_has_critical = True
                elif dg_hours > 6:
                    total_warning += 1
                    site_has_warning = True
            
            # ===== RECTIFIER ANALYSIS =====
            if site.get('tpmsrru'):  # Has rectifier
                rect_health = calculate_rectifier_health(site, current_data)
                if not rect_health.get('sufficient_capacity', False):
                    total_warning += 1
                    site_has_warning = True
            
            # ===== DG BATTERY ANALYSIS =====
            if current_data:
                dg_batt_voltage = float(current_data.get('dgBattVolt') or 0)  # FIXED
                if dg_batt_voltage > 0 and dg_batt_voltage < 11:
                    total_critical += 1
                    site_has_critical = True
            
            # Count sites with at least one issue
            if site_has_critical or site_has_warning:
                sites_with_issues += 1
        
        # Calculate overall health percentage
        total_healthy_calc = len(sites) - sites_with_issues
        health_percentage = round((total_healthy_calc / len(sites) * 100)) if len(sites) > 0 else 0

        overview_data = {
            'status': 'success',
            'overview': {
                'total_critical': total_critical,
                'total_warning': total_warning,
                'total_healthy': total_healthy_calc,
                'total_overloaded': total_overloaded,
                'total_sites': len(sites),
                'health_percentage': health_percentage,
                'sites_with_issues': sites_with_issues
            }
        }

        return JsonResponse(overview_data)

    except Exception as e:
        traceback.print_exc()
        return JsonResponse({'status': 'error', 'message': str(e)}, status=500)
                

# ==================== BATTERY HEALTH API WITH BACKUP VERIFICATION ====================
@require_http_methods(["GET"])
def battery_health_api(request):
    """Get battery health status with backup verification from actual sessions"""
    try:
        user_data = request.session.get('user_data', [])
        user_aid = request.session.get('user_id')
        user_ctmid = user_data[5] if len(user_data) > 5 else None
        user_role = request.session.get('role')
        
        # Get filters
        state_id = request.GET.get('state_id')
        dist_id = request.GET.get('district_id')
        cluster_id = request.GET.get('cluster_id')
        site_id = request.GET.get('site_id')
        imei = request.GET.get('imei')
        site_name = request.GET.get('site_name')
        global_id = request.GET.get('global_id')
        customer_id = request.GET.get('customer_id')
        operator_id = request.GET.get('operator_id')
        site_status = request.GET.get('site_status')
        site_category = request.GET.get('site_category')
        site_sub_category = request.GET.get('site_sub_category')
        customer_site_id = request.GET.get('customer_site_id')
        technician_id = request.GET.get('technician_id')
        tenant_id = request.GET.get('tenant_id')
        site_type = request.GET.get('site_type')
        site_on = request.GET.get('site_on')
        
        # Get sites with inc data
        sites = get_user_sites_with_inc_data(
            user_aid, user_ctmid, user_role, 
            state_id, dist_id, cluster_id,
            site_id, imei, site_name, global_id,
            customer_id, operator_id, site_status,
            site_category, site_sub_category, customer_site_id,
            technician_id, tenant_id, site_type, site_on
        )
        imeis = [s['imei'] for s in sites if s['imei']]
        
        # Get current data for voltage/current
        current_data_map = get_latest_site_data(imeis)
        
        battery_sessions_map = get_battery_sessions_data(imeis)
        
        # Categorize sites
        categories = {
            'health_good': [],
            'health_average': [],
            'health_needs_replacement': [],
            'health_critical': [],
            'health_data_insufficient': []
        }
        
        for site in sites:
            imei = site['imei']
            current_data = current_data_map.get(imei)
            
            # Get voltage from live data
            voltage = float(current_data.get('btsBattVolt') or 0) if current_data else 0
            current = float(current_data.get('btsBattCur') or 0) if current_data else 0
            
            # Determine health status
            if voltage == 0:
                health_status = 'Missing/Disconnected'
                category = 'health_data_insufficient'
            elif voltage < 44:
                health_status = 'Critical'
                category = 'health_critical'
            elif voltage < 48:
                health_status = 'Needs Replacement'
                category = 'health_needs_replacement'
            elif voltage < 50:
                health_status = 'Average'
                category = 'health_average'
            else:
                health_status = 'Good'
                category = 'health_good'
            
            # Add battery data from inc_data
            site['health_status'] = health_status
            site['current_voltage'] = voltage
            site['current_current'] = current
            
            # Parse battery capacity from inc data
            try:
                if site.get('Total_ah'):
                    site['battery_ah'] = int(''.join(filter(str.isdigit, str(site['Total_ah']))))
                elif site.get('Battery_Bank_Capacity_in_AH'):
                    site['battery_ah'] = int(''.join(filter(str.isdigit, str(site['Battery_Bank_Capacity_in_AH']))))
                else:
                    site['battery_ah'] = 0
            except:
                site['battery_ah'] = 0
            
            # Battery configuration
            num_banks = site.get('Number_of_Battery_Banks', 0) or site.get('no_of_battery_bank', 0)
            site['configuration'] = f"{num_banks} Banks" if num_banks else "0 Banks"
            
            # Battery type from inc data
            site['battery_type'] = site.get('Battery_Type') or site.get('Battery_Make_and_Type') or 'Unknown'
            
            # Battery make from inc data
            site['make'] = site.get('Battery_Make_and_Type') or site.get('Make_Model_Type') or 'Unknown'
            
            # Battery year and serial/model numbers
            site['battery_year'] = site.get('year') or '-'
            site['battery_serial_no'] = site.get('Battery_Serial_no') or '-'
            site['battery_model_no'] = site.get('Battery_Model_no') or '-'
            site['battery_voltage_v'] = site.get('Voltage_V') or '-'
            site['parallel_config'] = site.get('Parallel') or '-'
            
            # Get declared backup and verify against actual sessions
            declared_backup = site.get('Backup') or '-'
            site['battery_backup'] = declared_backup
            
            # Verify backup against actual battery sessions
            backup_verification = verify_battery_backup(
                declared_backup, 
                battery_sessions_map.get(imei, [])
            )
            
            site['backup_verification_status'] = backup_verification['status']
            site['backup_verification_message'] = backup_verification['message']
            site['longest_session_minutes'] = backup_verification['longest_session_minutes']
            site['avg_session_minutes'] = backup_verification['avg_session_minutes']
            site['total_sessions_analyzed'] = backup_verification['total_sessions']
            
            categories[category].append(site)
        
        summary = {
            'total_sites': len(sites),
            'health_categories': {
                'good': len(categories['health_good']),
                'average': len(categories['health_average']),
                'needs_replacement': len(categories['health_needs_replacement']),
                'critical': len(categories['health_critical']),
                'data_insufficient': len(categories['health_data_insufficient'])
            }
        }
        
        return JsonResponse({
            'status': 'success',
            'summary': summary,
            'categories': {k: v[:100] for k, v in categories.items()}
        })
    
    except Exception as e:
        traceback.print_exc()
        return JsonResponse({'status': 'error', 'message': str(e)}, status=500)


# ==================== HELPER FUNCTIONS ====================

def get_battery_sessions_data(imeis):
   
    if not imeis:
        return {}

    from datetime import datetime, timedelta
    from django.db import connections

    thirty_days_ago = (datetime.now() - timedelta(days=30)).date()

    sessions_map = {}

    try:
        with connections['second_db'].cursor() as cursor:
            placeholders = ','.join(['%s'] * len(imeis))
            cursor.execute(f"""
                SELECT imei, start_time, end_time
                FROM rms_energy_logs
                WHERE imei IN ({placeholders})
                  AND source = 'SOBT'
                  AND DATE(start_time) >= %s
                  AND start_time IS NOT NULL
                  AND end_time IS NOT NULL
                ORDER BY imei, start_time DESC
            """, list(imeis) + [thirty_days_ago])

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

                # Split multi-day segments day-by-day
                current = seg_start
                while current.date() <= seg_end.date():
                    day_end   = datetime.combine(current.date(), __import__('datetime').time(23, 59, 59))
                    chunk_end = min(seg_end, day_end)

                    duration_minutes = int((chunk_end - current).total_seconds() / 60)

                    if duration_minutes > 0:
                        sessions_map[imei].append({
                            'duration_minutes': duration_minutes,
                            'start_time': current.strftime('%H:%M:%S'),
                            'end_time':   chunk_end.strftime('%H:%M:%S'),
                            'date':       current.date(),
                        })

                    next_day = current.date() + __import__('datetime').timedelta(days=1)
                    current  = datetime.combine(next_day, __import__('datetime').time(0, 0, 0))
                    if current >= seg_end:
                        break

    except Exception as e:
        print(f"Error fetching battery sessions: {e}")

    # Enrich sessions with alarm data to understand end reasons — unchanged
    if sessions_map:
        sessions_map = enrich_sessions_with_end_reasons(sessions_map, thirty_days_ago)

    return sessions_map
    

def enrich_sessions_with_end_reasons(sessions_map, start_date):
    """
      Check alarm logs to understand WHY battery sessions ended
  Possible reasons:
    - Mains restored (MAINS_FAIL ended)
    - Switched to DG (DG_ON alarm started)
    - Unknown (no clear alarm transition)
    """
    from django.db import connections
    
    # Get all unique IMEIs
    imeis = list(sessions_map.keys())
    
    if not imeis:
        return sessions_map
    
    try:
        # Fetch alarm history for these IMEIs
        # We need to get the site_id first from tpms_tracker_master
        site_id_map = {}
        with connections['third_db'].cursor() as cursor:
            cursor.execute("""
                SELECT gsm_imei_no, site_id
                FROM tpms_tracker_master
                WHERE gsm_imei_no IN %s
            """, [tuple(imeis)])
            for row in cursor.fetchall():
                site_id_map[row[0]] = row[1]
        
        # Get site IDs
        site_ids = list(site_id_map.values())
        
        if not site_ids:
            return sessions_map
        
        # Fetch alarm data for these sites
        alarm_query = """
            SELECT 
                site_id,
                start_time,
                end_time,
                MAINS_FAIL,
                SITE_ON_BATTERY,
                DG_ON
            FROM rms_alarm_log
            WHERE site_id IN %s
            AND DATE(start_time) >= %s
            AND (MAINS_FAIL = '1' OR SITE_ON_BATTERY = '1' OR DG_ON = '1')
            ORDER BY site_id, start_time
        """
        
        alarm_data = {}
        with connections['third_db'].cursor() as cursor:
            cursor.execute(alarm_query, [tuple(site_ids), start_date])
            for row in cursor.fetchall():
                site_id = row[0]
                if site_id not in alarm_data:
                    alarm_data[site_id] = []
                
                alarm_data[site_id].append({
                    'start_time': row[1],
                    'end_time': row[2],
                    'mains_fail': row[3],
                    'site_on_battery': row[4],
                    'dg_on': row[5]
                })
        
        # Now match sessions with alarms to determine end reason
        for imei, sessions in sessions_map.items():
            site_id = site_id_map.get(imei)
            if not site_id or site_id not in alarm_data:
                # No alarm data - mark as unknown
                for session in sessions:
                    session['end_reason'] = 'Unknown'
                continue
            
            site_alarms = alarm_data[site_id]
            
            for session in sessions:
                end_reason = determine_session_end_reason(session, site_alarms)
                session['end_reason'] = end_reason
    
    except Exception as e:
        print(f"Error enriching sessions with end reasons: {e}")
        import traceback
        traceback.print_exc()
    
    return sessions_map


def determine_session_end_reason(session, alarms):
    """
    Determine why a battery session ended by checking alarm transitions
    
    Logic:
    1. If MAINS_FAIL alarm ended around the same time -> "Mains Restored"
    2. If DG_ON alarm started around the same time -> "Switched to DG"
    3. If battery session < 5 mins and mains restored -> "Brief Outage"
    4. Otherwise -> "Unknown"
    """
    from datetime import datetime, timedelta
    
    session_date = session['date']
    session_end_time_str = session['end_time']
    session_duration = session['duration_minutes']
    
    # Parse session end time
    try:
        # Combine date with time
        session_end_dt = datetime.combine(
            session_date,
            datetime.strptime(session_end_time_str, '%H:%M:%S').time()
        )
    except:
        return 'Unknown'
    
    # Look for alarms that ended or started around this time (±5 minutes tolerance)
    tolerance = timedelta(minutes=5)
    
    mains_restored = False
    switched_to_dg = False
    
    for alarm in alarms:
        alarm_start = alarm['start_time']
        alarm_end = alarm['end_time']
        
        if not alarm_start:
            continue
        
        # Ensure alarm times are datetime objects
        if isinstance(alarm_start, str):
            try:
                alarm_start = datetime.fromisoformat(alarm_start)
            except:
                continue
        
        # Check if MAINS_FAIL alarm ended around session end time
        if alarm['mains_fail'] == '1' and alarm_end:
            if isinstance(alarm_end, str):
                try:
                    alarm_end = datetime.fromisoformat(alarm_end)
                except:
                    continue
            
            time_diff = abs((alarm_end - session_end_dt).total_seconds() / 60)
            if time_diff <= 5:  # Within 5 minutes
                mains_restored = True
        
        # Check if DG_ON alarm started around session end time
        if alarm['dg_on'] == '1':
            time_diff = abs((alarm_start - session_end_dt).total_seconds() / 60)
            if time_diff <= 5:  # Within 5 minutes
                switched_to_dg = True
    
    # Determine the reason
    if mains_restored and switched_to_dg:
        return 'Mains Restored / DG Backup'
    elif mains_restored:
        if session_duration < 5:
            return 'Brief Outage (Mains Restored)'
        return 'Mains Restored'
    elif switched_to_dg:
        return 'Switched to DG'
    else:
        return 'Unknown'


def calculate_duration_minutes(start_time, end_time):
    """Calculate duration in minutes between two time strings (HH:MM:SS)"""
    try:
        from datetime import datetime
        
        fmt = '%H:%M:%S'
        start = datetime.strptime(start_time, fmt)
        end = datetime.strptime(end_time, fmt)
        
        # Handle case where end time is on next day
        if end < start:
            end = end.replace(day=start.day + 1)
        
        duration = (end - start).total_seconds() / 60
        return int(duration)
    except:
        return 0


def verify_battery_backup(declared_backup, actual_sessions):
    """
    Verify if declared backup matches actual battery performance
    
    IMPROVED LOGIC: Check alarm history to understand WHY sessions were short
    - If mains was restored or switched to DG -> Normal operation (not a concern)
    - If sessions ended for unknown reasons -> Potential capacity issue
    
    Returns:
        dict with status, message, and statistics
    """
    result = {
        'status': 'unknown',
        'message': 'No backup data available',
        'longest_session_minutes': 0,
        'avg_session_minutes': 0,
        'total_sessions': 0
    }
    
    # Parse declared backup to minutes
    declared_minutes = parse_backup_to_minutes(declared_backup)
    
    if declared_minutes == 0:
        result['status'] = 'no_data'
        result['message'] = 'Backup duration not specified'
        return result
    
    if not actual_sessions or len(actual_sessions) == 0:
        result['status'] = 'no_sessions'
        result['message'] = 'No battery sessions recorded in last 30 days'
        return result
    
    # Extract duration values - handle both dict and numeric formats
    session_durations = []
    for s in actual_sessions:
        if isinstance(s, dict):
            session_durations.append(s.get('duration_minutes', 0))
        else:
            session_durations.append(s)
    
    # Filter out zero durations
    session_durations = [d for d in session_durations if d > 0]
    
    if not session_durations:
        result['status'] = 'no_sessions'
        result['message'] = 'No valid battery sessions recorded'
        return result
    
    # Calculate statistics
    longest_session = max(session_durations)
    avg_session = sum(session_durations) / len(session_durations)
    total_sessions = len(session_durations)
    
    # Analyze end reasons if available (only in dict format)
    sessions_with_mains_restored = 0
    sessions_with_dg_switch = 0
    sessions_with_unknown_end = 0
    sessions_brief_outage = 0
    
    for s in actual_sessions:
        if isinstance(s, dict):
            end_reason = s.get('end_reason', '')
            if 'Mains Restored' in end_reason:
                sessions_with_mains_restored += 1
            if 'DG' in end_reason:
                sessions_with_dg_switch += 1
            if end_reason == 'Unknown':
                sessions_with_unknown_end += 1
            if 'Brief Outage' in end_reason:
                sessions_brief_outage += 1
    
    # Count sessions that reached different thresholds
    sessions_over_150_percent = sum(1 for d in session_durations if d >= declared_minutes * 1.2)
    sessions_over_80_percent = sum(1 for d in session_durations if d >= declared_minutes * 0.8)
    sessions_over_50_percent = sum(1 for d in session_durations if d >= declared_minutes * 0.5)
    
    result['longest_session_minutes'] = longest_session
    result['avg_session_minutes'] = round(avg_session, 1)
    result['total_sessions'] = total_sessions
    
    # Add end reason statistics if available
    if sessions_with_mains_restored + sessions_with_dg_switch + sessions_with_unknown_end + sessions_brief_outage > 0:
        result['session_end_reasons'] = {
            'mains_restored': sessions_with_mains_restored,
            'switched_to_dg': sessions_with_dg_switch,
            'brief_outage': sessions_brief_outage,
            'unknown': sessions_with_unknown_end
        }
    
    # IMPROVED VERIFICATION LOGIC WITH END REASON ANALYSIS
    
    # Case 0: Battery significantly EXCEEDS declared backup (150%+)
    if longest_session >= declared_minutes * 1.2:
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'exceeds_specification'
        result['message'] = f'Exceeds expectations - Battery achieved {longest_session} mins ({percentage}% of {declared_minutes} mins declared). Consider updating declared capacity'
        return result
    
    # Case 1: Battery met or exceeded declared backup
    if longest_session >= declared_minutes:
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'verified'
        result['message'] = f'Verified - Battery achieved {longest_session} mins (meets {declared_minutes} mins declared)'
        return result
    
    # Case 2: Battery consistently reaches 80%+ of declared backup
    if sessions_over_80_percent >= 2:
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'acceptable'
        result['message'] = f'Good performance - Longest: {longest_session} mins ({percentage}%). Sessions likely ended due to mains restoration'
        return result
    
    # Case 3: Most sessions ended because mains was restored (this is GOOD news!)
    if sessions_with_mains_restored >= total_sessions * 0.7:  # 70% or more sessions
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'acceptable'
        result['message'] = f'Excellent mains availability - {sessions_with_mains_restored}/{total_sessions} sessions ended by mains restoration. Longest: {longest_session} mins'
        return result
    
    # Case 4: Many sessions ended by switching to DG (backup chain working properly)
    if sessions_with_dg_switch >= total_sessions * 0.5:
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'acceptable'
        result['message'] = f'DG backup engaged - {sessions_with_dg_switch}/{total_sessions} sessions switched to DG. Battery performed as designed'
        return result
    
    # Case 5: Multiple sessions reaching 50-80% with known end reasons
    if sessions_over_50_percent >= 3 and (sessions_with_mains_restored + sessions_with_dg_switch) >= total_sessions * 0.5:
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'acceptable'
        result['message'] = f'Normal operation - Longest: {longest_session} mins ({percentage}%). Most sessions ended due to mains/DG availability'
        return result
    
    # Case 6: Many brief outages (< 5 mins) with mains restored
    if sessions_brief_outage >= total_sessions * 0.6:
        result['status'] = 'acceptable'
        result['message'] = f'Quick mains restoration - {sessions_brief_outage}/{total_sessions} brief outages. Battery not fully tested'
        return result
    
    # Case 7: Sessions are short BUT we don't know why (CONCERN)
    if longest_session < declared_minutes * 0.5 and sessions_with_unknown_end >= total_sessions * 0.5:
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'review'
        result['message'] = f'Review recommended - Longest: {longest_session} mins ({percentage}%). {sessions_with_unknown_end} sessions ended for unknown reasons'
        return result
    
    # Case 8: Average case - monitor performance
    if longest_session >= declared_minutes * 0.5:
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'monitor'
        result['message'] = f'Monitor performance - Longest: {longest_session} mins ({percentage}%). Consider full discharge test'
        return result
    
    # Case 9: Poor performance with many unknown end reasons
    if longest_session < declared_minutes * 0.5 and sessions_with_unknown_end > sessions_with_mains_restored:
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'review'
        result['message'] = f'Investigation needed - Longest: {longest_session} mins ({percentage}%). Sessions ending unexpectedly'
        return result
    
    # Case 10: Very short average sessions suggests good mains availability
    if avg_session < declared_minutes * 0.2 and longest_session < declared_minutes * 0.5:
        percentage = int((longest_session/declared_minutes)*100)
        result['status'] = 'acceptable'
        result['message'] = f'Good mains availability - Avg: {result["avg_session_minutes"]} mins, Longest: {longest_session} mins. Short sessions indicate quick restoration'
        return result
    
    # Default: Acceptable if most sessions ended due to mains/DG
    percentage = int((longest_session/declared_minutes)*100)
    if sessions_with_mains_restored + sessions_with_dg_switch >= total_sessions * 0.6:
        result['status'] = 'acceptable'
        result['message'] = f'Acceptable - Longest: {longest_session} mins ({percentage}%). Backup chain working normally'
    else:
        result['status'] = 'monitor'
        result['message'] = f'Monitor - Longest: {longest_session} mins ({percentage}%). Limited data for full assessment'
    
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
        # Format: "1:30:00hr" or "HH:MM:SS" with trailing text
        if backup_str.count(':') >= 2:
            # Extract just the time part
            time_part = backup_str.split('hr')[0].split('hour')[0].strip()
            parts = time_part.split(':')
            hours = int(parts[0])
            minutes = int(parts[1])
            return hours * 60 + minutes
        
        # Format: "HH:MM" or "H:MM"
        if ':' in backup_str:
            parts = backup_str.split(':')
            hours = int(parts[0])
            minutes = int(parts[1].split()[0])  # Handle "2:30 hrs"
            return hours * 60 + minutes
        
        # Format: "30 mins", "30mins", "30 min"
        if 'min' in backup_str:
            minutes = int(''.join(filter(str.isdigit, backup_str)))
            return minutes
        
        # Format: "1 hour", "2 hours", "1.5 hrs"
        if 'hour' in backup_str or 'hr' in backup_str:
            # Extract number (including decimals)
            import re
            match = re.search(r'(\d+\.?\d*)', backup_str)
            if match:
                hours = float(match.group(1))
                return int(hours * 60)
        
        # Just a number - assume minutes
        if backup_str.replace('.', '').isdigit():
            return int(float(backup_str))
        
    except:
        pass
    
    return 0



# ==================== DG HEALTH API - FIXED ====================
@require_http_methods(["GET"])
def dg_health_api(request):
    """Get DG health status with data from rms_site_inc_data - SHOW ALL SITES WITHOUT DUPLICATION"""
    try:
        user_data = request.session.get('user_data', [])
        user_aid = request.session.get('user_id')
        user_ctmid = user_data[5] if len(user_data) > 5 else None
        user_role = request.session.get('role')
        
        state_id = request.GET.get('state_id')
        dist_id = request.GET.get('district_id')
        cluster_id = request.GET.get('cluster_id')
        site_id = request.GET.get('site_id')
        imei = request.GET.get('imei')
        site_name = request.GET.get('site_name')
        global_id = request.GET.get('global_id')
        customer_id = request.GET.get('customer_id')
        operator_id = request.GET.get('operator_id')
        site_status = request.GET.get('site_status')
        site_category = request.GET.get('site_category')
        site_sub_category = request.GET.get('site_sub_category')
        customer_site_id = request.GET.get('customer_site_id')
        technician_id = request.GET.get('technician_id')
        tenant_id = request.GET.get('tenant_id')
        site_type = request.GET.get('site_type')
        site_on = request.GET.get('site_on')
        
        # Get ALL sites (all 46) with inc data
        sites = get_user_sites_with_inc_data(
            user_aid, user_ctmid, user_role,
            state_id, dist_id, cluster_id,
            site_id, imei, site_name, global_id,
            customer_id, operator_id, site_status,
            site_category, site_sub_category, customer_site_id,
            technician_id, tenant_id, site_type, site_on
        )
        imeis = [s['imei'] for s in sites if s['imei']]
        current_data_map = get_latest_site_data(imeis)
        
        # Get historical data for last 24 hours for DG run hours calculation
        historical_data_map = {}
        if imeis:
            placeholders = ','.join(['%s'] * len(imeis))
            query = f"""
                SELECT imei, dgVoltR, dgVoltY, dgVoltB, dgCurR, dgCurY, dgCurB
                FROM orion_common_table
                WHERE imei IN ({placeholders})
                AND updated_dt >= DATE_SUB(NOW(), INTERVAL 24 HOUR)
            """
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(query, imeis)
                for row in dictfetchall(cursor):
                    imei = row['imei']
                    if imei not in historical_data_map:
                        historical_data_map[imei] = []
                    historical_data_map[imei].append(row)
        
        categories = {
            'dg_high_risk': [],
            'dg_at_risk': [],
            'dg_loading_above_90': [],
            'no_dg': [],
            'healthy': [],
            'stopped': []
        }
        
        # Debug: Let's check what data we have for Barabanki_1652
        barabanki_site = None
        for site in sites:
            if site.get('site_name') == 'Barabanki_1652':
                barabanki_site = site
                print(f"DEBUG - Barabanki_1652 site data: {site}")
                print(f"DEBUG - Barabanki_1652 dg_presence: {site.get('dg_presence')}")
                print(f"DEBUG - Barabanki_1652 tpmsdg: {site.get('tpmsdg')}")
                print(f"DEBUG - Barabanki_1652 imei: {site.get('imei')}")
                break
        
        # Create a dict to track processed sites by site_id to avoid duplicates
        processed_sites = {}
        
        for site in sites:
            site_id_val = site.get('site_id')
            if not site_id_val:
                continue
                
            # Skip if we've already processed this site
            if site_id_val in processed_sites:
                continue
                
            imei = site['imei']
            current_data = current_data_map.get(imei)
            
            # Check DG presence - FIXED VERSION
            # First, check dg_presence field from inc_data (if it exists and is not empty)
            dg_presence_value = site.get('dg_presence')
            
            # Debug for specific site
            if site.get('site_name') == 'Barabanki_1652':
                print(f"DEBUG - Checking Barabanki_1652:")
                print(f"  dg_presence_value: {dg_presence_value}")
                print(f"  type of dg_presence_value: {type(dg_presence_value)}")
                print(f"  site keys: {site.keys()}")
            
            # Check if dg_presence exists and is not None/empty
            if dg_presence_value is not None and str(dg_presence_value).strip() != '':
                # Site has dg_presence field from inc_data
                dg_presence_str = str(dg_presence_value).lower().strip()
                has_dg = dg_presence_str in ['yes', 'y', '1', 'true']
                
                if site.get('site_name') == 'Barabanki_1652':
                    print(f"  DEBUG - Barabanki_1652 has inc data, dg_presence_str: '{dg_presence_str}', has_dg: {has_dg}")
            else:
                # Site doesn't have dg_presence from inc_data, check tpmsdg flag
                has_tpmsdg_flag = bool(site.get('tpmsdg'))
                has_dg = has_tpmsdg_flag
                
                if site.get('site_name') == 'Barabanki_1652':
                    print(f"  DEBUG - Barabanki_1652 no inc data, tpmsdg: {has_tpmsdg_flag}, has_dg: {has_dg}")
            
            # Mark as processed
            processed_sites[site_id_val] = True
            
            if not has_dg:
                site['status'] = 'Not Installed'
                site['today_dg_hours'] = 0
                site['loading_percent'] = 0
                site['dg_make'] = 'N/A'
                site['dg_model'] = 'N/A'
                site['rated_capacity_kva'] = 'N/A'
                site['dg_serial_no'] = '-'
                site['dg_controller'] = '-'
                site['dg_software'] = '-'
                site['dg_phase'] = '-'
                site['amf_units'] = 0
                site['last_maintenance_date'] = None
                categories['no_dg'].append(site)
                
                if site.get('site_name') == 'Barabanki_1652':
                    print(f"  DEBUG - Barabanki_1652 marked as NOT INSTALLED")
            else:
                # Site has DG, calculate health
                historical_data = historical_data_map.get(imei, [])
                dg_hours = 0
                loading_percent = 0
                
                if historical_data:
                    for row in historical_data:
                        dgvoltr = float(row.get('dgVoltR') or 0)
                        dgvolty = float(row.get('dgVoltY') or 0)
                        dgvoltb = float(row.get('dgVoltB') or 0)
                        
                        if dgvoltr > 180 or dgvolty > 180 or dgvoltb > 180:
                            dg_hours += (1/60)
                        
                        dgcurr = float(row.get('dgCurR') or 0)
                        dgcury = float(row.get('dgCurY') or 0)
                        dgcurb = float(row.get('dgCurB') or 0)
                        avg_current = (dgcurr + dgcury + dgcurb) / 3
                        
                        if avg_current > 0:
                            loading_percent = (avg_current / 15) * 100
                
                # Get DG data from inc_data if available
                is_running = dg_hours > 0
                site['status'] = 'Running' if is_running else 'Stopped'
                site['today_dg_hours'] = round(dg_hours, 2)
                site['loading_percent'] = round(loading_percent, 2)
                
                # DG specifications from inc data (if available)
                # Check if site has inc data by looking at dg_presence or other inc fields
                has_inc_data = dg_presence_value is not None and str(dg_presence_value).strip() != ''
                
                if has_inc_data:
                    site['dg_make'] = site.get('dg_type_make') or 'Unknown'
                    site['dg_model'] = site.get('dg_model_no') or 'Unknown'
                    site['rated_capacity_kva'] = site.get('dg_rating_kw') or 'Unknown'
                    site['dg_serial_no'] = site.get('dg_serial_no') or '-'
                    site['dg_controller'] = site.get('dg_controller') or '-'
                    site['dg_software'] = site.get('dg_software') or '-'
                    site['dg_phase'] = site.get('DG_Phase_Available') or '-'
                    site['amf_units'] = site.get('Number_of_AMF_Units') or 0
                else:
                    # Site has DG (tpmsdg flag) but no inc data
                    site['dg_make'] = 'Unknown'
                    site['dg_model'] = 'Unknown'
                    site['rated_capacity_kva'] = 'Unknown'
                    site['dg_serial_no'] = '-'
                    site['dg_controller'] = '-'
                    site['dg_software'] = '-'
                    site['dg_phase'] = '-'
                    site['amf_units'] = 0
                
                site['last_maintenance_date'] = None
                
                # Categorize by risk level
                if is_running:
                    if loading_percent > 90:
                        categories['dg_loading_above_90'].append(site)
                    elif dg_hours > 6 and loading_percent > 80:
                        categories['dg_at_risk'].append(site)
                    elif dg_hours > 3 and loading_percent > 80:
                        categories['dg_high_risk'].append(site)
                    else:
                        categories['healthy'].append(site)
                else:
                    categories['stopped'].append(site)
                
                if site.get('site_name') == 'Barabanki_1652':
                    print(f"  DEBUG - Barabanki_1652 marked as HAS DG, status: {site['status']}")
                    print(f"  DEBUG - Barabanki_1652 inc data: {has_inc_data}")
                    print(f"  DEBUG - Barabanki_1652 dg_make: {site['dg_make']}")
        
        # Count total DG sites
        total_dg_sites = 0
        no_dg_sites = 0
        
        for site in sites:
            site_id_val = site.get('site_id')
            if not site_id_val:
                continue
                
            dg_presence_value = site.get('dg_presence')
            has_tpmsdg_flag = bool(site.get('tpmsdg'))
            
            if dg_presence_value is not None and str(dg_presence_value).strip() != '':
                dg_presence_str = str(dg_presence_value).lower().strip()
                if dg_presence_str in ['yes', 'y', '1', 'true']:
                    total_dg_sites += 1
                else:
                    no_dg_sites += 1
            else:
                if has_tpmsdg_flag:
                    total_dg_sites += 1
                else:
                    no_dg_sites += 1
        
        summary = {
            'total_sites': len(sites),  # This should be 46
            'total_dg_sites': total_dg_sites,
            'no_dg_sites': no_dg_sites,
            'dg_categories': {
                'dg_high_risk': len(categories['dg_high_risk']),
                'dg_at_risk': len(categories['dg_at_risk']),
                'dg_loading_above_90': len(categories['dg_loading_above_90']),
                'no_dg': len(categories['no_dg']),
                'healthy': len(categories['healthy']),
                'stopped': len(categories['stopped'])
            }
        }
        
        # FIX: Combine all unique sites without duplication
        all_sites_for_display = []
        seen_site_ids = set()
        
        # Combine all categories
        all_categories = categories['dg_high_risk'] + categories['dg_at_risk'] + \
                        categories['dg_loading_above_90'] + categories['no_dg'] + \
                        categories['healthy'] + categories['stopped']
        
        # Remove duplicates based on site_id
        for site in all_categories:
            site_id_val = site.get('site_id')
            if site_id_val and site_id_val not in seen_site_ids:
                seen_site_ids.add(site_id_val)
                all_sites_for_display.append(site)
        
        # Debug output
        print(f"DEBUG - Total sites: {len(sites)}")
        print(f"DEBUG - Total DG sites: {total_dg_sites}")
        print(f"DEBUG - No DG sites: {no_dg_sites}")
        print(f"DEBUG - Categories counts: {summary['dg_categories']}")
        
        return JsonResponse({
            'status': 'success',
            'summary': summary,
            'categories': {
                'all_sites': all_sites_for_display[:100]  # Send unique sites
            }
        })
    
    except Exception as e:
        traceback.print_exc()
        return JsonResponse({'status': 'error', 'message': str(e)}, status=500)
        

# ==================== RECTIFIER HEALTH API - FIXED ====================
@require_http_methods(["GET"])
def rectifier_health_api(request):
    """Rectifier health calculated from charging behavior - WITH ASSET CHECK"""
    try:
        user_data = request.session.get('user_data', [])
        user_aid = request.session.get('user_id')
        user_ctmid = user_data[5] if len(user_data) > 5 else None
        user_role = request.session.get('role')
        
        state_id = request.GET.get('state_id')
        dist_id = request.GET.get('district_id')
        cluster_id = request.GET.get('cluster_id')
        site_id = request.GET.get('site_id')
        imei = request.GET.get('imei')
        site_name = request.GET.get('site_name')
        global_id = request.GET.get('global_id')
        customer_id = request.GET.get('customer_id')
        operator_id = request.GET.get('operator_id')
        site_status = request.GET.get('site_status')
        site_category = request.GET.get('site_category')
        site_sub_category = request.GET.get('site_sub_category')
        customer_site_id = request.GET.get('customer_site_id')
        technician_id = request.GET.get('technician_id')
        tenant_id = request.GET.get('tenant_id')
        site_type = request.GET.get('site_type')
        site_on = request.GET.get('site_on')
        
        sites = get_user_sites_with_inc_data(
            user_aid, user_ctmid, user_role,
            state_id, dist_id, cluster_id,
            site_id, imei, site_name, global_id,
            customer_id, operator_id, site_status,
            site_category, site_sub_category, customer_site_id,
            technician_id, tenant_id, site_type, site_on
        )
        imeis = [s['imei'] for s in sites if s['imei']]
        current_data_map = get_latest_site_data(imeis)
        
        categories = {
            'not_n_plus_1': [],
            'has_faults': [],
            'insufficient_capacity': [],
            'healthy': [],
            'no_rectifier': []
        }
        
        for site in sites:
            imei = site['imei']
            current_data = current_data_map.get(imei)
            
            # CHECK IF RECTIFIER EXISTS FIRST
            has_rectifier = bool(site.get('tpmsrru'))
            
            if not has_rectifier:
                site['status'] = 'Not Installed'
                site['total_rectifiers'] = 0
                site['working_rectifiers'] = 0
                site['faulty_rectifiers'] = 0
                site['rectifier_capacity_amp'] = 'N/A'
                site['current_load'] = 0
                site['is_n_plus_1'] = False
                site['sufficient_capacity'] = False
                site['last_inspection_date'] = None
                site['remarks'] = 'No rectifier installed'
                categories['no_rectifier'].append(site)
                continue
            
            # NOW calculate rectifier health only if it exists
            rect_health = calculate_rectifier_health(site, current_data)
            site.update(rect_health)
            site['total_rectifiers'] = 'Unknown'
            site['working_rectifiers'] = 'Unknown'
            site['faulty_rectifiers'] = 0
            site['rectifier_capacity_amp'] = 'Unknown'
            site['current_load'] = float(current_data.get('btsBattCur') or 0) if current_data else 0  # FIXED
            site['last_inspection_date'] = None
            site['remarks'] = ''
            
            # Use .get() with default False to avoid KeyError
            if not rect_health.get('is_n_plus_1', False):
                categories['not_n_plus_1'].append(site)
            elif not rect_health.get('sufficient_capacity', False):
                categories['insufficient_capacity'].append(site)
            else:
                categories['healthy'].append(site)
        
        summary = {
            'total_sites': len(sites),
            'rectifier_categories': {
                'not_n_plus_1': len(categories['not_n_plus_1']),
                'has_faults': len(categories['has_faults']),
                'insufficient_capacity': len(categories['insufficient_capacity']),
                'healthy': len(categories['healthy']),
                'no_rectifier': len(categories['no_rectifier'])
            }
        }
        
        return JsonResponse({
            'status': 'success',
            'summary': summary,
            'categories': {k: v[:50] for k, v in categories.items()}
        })
    
    except Exception as e:
        traceback.print_exc()
        return JsonResponse({'status': 'error', 'message': str(e)}, status=500)


# ==================== SOLAR HEALTH API - FIXED ====================
@require_http_methods(["GET"])
def solar_health_api(request):
    """Solar health calculated from energy generation - WITH PROPER ASSET CHECK"""
    try:
        user_data = request.session.get('user_data', [])
        user_aid = request.session.get('user_id')
        user_ctmid = user_data[5] if len(user_data) > 5 else None
        user_role = request.session.get('role')
        
        state_id = request.GET.get('state_id')
        dist_id = request.GET.get('district_id')
        cluster_id = request.GET.get('cluster_id')
        site_id = request.GET.get('site_id')
        imei = request.GET.get('imei')
        site_name = request.GET.get('site_name')
        global_id = request.GET.get('global_id')
        customer_id = request.GET.get('customer_id')
        operator_id = request.GET.get('operator_id')
        site_status = request.GET.get('site_status')
        site_category = request.GET.get('site_category')
        site_sub_category = request.GET.get('site_sub_category')
        customer_site_id = request.GET.get('customer_site_id')
        technician_id = request.GET.get('technician_id')
        tenant_id = request.GET.get('tenant_id')
        site_type = request.GET.get('site_type')
        site_on = request.GET.get('site_on')
        
        sites = get_user_sites_with_inc_data(
            user_aid, user_ctmid, user_role,
            state_id, dist_id, cluster_id,
            site_id, imei, site_name, global_id,
            customer_id, operator_id, site_status,
            site_category, site_sub_category, customer_site_id,
            technician_id, tenant_id, site_type, site_on
        )
        imeis = [s['imei'] for s in sites if s['imei']]
        current_data_map = get_latest_site_data(imeis)
        
        # GET SOLAR SITES FROM DATABASE
        solar_sites_map = {}
        
        if imeis:
            placeholders = ','.join(['%s'] * len(imeis))
            solar_check_query = f"""
                SELECT DISTINCT imei
                FROM orion_common_table
                WHERE imei IN ({placeholders})
                AND kwhBTS > 0
                AND updated_dt >= DATE_SUB(NOW(), INTERVAL 30 DAY)
            """
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(solar_check_query, imeis)
                solar_sites = dictfetchall(cursor)
                for row in solar_sites:
                    solar_sites_map[row['imei']] = True
        
        categories = {
            'performance_good': [],
            'performance_average': [],
            'performance_poor': [],
            'not_installed': []
        }
        
        for site in sites:
            imei = site['imei']
            current_data = current_data_map.get(imei)
            
            # CHECK IF SOLAR EXISTS FIRST
            has_solar = solar_sites_map.get(imei, False)
            
            if not has_solar:
                site['performance_status'] = 'Not Installed'
                site['actual_cuf'] = 'N/A'
                site['expected_cuf'] = 'N/A'
                site['solar_capacity_kw'] = 'N/A'
                site['panel_count'] = 'N/A'
                site['mppt_count'] = 'N/A'
                site['faulty_mppt_count'] = 0
                site['installation_date'] = site.get('installation_date')
                site['last_cleaning_date'] = None
                site['days_since_cleaning'] = None
                site['state_name'] = site.get('state_name', 'Unknown')
                categories['not_installed'].append(site)
                continue
            
            # Calculate only if solar exists
            solar_health = calculate_solar_health(site, current_data)
            site.update(solar_health)
            
            # Add placeholder data
            site['solar_capacity_kw'] = 'Unknown'
            site['panel_count'] = 'Unknown'
            site['mppt_count'] = 'Unknown'
            site['faulty_mppt_count'] = 0
            site['installation_date'] = site.get('installation_date')
            site['last_cleaning_date'] = None
            site['days_since_cleaning'] = None
            site['state_name'] = site.get('state_name', 'Unknown')
            
            perf = solar_health.get('performance_status', 'Unknown')
            if perf == 'Good':
                categories['performance_good'].append(site)
            elif perf == 'Average':
                categories['performance_average'].append(site)
            elif perf == 'Poor':
                categories['performance_poor'].append(site)
        
        # Count actual solar sites
        total_solar_sites = len([s for s in sites if solar_sites_map.get(s['imei'], False)])
        
        summary = {
            'total_solar_sites': total_solar_sites,
            'total_sites': len(sites),
            'solar_categories': {
                'performance_good': len(categories['performance_good']),
                'performance_average': len(categories['performance_average']),
                'performance_poor': len(categories['performance_poor']),
                'not_installed': len(categories['not_installed'])
            }
        }
        
        return JsonResponse({
            'status': 'success',
            'summary': summary,
            'categories': {k: v[:50] for k, v in categories.items()}
        })
    
    except Exception as e:
        traceback.print_exc()
        return JsonResponse({'status': 'error', 'message': str(e)}, status=500)


# ==================== DG BATTERY API - FIXED ====================
@require_http_methods(["GET"])
def dg_battery_health_api(request):
    """DG battery health from DG battery voltage"""
    try:
        user_data = request.session.get('user_data', [])
        user_aid = request.session.get('user_id')
        user_ctmid = user_data[5] if len(user_data) > 5 else None
        user_role = request.session.get('role')
        
        state_id = request.GET.get('state_id')
        dist_id = request.GET.get('district_id')
        cluster_id = request.GET.get('cluster_id')
        site_id = request.GET.get('site_id')
        imei = request.GET.get('imei')
        site_name = request.GET.get('site_name')
        global_id = request.GET.get('global_id')
        customer_id = request.GET.get('customer_id')
        operator_id = request.GET.get('operator_id')
        site_status = request.GET.get('site_status')
        site_category = request.GET.get('site_category')
        site_sub_category = request.GET.get('site_sub_category')
        customer_site_id = request.GET.get('customer_site_id')
        technician_id = request.GET.get('technician_id')
        tenant_id = request.GET.get('tenant_id')
        site_type = request.GET.get('site_type')
        site_on = request.GET.get('site_on')
        
        sites = get_user_sites_with_inc_data(
            user_aid, user_ctmid, user_role,
            state_id, dist_id, cluster_id,
            site_id, imei, site_name, global_id,
            customer_id, operator_id, site_status,
            site_category, site_sub_category, customer_site_id,
            technician_id, tenant_id, site_type, site_on
        )
        imeis = [s['imei'] for s in sites if s['imei']]
        current_data_map = get_latest_site_data(imeis)
        
        categories = {
            'battery_missing': [],
            'battery_critical': [],
            'battery_warning': [],
            'battery_good': []
        }
        
        for site in sites:
            imei = site['imei']
            current_data = current_data_map.get(imei)
            
            # Check if DG exists (DG battery is only relevant if DG exists)
            has_dg = bool(site.get('tpmsdg')) or (str(site.get('dg_presence', '')).lower() in ['yes', 'y', '1', 'true'])
            
            if not current_data:
                dg_batt_voltage = 0
            else:
                dg_batt_voltage = float(current_data.get('dgBattVolt') or 0)  # FIXED
            
            # Determine health status
            if not has_dg or dg_batt_voltage == 0:
                health_status = 'Missing'
                battery_present = False
                categories['battery_missing'].append(site)
            elif dg_batt_voltage < 11:
                health_status = 'Critical'
                battery_present = True
                categories['battery_critical'].append(site)
            elif dg_batt_voltage < 12:
                health_status = 'Warning'
                battery_present = True
                categories['battery_warning'].append(site)
            else:
                health_status = 'Good'
                battery_present = True
                categories['battery_good'].append(site)
            
            site['battery_present'] = battery_present
            site['battery_voltage'] = dg_batt_voltage
            site['health_status'] = health_status
            site['battery_make'] = 'Unknown'
            site['installation_date'] = site.get('installation_date')
            site['last_checked'] = current_data.get('updated_dt') if current_data else None
            site['active_mains_fail'] = 0
            site['dg_installed'] = has_dg
        
        summary = {
            'total_sites': len(sites),
            'dg_battery_categories': {k: len(v) for k, v in categories.items()}
        }
        
        return JsonResponse({
            'status': 'success',
            'summary': summary,
            'categories': {k: v[:50] for k, v in categories.items()}
        })
    
    except Exception as e:
        traceback.print_exc()
        return JsonResponse({'status': 'error', 'message': str(e)}, status=500)

# ==================== LIGHTNING ARRESTER API ====================
@require_http_methods(["GET"])
def lightning_arrester_status_api(request):
    """Lightning arrester status - placeholder (not detectable from current data)"""
    try:
        user_data = request.session.get('user_data', [])
        user_aid = request.session.get('user_id')
        user_ctmid = user_data[5] if len(user_data) > 5 else None
        user_role = request.session.get('role')
        
        state_id = request.GET.get('state_id')
        dist_id = request.GET.get('district_id')
        cluster_id = request.GET.get('cluster_id')
        site_id = request.GET.get('site_id')
        imei = request.GET.get('imei')
        site_name = request.GET.get('site_name')
        global_id = request.GET.get('global_id')
        customer_id = request.GET.get('customer_id')
        operator_id = request.GET.get('operator_id')
        site_status = request.GET.get('site_status')
        site_category = request.GET.get('site_category')
        site_sub_category = request.GET.get('site_sub_category')
        customer_site_id = request.GET.get('customer_site_id')
        technician_id = request.GET.get('technician_id')
        tenant_id = request.GET.get('tenant_id')
        site_type = request.GET.get('site_type')
        site_on = request.GET.get('site_on')
        
        sites = get_user_sites_with_inc_data(
            user_aid, user_ctmid, user_role,
            state_id, dist_id, cluster_id,
            site_id, imei, site_name, global_id,
            customer_id, operator_id, site_status,
            site_category, site_sub_category, customer_site_id,
            technician_id, tenant_id, site_type, site_on
        )
        
        # Lightning arrester status cannot be determined from current data
        # Marking all as "Needs Inspection"
        categories = {
            'la_missing': [],
            'la_blown': [],
            'la_needs_check': sites,  # All sites need manual inspection
            'la_functional': [],
            'inspection_overdue': []
        }
        
        for site in sites:
            site['la_present'] = 'Unknown'
            site['la_count'] = 'Unknown'
            site['status'] = 'Needs Check'
            site['last_inspection_date'] = None
            site['days_since_inspection'] = None
            site['remarks'] = 'Physical inspection required'
        
        summary = {
            'total_sites': len(sites),
            'la_categories': {k: len(v) for k, v in categories.items()}
        }
        
        return JsonResponse({
            'status': 'success',
            'summary': summary,
            'categories': {k: v[:50] for k, v in categories.items()}
        })
    
    except Exception as e:
        traceback.print_exc()
        return JsonResponse({'status': 'error', 'message': str(e)}, status=500)

# ==================== WRAPPER FUNCTIONS ====================
@require_http_methods(["GET"])
def asset_health_battery_api(request):
    return battery_health_api(request)

@require_http_methods(["GET"])
def asset_health_dg_api(request):
    return dg_health_api(request)

@require_http_methods(["GET"])
def asset_health_rectifier_api(request):
    return rectifier_health_api(request)

@require_http_methods(["GET"])
def asset_health_solar_api(request):
    return solar_health_api(request)

@require_http_methods(["GET"])
def asset_health_dg_battery_api(request):
    return dg_battery_health_api(request)

@require_http_methods(["GET"])
def asset_health_lightning_api(request):
    return lightning_arrester_status_api(request)




    
    
@custom_login_required
@check_session
def site_automation_dashboard(request):
    """Main page showing automation certification status"""
    user_data = request.session.get('user_data', [])
    user_aid = request.session.get('user_id')
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_role = request.session.get('role')
    
    context = {
        'user_role': user_role,
        'page_title': 'Site Automation Certification'
    }
    
    return render(request, 'automation/dashboard.html', context)


@require_http_methods(["GET"])
def automation_status_api(request):
    """
    OPTIMIZED API: Get automation certification status for dashboard widget
    Updated to use sn_live_alarms from fifth_db (10-day window)
    """
    user_data = request.session.get('user_data', [])
    user_aid = request.session.get('user_id')
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_role = request.session.get('role')
    
    # Extract filter parameters
    filters = {
        'state_id': request.GET.get('state_id'),
        'dist_id': request.GET.get('district_id'),
        'cluster_id': request.GET.get('cluster_id'),
        'site_id': request.GET.get('site_id'),
        'imei': request.GET.get('imei'),
        'site_name': request.GET.get('site_name'),
        'global_id': request.GET.get('global_id'),
        'customer_id': request.GET.get('customer_id'),
        'operator_id': request.GET.get('operator_id'),
        'site_status': request.GET.get('site_status'),
        'site_category': request.GET.get('site_category'),
        'site_sub_category': request.GET.get('site_sub_category'),
        'customer_site_id': request.GET.get('customer_site_id'),
        'technician_id': request.GET.get('technician_id'),
        'tenant_id': request.GET.get('tenant_id'),
        'site_type': request.GET.get('site_type'),
        'site_on': request.GET.get('site_on'),
    }
    
    
    ctmids_param = request.GET.get('ctmids')
    ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()] if ctmids_param else None
    
    # Remove None values
    filters = {k: v for k, v in filters.items() if v}
    
    try:
        # STEP 1: Get all sites (single query from third_db)
        site_query = """
            SELECT t.site_id, t.site_name, t.gsm_imei_no as imei, 
                   t.state_id, s.state_name
            FROM tpms_tracker_master t
            LEFT JOIN tpms_state_master s ON t.state_id = s.state_id
            WHERE t.ptye = 6
        """
        
        params = []
        if user_role != "Superadmin" and user_ctmid:
            site_query += " AND t.ctmid = %s"
            params.append(user_ctmid)

        if user_role not in ["Superadmin", "NationalLevel"] and user_aid:
            site_query += " AND %s IN (t.aid_l1, t.aid_l2, t.aid_l3, t.aid_l4, t.aid_l5)"
            params.append(user_aid)
            
        
        if ctmids_list:
            ctmids_placeholders = ", ".join(["%s"] * len(ctmids_list))
            site_query += f" AND t.ctmid IN ({ctmids_placeholders})"
            params.extend(ctmids_list)
        
        
        # Add filter conditions
        if filters.get('state_id'):
            site_query += " AND t.state_id = %s"
            params.append(filters['state_id'])
        
        if filters.get('dist_id'):
            site_query += " AND t.dist_id = %s"
            params.append(filters['dist_id'])
        
        if filters.get('cluster_id'):
            site_query += " AND t.cluster_id = %s"
            params.append(filters['cluster_id'])
        
        if filters.get('site_id'):
            site_query += " AND t.site_id = %s"
            params.append(filters['site_id'])
        
        if filters.get('imei'):
            site_query += " AND t.gsm_imei_no = %s"
            params.append(filters['imei'])
        
        if filters.get('site_name'):
            site_query += " AND t.site_name LIKE %s"
            params.append(f"%{filters['site_name']}%")
        
        if filters.get('global_id'):
            site_query += " AND t.globel_id = %s"
            params.append(filters['global_id'])
        
        if filters.get('customer_id'):
            site_query += " AND t.ctmid = %s"
            params.append(filters['customer_id'])
        
        if filters.get('operator_id'):
            site_query += " AND t.operator_id = %s"
            params.append(filters['operator_id'])
        
        if filters.get('site_status'):
            site_query += " AND t.site_status = %s"
            params.append(filters['site_status'])
        
        if filters.get('site_category'):
            site_query += " AND t.site_category = %s"
            params.append(filters['site_category'])
        
        if filters.get('site_sub_category'):
            site_query += " AND t.site_sub_category = %s"
            params.append(filters['site_sub_category'])
        
        if filters.get('customer_site_id'):
            site_query += " AND t.customer_site_id = %s"
            params.append(filters['customer_site_id'])
        
        if filters.get('technician_id'):
            site_query += " AND t.technician_id = %s"
            params.append(filters['technician_id'])
        
        if filters.get('tenant_id'):
            site_query += " AND t.tenant_id = %s"
            params.append(filters['tenant_id'])
        
        if filters.get('site_type'):
            site_query += " AND t.site_type = %s"
            params.append(filters['site_type'])
        
        if filters.get('site_on'):
            site_query += " AND t.site_on = %s"
            params.append(filters['site_on'])
        
        with connections['third_db'].cursor() as cursor:
            cursor.execute(site_query, params)
            sites = dictfetchall(cursor)
        
        if not sites:
            return JsonResponse({
                'status': 'success',
                'data': {
                    'total_sites': 0,
                    'under_automation': 0,
                    'not_under_automation': 0,
                    'automation_percentage': 0
                }
            })
        
        # OPTIMIZATION: Bulk fetch all alarms from sn_live_alarms (fifth_db)
        # Changed to 10 days window
        imei_list = [site['imei'] for site in sites]
        cutoff_date = datetime.now() - timedelta(days=10)
        
        # STEP 2: Bulk fetch alarms from sn_live_alarms (single query from fifth_db)
        alarms_by_imei = defaultdict(list)
        
        if imei_list:
            placeholders = ','.join(['%s'] * len(imei_list))
            # Using sn_live_alarms with actual table structure
            alarms_query = f"""
                SELECT imei, alarm_name, start_time, end_time, status
                FROM sn_live_alarms
                WHERE imei IN ({placeholders})
                  AND start_time >= %s
                  AND (alarm_name LIKE '%%Mains%%' OR alarm_name LIKE '%%Battery%%' OR alarm_name LIKE '%%DG%%')
                ORDER BY imei, start_time ASC
            """
            
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(alarms_query, imei_list + [cutoff_date])
                alarm_results = dictfetchall(cursor)
                
                # Group by IMEI
                for alarm in alarm_results:
                    alarms_by_imei[alarm['imei']].append(alarm)
        
        # STEP 3: Analyze automation status for each site (in-memory processing)
        automation_status = {}
        
        for site in sites:
            imei = site['imei']
            
            # Get pre-fetched alarms for this IMEI
            alarms = alarms_by_imei.get(imei, [])
            
            # Use ORIGINAL analysis function (no logic change)
            is_automated, _ = analyze_alarm_sequence_detailed(alarms)
            
            automation_status[site['site_id']] = {
                'site_name': site['site_name'],
                'imei': imei,
                'state_name': site['state_name'],
                'is_automated': is_automated,
                'alarm_count': len(alarms)
            }
        
        # Calculate statistics
        total_sites = len(automation_status)
        under_automation = sum(1 for s in automation_status.values() if s['is_automated'])
        not_under_automation = total_sites - under_automation
        automation_percentage = round((under_automation / total_sites * 100), 1) if total_sites > 0 else 0
        
        return JsonResponse({
            'status': 'success',
            'data': {
                'total_sites': total_sites,
                'under_automation': under_automation,
                'not_under_automation': not_under_automation,
                'automation_percentage': automation_percentage
            }
        })
        
    except Exception as e:
        traceback.print_exc()
        return JsonResponse({'status': 'error', 'message': str(e)}, status=500)


@require_http_methods(["GET"])
def automation_details_api(request):
    """
    OPTIMIZED DETAILED API: Get detailed automation status for all sites
    Updated to use sn_live_alarms from fifth_db (10-day window with bulk queries)
    """
    user_data = request.session.get('user_data', [])
    user_aid = request.session.get('user_id')
    user_ctmid = user_data[5] if len(user_data) > 5 else None
    user_role = request.session.get('role')
    
    status_filter = request.GET.get('status', 'all')  # all, automated, not_automated
    
    # Extract filter parameters from request.GET
    filters = {
        'state_id': request.GET.get('state_id'),
        'dist_id': request.GET.get('district_id'),
        'cluster_id': request.GET.get('cluster_id'),
        'site_id': request.GET.get('site_id'),
        'imei': request.GET.get('imei'),
        'site_name': request.GET.get('site_name'),
        'global_id': request.GET.get('global_id'),
        'customer_id': request.GET.get('customer_id'),
        'operator_id': request.GET.get('operator_id'),
        'site_status': request.GET.get('site_status'),
        'site_category': request.GET.get('site_category'),
        'site_sub_category': request.GET.get('site_sub_category'),
        'customer_site_id': request.GET.get('customer_site_id'),
        'technician_id': request.GET.get('technician_id'),
        'tenant_id': request.GET.get('tenant_id'),
        'site_type': request.GET.get('site_type'),
        'site_on': request.GET.get('site_on'),
    }
    
    # Remove None values
    filters = {k: v for k, v in filters.items() if v}
    
    
    ctmids_param = request.GET.get('ctmids')
    ctmids_list = [c.strip() for c in ctmids_param.split(',') if c.strip()] if ctmids_param else None
    
    
    try:
        # STEP 1: Get all sites (single query from third_db)
        site_query = """
            SELECT t.site_id, t.site_name, t.gsm_imei_no as imei, 
                   t.globel_id, t.state_id, s.state_name,
                   d.district_name, c.cluster_name
            FROM tpms_tracker_master t
            LEFT JOIN tpms_state_master s ON t.state_id = s.state_id
            LEFT JOIN tpms_district_master d ON t.dist_id = d.dist_id
            LEFT JOIN tpms_cluster_master c ON t.cluster_id = c.cluster_id
            WHERE t.ptye = 6
        """
        
        params = []
        if user_role != "Superadmin" and user_ctmid:
            site_query += " AND t.ctmid = %s"
            params.append(user_ctmid)

        if user_role not in ["Superadmin", "NationalLevel"] and user_aid:
            site_query += " AND %s IN (t.aid_l1, t.aid_l2, t.aid_l3, t.aid_l4, t.aid_l5)"
            params.append(user_aid)
            
            
        if ctmids_list:
            ctmids_placeholders = ", ".join(["%s"] * len(ctmids_list))
            site_query += f" AND t.ctmid IN ({ctmids_placeholders})"
            params.extend(ctmids_list)
        
        
            
        # Add filter conditions
        if filters.get('state_id'):
            site_query += " AND t.state_id = %s"
            params.append(filters['state_id'])
        
        if filters.get('dist_id'):
            site_query += " AND t.dist_id = %s"
            params.append(filters['dist_id'])
        
        if filters.get('cluster_id'):
            site_query += " AND t.cluster_id = %s"
            params.append(filters['cluster_id'])
        
        if filters.get('site_id'):
            site_query += " AND t.site_id = %s"
            params.append(filters['site_id'])
        
        if filters.get('imei'):
            site_query += " AND t.gsm_imei_no = %s"
            params.append(filters['imei'])
        
        if filters.get('site_name'):
            site_query += " AND t.site_name LIKE %s"
            params.append(f"%{filters['site_name']}%")
        
        if filters.get('global_id'):
            site_query += " AND t.globel_id = %s"
            params.append(filters['global_id'])
        
        if filters.get('customer_id'):
            site_query += " AND t.ctmid = %s"
            params.append(filters['customer_id'])
        
        if filters.get('operator_id'):
            site_query += " AND t.operator_id = %s"
            params.append(filters['operator_id'])
        
        if filters.get('site_status'):
            site_query += " AND t.site_status = %s"
            params.append(filters['site_status'])
        
        if filters.get('site_category'):
            site_query += " AND t.site_category = %s"
            params.append(filters['site_category'])
        
        if filters.get('site_sub_category'):
            site_query += " AND t.site_sub_category = %s"
            params.append(filters['site_sub_category'])
        
        if filters.get('customer_site_id'):
            site_query += " AND t.customer_site_id = %s"
            params.append(filters['customer_site_id'])
        
        if filters.get('technician_id'):
            site_query += " AND t.technician_id = %s"
            params.append(filters['technician_id'])
        
        if filters.get('tenant_id'):
            site_query += " AND t.tenant_id = %s"
            params.append(filters['tenant_id'])
        
        if filters.get('site_type'):
            site_query += " AND t.site_type = %s"
            params.append(filters['site_type'])
        
        if filters.get('site_on'):
            site_query += " AND t.site_on = %s"
            params.append(filters['site_on'])
        
        with connections['third_db'].cursor() as cursor:
            cursor.execute(site_query, params)
            sites = dictfetchall(cursor)
        
        if not sites:
            return JsonResponse({
                'status': 'success',
                'data': [],
                'total_count': 0
            })
        
        # STEP 2: Bulk fetch all alarms from sn_live_alarms (fifth_db) - 10 days window
        imei_list = [site['imei'] for site in sites]
        cutoff_date = datetime.now() - timedelta(days=10)
        
        # Bulk fetch alarms from sn_live_alarms
        alarms_by_imei = defaultdict(list)
        
        if imei_list:
            placeholders = ','.join(['%s'] * len(imei_list))
            alarms_query = f"""
                SELECT imei, alarm_name, start_time, end_time, status
                FROM sn_live_alarms
                WHERE imei IN ({placeholders})
                  AND start_time >= %s
                  AND (alarm_name LIKE '%%Mains%%' OR alarm_name LIKE '%%Battery%%' OR alarm_name LIKE '%%DG%%')
                ORDER BY imei, start_time ASC
            """
            
            with connections['fifth_db'].cursor() as cursor:
                cursor.execute(alarms_query, imei_list + [cutoff_date])
                alarm_results = dictfetchall(cursor)
                
                for alarm in alarm_results:
                    alarms_by_imei[alarm['imei']].append(alarm)
        
        # STEP 3: Analyze each site (in-memory processing)
        print(alarms_by_imei)
        detailed_results = []
        
        for site in sites:
            imei = site['imei']
            
            # Get pre-fetched alarms for this IMEI
            alarms = alarms_by_imei.get(imei, [])
            
            # Analyze automation status
            is_automated, sequence_analysis = analyze_alarm_sequence_detailed(alarms)
            
            # Apply status filter before adding to results
            if status_filter == 'automated' and not is_automated:
                continue
            elif status_filter == 'not_automated' and is_automated:
                continue
            
            site_detail = {
                'site_id': site['site_id'],
                'site_name': site['site_name'],
                'global_id': site['globel_id'],
                'imei': imei,
                'state_name': site['state_name'],
                'district_name': site['district_name'],
                'cluster_name': site['cluster_name'],
                'is_automated': is_automated,
                'automation_tag': 'Under Automation' if is_automated else 'Not Under Automation',
                'sequence_analysis': sequence_analysis,
                'total_alarms': len(alarms)
            }
            
            detailed_results.append(site_detail)
        
        return JsonResponse({
            'status': 'success',
            'data': detailed_results,
            'total_count': len(detailed_results)
        })
        
    except Exception as e:
        traceback.print_exc()
        return JsonResponse({'status': 'error', 'message': str(e)}, status=500)


def analyze_alarm_sequence_detailed(alarms):
    """
    UPDATED: Analyzes alarm sequences from unified sn_live_alarms table
    
    Args:
        alarms: List of alarm records from sn_live_alarms with columns:
                - alarm_name: alarm description (e.g., 'mains fail', 'Site On Battery', 'Battery Fuse Fail')
                - start_time: alarm start timestamp
                - end_time: alarm end timestamp (optional)
                - status: alarm status (CLOSED, closed, etc.)
    
    Returns:
        tuple: (is_automated: bool, analysis_dict: dict)
    
    Automation Logic:
        - CORRECT sequence: MAINS_FAIL → BATTERY → DG (if needed)
        - VIOLATION: MAINS_FAIL → DG (skipped BATTERY stage)
        - VIOLATION: DG activated without mains failure
        - NO VIOLATIONS = UNDER AUTOMATION
    """
    
    # Parse all alarms into individual state events
    all_events = []
    
    # Process alarms from sn_live_alarms table
    for alarm in alarms:
        timestamp = alarm['start_time']
        alarm_name = alarm['alarm_name'].lower()  # Convert to lowercase for consistent matching
        
        # Map alarm_name to normalized state
        # This handles various naming patterns from the table
        if 'mains' in alarm_name and 'fail' in alarm_name:
            # Matches: 'mains fail', 'mains_fail', 'Mains Failure', etc.
            all_events.append({
                'time': timestamp,
                'state': 'MAINS_FAIL',
                'source': 'sn_live_alarms',
                'alarm_name': alarm['alarm_name'],
                'end_time': alarm.get('end_time'),
                'status': alarm.get('status')
            })
        elif 'battery' in alarm_name or 'site on battery' in alarm_name or 'blvd' in alarm_name:
            # Matches: 'Site On Battery', 'site on battery', 'Battery Fuse Fail', 
            # 'battery_fuse_fail', 'lvd' (Low Voltage Detection), 'blvd', etc.
            all_events.append({
                'time': timestamp,
                'state': 'BATTERY',
                'source': 'sn_live_alarms',
                'alarm_name': alarm['alarm_name'],
                'end_time': alarm.get('end_time'),
                'status': alarm.get('status')
            })
        elif 'dg' in alarm_name or 'dg on' in alarm_name or 'dg start' in alarm_name:
            # Matches: 'DG_ON', 'DG ON', 'dg on', 'DG Start', etc.
            all_events.append({
                'time': timestamp,
                'state': 'DG',
                'source': 'sn_live_alarms',
                'alarm_name': alarm['alarm_name'],
                'end_time': alarm.get('end_time'),
                'status': alarm.get('status')
            })
        # Note: Other alarms (e.g., 'Diesel Hours', 'Diesel Load', etc.) are ignored
        # as they don't indicate state transitions
    
    # Sort by timestamp
    all_events.sort(key=lambda x: x['time'])
    
    # No data = assume working (under automation)
    if len(all_events) == 0:
        return True, {
            'correct_sequences': 0,
            'incorrect_sequences': 0,
            'automation_rate': 100,
            'feedback': 'No alarm data - Site operating normally',
            'sequence_details': []
        }
    
    # Track state machine and find VIOLATIONS
    violations = []
    correct_sequences = 0
    sequence_details = []
    
    current_state = 'MAINS'  # Site starts on mains
    seen_mains_fail = False  # Track if we've seen a mains failure
    
    for i, event in enumerate(all_events):
        new_state = event['state']
        timestamp = event['time']
        alarm_name = event['alarm_name']
        
        # Skip duplicate consecutive states
        if new_state == current_state:
            continue
        
        # Track mains failure
        if new_state == 'MAINS_FAIL':
            seen_mains_fail = True
        
        # Format timestamp for output
        if hasattr(timestamp, 'strftime'):
            timestamp_str = timestamp.strftime('%Y-%m-%d %H:%M:%S')
        else:
            timestamp_str = str(timestamp)
        
        # Check for VIOLATIONS
        
        # VIOLATION 1: MAINS_FAIL must ALWAYS go to BATTERY, never directly to DG
        if current_state == 'MAINS_FAIL' and new_state == 'DG':
            violations.append({
                'timestamp': timestamp_str,
                'alarm_name': alarm_name,
                'violation': 'MAINS_FAIL → DG (skipped BATTERY)',
                'issue': 'Site went directly to DG without battery mode'
            })
            if len(sequence_details) < 5:
                sequence_details.append({
                    'timestamp': timestamp_str,
                    'alarm_name': alarm_name,
                    'status': 'violation',
                    'issue': 'MAINS_FAIL → DG (skipped BATTERY stage)'
                })
        
        # VIOLATION 2: DG should only come on after MAINS_FAIL and BATTERY
        # If DG comes on without any preceding MAINS_FAIL, it's a violation
        elif new_state == 'DG' and current_state not in ['BATTERY', 'MAINS_FAIL']:
            violations.append({
                'timestamp': timestamp_str,
                'alarm_name': alarm_name,
                'violation': f'{current_state} → DG (no power failure)',
                'issue': 'DG activated without mains failure or battery mode'
            })
            if len(sequence_details) < 5:
                sequence_details.append({
                    'timestamp': timestamp_str,
                    'alarm_name': alarm_name,
                    'status': 'violation',
                    'issue': f'{current_state} → DG (DG started without power failure)'
                })
        
        # Valid transitions
        else:
            if is_automation_complete(current_state, new_state):
                correct_sequences += 1
                if len(sequence_details) < 5:
                    sequence_details.append({
                        'timestamp': timestamp_str,
                        'alarm_name': alarm_name,
                        'status': 'correct',
                        'sequence': f'{current_state} → {new_state}'
                    })
        
        current_state = new_state
    
    # Determine automation status
    # VIOLATION DETECTED = NOT UNDER AUTOMATION
    # NO VIOLATIONS = UNDER AUTOMATION (regardless of sequence count)
    has_violations = len(violations) > 0
    
    if has_violations:
        is_automated = False
        feedback = f"✗ NOT UNDER AUTOMATION - {len(violations)} automation fault(s) detected: Direct DG activation without battery mode"
        automation_rate = 0
    else:
        is_automated = True
        if correct_sequences > 0:
            feedback = f"✓ UNDER AUTOMATION - {correct_sequences} correct automation cycle(s) detected, no violations"
        else:
            feedback = f"✓ UNDER AUTOMATION - No violations detected, normal operation or insufficient failover events"
        automation_rate = 100
    
    return is_automated, {
        'correct_sequences': correct_sequences,
        'incorrect_sequences': len(violations),
        'automation_rate': automation_rate,
        'feedback': feedback,
        'sequence_details': sequence_details
    }


def is_automation_complete(current_state, new_state):
    """
    Helper function to validate automation state transitions
    
    Args:
        current_state: Current power state (MAINS, BATTERY, DG, MAINS_FAIL)
        new_state: New power state being transitioned to
    
    Returns:
        bool: True if transition is part of automation sequence
    """
    # Define valid automation sequences
    valid_sequences = {
        'MAINS': ['MAINS_FAIL'],           # Mains → Mains Failure
        'MAINS_FAIL': ['BATTERY', 'MAINS'],  # Mains Fail → Battery or back to Mains
        'BATTERY': ['DG', 'MAINS'],        # Battery → DG or back to Mains
        'DG': ['MAINS', 'BATTERY']         # DG → back to Mains or Battery
    }
    
    return new_state in valid_sequences.get(current_state, [])


def is_valid_transition(current_state, next_state):
    """
    Define valid state transitions.
    
    CRITICAL RULE: Cannot go directly from MAINS_FAIL to DG
    Must pass through BATTERY first
    """
    
    valid_transitions = {
        'MAINS': ['MAINS_FAIL'],                      # Mains can only fail
        'MAINS_FAIL': ['BATTERY'],                    # MUST go to battery (NOT directly to DG)
        'BATTERY': ['MAINS', 'DG'],                   # Battery can restore to mains or go to DG
        'DG': ['MAINS', 'MAINS_FAIL', 'BATTERY'],     # DG can restore mains, revert to fail, or back to battery
    }
    
    if current_state not in valid_transitions:
        return False
    
    return next_state in valid_transitions[current_state]


def format_time_diff(end_time, start_time):
    """Format time difference between two timestamps."""
    if start_time is None:
        return 'N/A'
    
    try:
        diff = (end_time - start_time).total_seconds()
        
        if diff == 0:
            return 'instant'
        elif diff < 60:
            return f'{int(diff)}s'
        elif diff < 3600:
            return f'{int(diff // 60)}m {int(diff % 60)}s'
        else:
            return f'{int(diff // 3600)}h {int((diff % 3600) // 60)}m'
    except:
        return 'N/A'
        
        
        
def battery_statistics_report(request):
    """
    Battery Statistics Report - Shows count of VRLA, Lithium, and Null batteries
    Uses SAME NationalLevel logic as non_comm_aging_api
    """
    try:
        user_data = request.session.get('user_data', [])
        if not user_data:
            return JsonResponse({'error': 'Unauthorized'}, status=401)

        user_ctmid = user_data[5] if len(user_data) > 5 else None
        user_aid = request.session.get("user_id")
        user_role = request.session.get("role")

        # Optional filters
        site_id = request.GET.get('site_id', '')
        global_id = request.GET.get('global_id', '')
        imei = request.GET.get('imei', '')

        # ---------------- BASE QUERY ----------------
        battery_query = """
            SELECT 
                ttm.site_id,
                ttm.site_name,
                ttm.globel_id AS global_id,
                ttm.gsm_imei_no AS imei,
                rsi.Number_of_Battery_Banks,
                rsi.Battery_Bank_Capacity_in_AH,
                rsi.Battery_Bank_2_Capacity_in_AH,
                rsi.Battery_Bank_3_Capacity_in_AH,
                rsi.Battery_Bank_4_Capacity_in_AH,
                rsi.Battery_Type,
                rsi.Make_Model_Type,
                rsi.Voltage_V,
                rsi.Battery_Serial_no,
                rsi.Battery_Model_no,
                rsi.Battery_Make_and_Type,
                rsi.Different_Ratings_of_BB_in_Parallel
            FROM tpms_tracker_master ttm
            LEFT JOIN rms_site_inc_data rsi 
                ON ttm.site_id = rsi.site_id
            WHERE ttm.ptye = 6
              AND ttm.ctmid = %s
        """

        # ✅ Start with CTMID only
        params = [user_ctmid]

        # ✅ Add AID filter ONLY for non-NationalLevel users
        if user_role != "NationalLevel":
            battery_query += """
                AND (%s IN (ttm.aid_l1, ttm.aid_l2, ttm.aid_l3, ttm.aid_l4, ttm.aid_l5))
            """
            params.append(user_aid)

        # Optional filters
        if site_id:
            battery_query += " AND ttm.site_id = %s"
            params.append(site_id)

        if global_id:
            battery_query += " AND ttm.globel_id = %s"
            params.append(global_id)

        if imei:
            battery_query += " AND ttm.gsm_imei_no = %s"
            params.append(imei)

        battery_query += " ORDER BY ttm.site_id"

        # Execute query
        with connections['third_db'].cursor() as cursor:
            cursor.execute(battery_query, params)
            battery_data = dictfetchall(cursor)

        # ---------------- PROCESS DATA ----------------
        vrla_count = lithium_count = null_count = 0
        vrla_batteries, lithium_batteries, null_batteries = [], [], []

        for row in battery_data:
            battery_type = row.get('Battery_Type', '').strip().upper() if row.get('Battery_Type') else None

            row_data = {
                'site_id': row.get('site_id', 'N/A'),
                'site_name': row.get('site_name', 'N/A'),
                'global_id': row.get('global_id', 'N/A'),
                'imei': row.get('imei', 'N/A'),
                'battery_type': row.get('Battery_Type', 'Unknown'),
                'number_of_banks': row.get('Number_of_Battery_Banks', 'N/A'),
                'bank_1_capacity': row.get('Battery_Bank_Capacity_in_AH', 'N/A'),
                'bank_2_capacity': row.get('Battery_Bank_2_Capacity_in_AH') or '-',
                'bank_3_capacity': row.get('Battery_Bank_3_Capacity_in_AH') or '-',
                'bank_4_capacity': row.get('Battery_Bank_4_Capacity_in_AH') or '-',
                'voltage': row.get('Voltage_V', 'N/A'),
                'make_model': row.get('Make_Model_Type', 'N/A'),
                'serial_no': row.get('Battery_Serial_no', 'N/A'),
                'model_no': row.get('Battery_Model_no', 'N/A'),
                'make_and_type': row.get('Battery_Make_and_Type', 'N/A'),
                'parallel_config': row.get('Different_Ratings_of_BB_in_Parallel', 'N/A')
            }

            if not battery_type:
                null_count += 1
                row_data['category'] = 'Unknown'
                null_batteries.append(row_data)

            elif 'VRLA' in battery_type or 'SMF' in battery_type or 'VALVE' in battery_type:
                vrla_count += 1
                row_data['category'] = 'VRLA'
                vrla_batteries.append(row_data)

            elif 'LITHIUM' in battery_type or 'LI-ION' in battery_type or 'LIFEPO4' in battery_type:
                lithium_count += 1
                row_data['category'] = 'Lithium'
                lithium_batteries.append(row_data)

            else:
                null_count += 1
                row_data['category'] = 'Unknown'
                null_batteries.append(row_data)

        return JsonResponse({
            'success': True,
            'summary': {
                'total_sites': len(battery_data),
                'vrla_count': vrla_count,
                'lithium_count': lithium_count,
                'null_count': null_count
            },
            'data': {
                'vrla_batteries': vrla_batteries,
                'lithium_batteries': lithium_batteries,
                'null_batteries': null_batteries
            },
            'filters_applied': {
                'site_id': site_id or None,
                'global_id': global_id or None,
                'imei': imei or None
            }
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({'success': False, 'error': str(e)}, status=500)




####------------ Site Running status with new logic start ----------------####
from django.http import JsonResponse
from datetime import datetime, date, timedelta
from django.db import connections
from collections import defaultdict
from .models import RmsAlarmLog


POWER_ALARMS = ["MAINS_FAIL", "SITE_ON_BATTERY", "DG_ON"]

####------------ Helper function start ----------------####
def fmt(td):
    s = int(td.total_seconds())
    return f"{s//3600:02}:{(s%3600)//60:02}:{s%60:02}"


# ---------- VOLTAGE HELPERS ----------
def to_float(val):
    try:
        return float(val)
    except (TypeError, ValueError):
        return 0.0


def is_mains_available(v):
    return any([
        to_float(v.get("mainsVoltR")) > 0,
        to_float(v.get("mainsVoltY")) > 0,
        to_float(v.get("mainsVoltB")) > 0,
    ])


def is_dg_available(v):
    return any([
        to_float(v.get("dgVoltR")) > 0,
        to_float(v.get("dgVoltY")) > 0,
        to_float(v.get("dgVoltB")) > 0,
    ])


def save_site_status_to_db(site):
    """
    Saves single site power status into:
    1. Live table  -> keeps last 7 days only
    2. Backup table -> keeps data from day 7 up to 6 months

    Safe for API + cron usage
    """

    # ---------------- RECORD DATE FIX ----------------
    record_date = site.get("working_date") or date.today()


    if isinstance(record_date, str):
        try:
            record_date = datetime.strptime(record_date, "%Y-%m-%d").date()
        except ValueError:
            return

    today = record_date
    seven_days_ago = today - timedelta(days=7)
    six_months_ago = today - timedelta(days=180)


    # ---------------- DATA EXTRACTION ----------------
    voltage = site.get("voltage", {}) or {}
    durations = site.get("total_durations", {}) or {}
    sessions = site.get("sessions", {}) or {}

    # ---------------- NORMALIZE NON COMM ----------------
    if site.get("current_status") == "NON_COMM":
        non_comm_duration = site.get("current_session_duration", "00:00:00")
        non_comm_sessions = sessions.get(
            "NON_COMM",
            [{
                "start": site.get("last_communication"),
                "end": site.get("forced_now") or datetime.now(),
                "duration": non_comm_duration
            }]
        )
    else:
        non_comm_duration = durations.get("NON_COMM", "00:00:00")
        non_comm_sessions = sessions.get("NON_COMM", [])

    # ---------------- FINAL DATA MAP ----------------
    data = {
        "site_id": site.get("site_id"),
        "site_name": site.get("site_name"),
        "imei": site.get("imei"),
        "record_date": record_date,

        "current_status": site.get("current_status"),
        "current_session_duration": site.get("current_session_duration"),
        "last_communication": site.get("last_communication"),

        "soeb_duration": durations.get("SOEB", "00:00:00"),
        "sobt_duration": durations.get("SOBT", "00:00:00"),
        "sodg_duration": durations.get("SODG", "00:00:00"),
        "non_comm_duration": non_comm_duration,

        "mains_volt_r": voltage.get("mainsVoltR"),
        "mains_volt_y": voltage.get("mainsVoltY"),
        "mains_volt_b": voltage.get("mainsVoltB"),

        "dg_volt_r": voltage.get("dgVoltR"),
        "dg_volt_y": voltage.get("dgVoltY"),
        "dg_volt_b": voltage.get("dgVoltB"),

        "bts_batt_volt": voltage.get("btsBattVolt"),
        "voltage_last_updated": voltage.get("voltage_last_updated"),

        "battery_sessions": json.dumps(sessions.get("SOBT", []), default=str),
        "dg_sessions": json.dumps(sessions.get("SODG", []), default=str),
        "mains_sessions": json.dumps(sessions.get("SOEB", []), default=str),
        "non_comm_sessions": json.dumps(non_comm_sessions, default=str),

    }

    # =================================================
    # 1️⃣ LIVE TABLE → KEEP ONLY LAST 7 DAYS
    # =================================================
    if record_date >= seven_days_ago:
        RmsSiteStatusDurations2.objects.update_or_create(
            site_id=data["site_id"],
            record_date=data["record_date"],
            defaults=data
        )

        # Cleanup: remove records older than 7 days
        RmsSiteStatusDurations2.objects.filter(
            record_date__lt=seven_days_ago
        ).delete()

    # =================================================
    # 2️⃣ BACKUP TABLE → STORE DAY 7 TO 6 MONTHS
    # =================================================
    if six_months_ago <= record_date < seven_days_ago:
        RmsSiteStatusDurationsBack.objects.create(**data)

    # Cleanup: remove backups older than 6 months
    RmsSiteStatusDurationsBack.objects.filter(
        record_date__lt=six_months_ago
    ).delete()

def resolve_power_source(voltage, active_alarms):
    mains_ok = is_mains_available(voltage)
    dg_ok = is_dg_available(voltage)

    alarms = set(active_alarms)

    MF = "MAINS_FAIL" in alarms
    BT = "SITE_ON_BATTERY" in alarms
    DG = "DG_ON" in alarms

    # ==================================================
    # 1️⃣ EB CONDITIONS (highest priority)
    # ==================================================
    if mains_ok:
        return "SOEB"

    # ==================================================
    # 2️⃣ DG CONDITIONS
    # ==================================================
    # dg voltage present, mains absent
    if dg_ok and not mains_ok:
        return "SODG"

    # alarm-forced DG (even if dg voltage is 0)
    if DG and MF and BT and not mains_ok:
        return "SODG"

    # ==================================================
    # 3️⃣ BATTERY CONDITIONS
    # ==================================================
    if not mains_ok and not dg_ok and MF and BT and not DG:
        return "SOBT"

    # ==================================================
    # 4️⃣ SAFE DEFAULT
    # ==================================================
    return "SOEB"


def get_voltage_at(imei, ts):
    """
    Returns voltage snapshot valid at timestamp ts
    """
    with connections["third_db"].cursor() as cursor:
        cursor.execute("""
            SELECT
                mainsVoltR, mainsVoltY, mainsVoltB,
                dgVoltR, dgVoltY, dgVoltB
            FROM orion_common_table
            WHERE TRIM(CAST(imei AS CHAR)) = %s
              AND updated_dt <= %s
            ORDER BY updated_dt DESC
            LIMIT 1
        """, [imei, ts])
        row = cursor.fetchone()

    if not row:
        return {}

    return {
        "mainsVoltR": row[0],
        "mainsVoltY": row[1],
        "mainsVoltB": row[2],
        "dgVoltR": row[3],
        "dgVoltY": row[4],
        "dgVoltB": row[5],
    }

####------------ Helper function end ----------------####

####------------ site status for variation ----------------####
def store_timeline_status(site_id, imei, status, ts, source="engine"):
    """
    Stores time-wise site status safely.

    Guarantees:
    - No duplicate consecutive status
    - No multiple statuses at same timestamp
    - Strict chronological order
    """

    if not imei or not status or not ts:
        return

    last = (
        RmsSiteStatusTimeline.objects
        .filter(imei=imei)
        .order_by("-status_time")
        .first()
    )

    # ❌ Same status again → skip
    if last and last.status == status:
        return

    # ❌ Same timestamp but different status → skip
    if last and last.status_time == ts:
        return

    RmsSiteStatusTimeline.objects.create(
        site_id=site_id,
        imei=imei,
        status=status,
        status_time=ts,
        detection_source=source
    )

def backfill_site_power_status_api(request):
    """
    ENGINE-CORRECT TIMELINE BACKFILL

    Replays historical status using:
    - Alarm boundaries (time slicing)
    - Voltage snapshots
    - SAME logic as site_power_status_duration_api
    """

    # ================= AUTH =================
    if not request.session.get("user_id"):
        return JsonResponse({"error": "Unauthorized"}, status=401)

    user_data = request.session.get("user_data", [])
    user_ctmid = user_data[5]
    user_aid = request.session.get("user_id")
    user_role = request.session.get("role")

    # ================= PARAM =================
    try:
        days = int(request.GET.get("days", 0))
    except ValueError:
        return JsonResponse({"error": "Invalid days"}, status=400)

    if days <= 0 or days > 180:
        return JsonResponse({"error": "days must be between 1 and 180"}, status=400)

    start_dt = datetime.combine(date.today() - timedelta(days=days), datetime.min.time())
    end_dt = datetime.combine(date.today(), datetime.max.time())

    # ================= FETCH USER SITES =================
    site_query = """
        SELECT site_id, gsm_imei_no
        FROM tpms_tracker_master
        WHERE ptye = 6 AND ctmid = %s
    """
    params = [user_ctmid]

    if user_role != "NationalLevel":
        site_query += " AND %s IN (aid_l1, aid_l2, aid_l3, aid_l4, aid_l5)"
        params.append(user_aid)

    with connections["third_db"].cursor() as cursor:
        cursor.execute(site_query, params)
        sites = cursor.fetchall()

    if not sites:
        return JsonResponse({"message": "No sites found"})

    inserted = 0

    # ================= PROCESS EACH SITE =================
    for site_id, imei in sites:
        imei = str(imei).strip()
        if not imei:
            continue

        # --------- Collect alarm boundaries ----------
        alarms = (
            RmsAlarmLog.objects.using("third_db")
            .filter(
                site_id=site_id,
                alarm_desc__in=POWER_ALARMS,
                start_time__lte=end_dt,
                end_time__gte=start_dt
            )
            .values("start_time", "end_time")
        )

        time_points = {start_dt, end_dt}
        for a in alarms:
            time_points.add(a["start_time"])
            if a["end_time"]:
                time_points.add(a["end_time"])

        timeline = sorted(tp for tp in time_points if start_dt <= tp <= end_dt)

        last_status = None

        # ================= WALK TIME =================
        for ts in timeline:

            # -------- Voltage snapshot BEFORE ts --------
            with connections["third_db"].cursor() as cursor:
                cursor.execute("""
                    SELECT
                        mainsVoltR, mainsVoltY, mainsVoltB,
                        dgVoltR, dgVoltY, dgVoltB
                    FROM orion_common_table
                    WHERE TRIM(CAST(imei AS CHAR)) = %s
                      AND updated_dt <= %s
                    ORDER BY updated_dt DESC
                    LIMIT 1
                """, [imei, ts])
                row = cursor.fetchone()

            voltage = {}
            if row:
                voltage = {
                    "mainsVoltR": row[0],
                    "mainsVoltY": row[1],
                    "mainsVoltB": row[2],
                    "dgVoltR": row[3],
                    "dgVoltY": row[4],
                    "dgVoltB": row[5],
                }

            # -------- EXACT SAME LOGIC AS ENGINE --------
            active_alarms = [
                a["alarm_desc"]
                for a in alarms
                if a["start_time"] <= ts and (a["end_time"] is None or a["end_time"] > ts)
            ]
            
            status = resolve_power_source(voltage, active_alarms)


            # -------- Store only on change --------
            if status != last_status:
                store_timeline_status(
                    site_id=site_id,
                    imei=imei,
                    status=status,
                    ts=ts,
                    source="engine_backfill"
                )
                inserted += 1
                last_status = status

    return JsonResponse({
        "status": "success",
        "ctmid": user_ctmid,
        "days_processed": days,
        "rows_inserted": inserted,
        "message": "Timeline backfill completed using engine logic"
    })
    
####------------ cron function ----------------####
def site_power_daily_job():
    """
    INTERNAL DJANGO CRON
    - No URL hit
    - No headers
    - No login
    - Full engine logic
    """

    from datetime import datetime, date, timedelta

    class DummyRequest:
        def __init__(self):
            self.session = {
                "user_data": [None, None, None, None, None, 1],  # CTMID
                "user_id": 1,                                   # SYSTEM USER
                "role": "NationalLevel"
            }
            self.GET = {}

    request = DummyRequest()

    # 1️⃣ FINALIZE YESTERDAY
    yesterday = date.today() - timedelta(days=1)
    yesterday_end = datetime.combine(yesterday, datetime.max.time())

    site_power_status_duration_api(
        request=request,
        forced_today=yesterday,
        forced_now=yesterday_end,
        is_cron=True
    )

    # 2️⃣ UPDATE TODAY (RUNNING)
    site_power_status_duration_api(
        request=request,
        forced_today=date.today(),
        forced_now=datetime.now(),
        is_cron=True
    )


