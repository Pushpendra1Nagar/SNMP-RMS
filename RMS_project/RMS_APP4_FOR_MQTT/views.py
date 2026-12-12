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

from django.http import JsonResponse
from django.shortcuts import render
from django.utils import timezone
from django.views.decorators.csrf import csrf_exempt
from datetime import timedelta
import json
import paho.mqtt.client as mqtt
from django.db.models import Q

from .models import MqttCommandRequest, OrSettingParameter, SmverBms1DeviceLogs, MqttRecMessages

BROKER = "mqtt.shrotigroup.in"
PORT = 1883

# ============================
# HTML PAGE
# ============================
def mqtt_command_page(request):
    return render(request, "mqtt_rev.html")


# ============================
# UNIFIED SEND COMMAND (POST)
# ============================
@csrf_exempt
def send_device_command(request):
    """Unified endpoint for sending commands to different device types"""
    if request.method != "POST":
        return JsonResponse({"error": "Method not allowed"}, status=405)

    try:
        device_type = request.POST.get("device_type")
        imei = request.POST.get("imei")
        setting_key = int(request.POST.get("setting_key"))
        value = float(request.POST.get("value"))
    except Exception as e:
        return JsonResponse({"error": f"Invalid input: {str(e)}"}, status=400)

    # Device-specific configuration
    if device_type == "delta":
        payload = build_delta_payload(setting_key, value)
        topic = f"STPL/TPMS/{imei}/SUB"
        device_name = "OR"
    elif device_type == "vertiv":
        payload = build_vertiv_payload(setting_key, value)
        topic = f"STPL/TPMS/{imei}/SUB"
        device_name = "SMVER_BMS_1"
    elif device_type == "vnt":
        return JsonResponse({"error": "VNT device not yet implemented"}, status=400)
    else:
        return JsonResponse({"error": "Invalid device type"}, status=400)

    if not payload:
        return JsonResponse({"error": "Invalid setting or value"}, status=400)

    # Save command request to DEFAULT database
    command = MqttCommandRequest.objects.using('default').create(
        imei=imei,
        device_name=device_name,
        topic=topic,
        command_type="MBDEV",
        payload=json.dumps(payload),
        status="sent",
        sent_at=timezone.now(),
        next_retry_at=timezone.now() + timedelta(minutes=30)
    )

    # Publish MQTT command
    try:
        client = mqtt.Client()
        client.connect(BROKER, PORT, 60)
        client.publish(topic, json.dumps(payload))
        client.disconnect()
        
        return JsonResponse({
            "status": "success",
            "message": "Command sent successfully",
            "command_id": command.id,
            "topic": topic
        })
    except Exception as e:
        command.status = "failed"
        command.error_message = str(e)
        command.last_error_at = timezone.now()
        command.save(using='default')
        return JsonResponse({"error": f"MQTT error: {str(e)}"}, status=500)


def build_delta_payload(add, value):
    """Build payload for Delta/OR device"""
    if add in [0, 1, 2]:
        qty = int(value * 100)
    elif add in [3, 4, 5]:
        qty = int(value * 10)
    else:
        return None

    return {
        "type": "mbdev",
        "action": "command",
        "sid": 33,
        "func": 6,
        "add": add,
        "qty": qty,
        "ascii": 1,
        "enb": 1,
        "dev": "OR",
        "alarm": 1,
        "dev_id": "OR10",
        "freq": 600000
    }


def build_vertiv_payload(add, value):
    """Build payload for VERTIV/SMVER device"""
    scaling_map = {
        0: 10, 1: 10, 2: 10, 3: 10, 4: 10, 5: 10, 6: 1, 7: 1,
        8: 1000, 9: 1000, 10: 1, 11: 1, 12: 100, 13: 100,
        14: 1000, 15: 1000, 16: 1000, 17: 1, 18: 1, 19: 1, 20: 1
    }

    if add not in scaling_map:
        return None

    qty = int(value * scaling_map[add])

    return {
        "type": "mbdev",
        "action": "command",
        "sid": 2,
        "func": 6,
        "add": add,
        "qty": qty,
        "ascii": 0,
        "enb": 1,
        "dev": "SMPS",
        "alarm": 0,
        "dev_id": "SMVER_BMS_1",
        "freq": 600000
    }


# ============================
# HELPER FUNCTION FOR SAFE CONVERSION
# ============================
def safe_float(value, default=0.0):
    """Safely convert value to float"""
    try:
        return float(value) if value is not None else default
    except (ValueError, TypeError):
        return default

def safe_int(value, default=0):
    """Safely convert value to int"""
    try:
        return int(value) if value is not None else default
    except (ValueError, TypeError):
        return default


# ============================
# GET DEVICE SETTINGS WITH RAW VALUES
# ============================
def get_device_settings(request):
    """Fetch current settings for a device based on type"""
    if request.method != "GET":
        return JsonResponse({"error": "GET only"}, status=405)
    
    imei = request.GET.get("imei")
    device_type = request.GET.get("device_type")
    
    if not imei or not device_type:
        return JsonResponse({"error": "IMEI and device_type required"}, status=400)
    
    try:
        if device_type == "delta":
            settings = OrSettingParameter.objects.using('third_db').filter(imei=imei).order_by('-id').first()
            
            if settings:
                data = {
                    'imei': settings.imei,
                    'device_name': settings.device_name,
                    'settings': {
                        'Battery LVD Trip': f"{safe_float(settings.Battery_LVD_Trip_Setting):.2f} V",
                        'Load LVD Trip': f"{safe_float(settings.Load_LVD_Trip_Setting):.2f} V",
                        'Battery Low Alarm': f"{safe_float(settings.Battery_Low_alarm_setting):.2f} V",
                        'VRLA AH': f"{safe_float(settings.VRLA_AH_Setting):.1f} AH",
                        'VRLA Charging Current': f"{safe_float(settings.VRLA_charging_current_setting):.1f} A",
                        'LIB Charging Current': f"{safe_float(settings.Each_LIB_charging_current_setting):.1f} A"
                    },
                    'raw_values': {
                        '0': safe_float(settings.Battery_LVD_Trip_Setting),
                        '1': safe_float(settings.Load_LVD_Trip_Setting),
                        '2': safe_float(settings.Battery_Low_alarm_setting),
                        '3': safe_float(settings.VRLA_AH_Setting),
                        '4': safe_float(settings.VRLA_charging_current_setting),
                        '5': safe_float(settings.Each_LIB_charging_current_setting)
                    },
                    'created_at': settings.created_at.isoformat(),
                    'status': settings.status
                }
            else:
                data = None
                
        elif device_type == "vertiv":
            settings = SmverBms1DeviceLogs.objects.using('third_db').filter(imei=imei).order_by('-id').first()
            
            if settings:
                data = {
                    'imei': settings.imei,
                    'device_name': settings.device_name,
                    'settings': {
                        'Battery LVD Trip': f"{safe_float(settings.Battery_LVD_Trip_Voltage):.1f} V",
                        'Load LVD Trip': f"{safe_float(settings.Load_LVD_Trip_Voltage):.1f} V",
                        'BLVD Reconnect': f"{safe_float(settings.BLVD_Reconnect_Voltage):.1f} V",
                        'LLVD Reconnect': f"{safe_float(settings.LLVD_Reconnect_Voltage):.1f} V",
                        'DC Low Voltage': f"{safe_float(settings.DC_Low_Voltage):.1f} V",
                        'DC High Voltage': f"{safe_float(settings.DC_High_Voltage):.1f} V",
                        'Battery Type': str(settings.Battery_Type or '1'),
                        'Capacity': f"{safe_int(settings.Battery_Capacity)} AH",
                        'Charging Limit': f"{safe_float(settings.Battery_Charging_Limit_in_perc_of_AH):.3f}",
                        'Over Charge Limit': f"{safe_float(settings.Battery_Over_Charging_Limit_in_perc_of_AH):.3f}",
                        'Temp Comp Base': f"{safe_int(settings.Temperature_Compensation_Base_Temperature)} °C",
                        'Temp Comp Coeff': f"{safe_int(settings.Temperature_Compensation_Coefficient)}",
                        'Float Voltage': f"{safe_float(settings.Float_Voltage):.2f} V",
                        'Boost Voltage': f"{safe_float(settings.Boost_Voltage):.2f} V",
                        'Boost Capacity': f"{safe_float(settings.Boost_Battery_Capacity_in_perc):.3f}",
                        'Boost Start Amp': f"{safe_float(settings.Boost_Start_Amp_in_perc_of_Batt_AH):.3f}",
                        'Boost Stop Amp': f"{safe_float(settings.Boost_Stop_Amp_perc_of_Batt_AH):.3f}",
                        'Boost Stop Min': f"{safe_int(settings.Boost_Stop_Min_Duration)} min",
                        'Boost Max': f"{safe_int(settings.Boost_Max_Duration)} min",
                        'Equalize Duration': f"{safe_int(settings.Equalize_duration)} min",
                        'Equalize Interval': f"{safe_int(settings.Equalize_Interval)} min"
                    },
                    'raw_values': {
                        '0': safe_float(settings.Battery_LVD_Trip_Voltage),
                        '1': safe_float(settings.Load_LVD_Trip_Voltage),
                        '2': safe_float(settings.BLVD_Reconnect_Voltage),
                        '3': safe_float(settings.LLVD_Reconnect_Voltage),
                        '4': safe_float(settings.DC_Low_Voltage),
                        '5': safe_float(settings.DC_High_Voltage),
                        '6': str(settings.Battery_Type or '1'),
                        '7': safe_int(settings.Battery_Capacity),
                        '8': safe_float(settings.Battery_Charging_Limit_in_perc_of_AH),
                        '9': safe_float(settings.Battery_Over_Charging_Limit_in_perc_of_AH),
                        '10': safe_int(settings.Temperature_Compensation_Base_Temperature),
                        '11': safe_int(settings.Temperature_Compensation_Coefficient),
                        '12': safe_float(settings.Float_Voltage),
                        '13': safe_float(settings.Boost_Voltage),
                        '14': safe_float(settings.Boost_Battery_Capacity_in_perc),
                        '15': safe_float(settings.Boost_Start_Amp_in_perc_of_Batt_AH),
                        '16': safe_float(settings.Boost_Stop_Amp_perc_of_Batt_AH),
                        '17': safe_int(settings.Boost_Stop_Min_Duration),
                        '18': safe_int(settings.Boost_Max_Duration),
                        '19': safe_int(settings.Equalize_duration),
                        '20': safe_int(settings.Equalize_Interval)
                    },
                    'created_at': settings.created_dt.isoformat(),
                    'status': settings.status
                }
            else:
                data = None
        else:
            return JsonResponse({"error": "Invalid device type"}, status=400)
        
        return JsonResponse({'status': 'success', 'settings': data})
        
    except Exception as e:
        import traceback
        return JsonResponse({
            'status': 'error',
            'error': str(e),
            'traceback': traceback.format_exc()
        }, status=500)


# ============================
# GET ALL MQTT MESSAGES (EXCLUDING ALARM)
# ============================
def get_all_mqtt_messages(request):
    """Get all MQTT messages excluding ALARM topic"""
    if request.method != "GET":
        return JsonResponse({"error": "GET only"}, status=405)
    
    imei = request.GET.get("imei")
    limit = int(request.GET.get("limit", 50))
    
    if not imei:
        return JsonResponse({"error": "IMEI required"}, status=400)
    
    try:
        # Fetch messages excluding ALARM topic
        messages = MqttRecMessages.objects.using('third_db').filter(
            imei=imei
        ).exclude(
            topic="ALARM"
        ).order_by('-created_at')[:limit]
        
        messages_data = []
        for msg in messages:
            try:
                # Parse rec_payload if it's JSON string
                payload_data = None
                if msg.rec_payload:
                    try:
                        payload_data = json.loads(msg.rec_payload) if isinstance(msg.rec_payload, str) else msg.rec_payload
                    except:
                        payload_data = {"raw": str(msg.rec_payload)}
                
                messages_data.append({
                    'id': msg.id,
                    'topic': msg.topic,
                    'device': msg.device,
                    'imei': msg.imei,
                    'rec_topic': msg.rec_topic,
                    'payload': payload_data,
                    'vin': safe_float(msg.vin),
                    'vbat': safe_float(msg.vbat),
                    'sig': msg.sig,
                    'tpms': getattr(msg, 'tpms', None),
                    'iams': getattr(msg, 'iams', None),
                    'source_dt': msg.source_dt.isoformat() if msg.source_dt else None,
                    'created_at': msg.created_at.isoformat(),
                    'status': msg.status
                })
            except Exception as e:
                print(f"Error processing message {msg.id}: {e}")
                continue
        
        return JsonResponse({
            'status': 'success',
            'messages': messages_data,
            'count': len(messages_data),
            'imei': imei
        })
        
    except Exception as e:
        import traceback
        return JsonResponse({
            'status': 'error',
            'error': str(e),
            'traceback': traceback.format_exc()
        }, status=500)


# ============================
# GET COMMAND STATUS
# ============================
def get_command_status(request):
    """Get status of recent commands for a device"""
    if request.method != "GET":
        return JsonResponse({"error": "GET only"}, status=405)
    
    imei = request.GET.get("imei")
    if not imei:
        return JsonResponse({"error": "IMEI required"}, status=400)
    
    try:
        # Get commands from last 24 hours (DEFAULT database)
        recent_commands = MqttCommandRequest.objects.using('default').filter(
            imei=imei,
            created_at__gte=timezone.now() - timedelta(hours=24)
        ).order_by('-created_at')[:20]
        
        commands_data = []
        for cmd in recent_commands:
            # Check for ACK using 'topic' field = 'MQRECV' in mqtt_rec_messages
            ack_message = None
            if cmd.sent_at:
                # Look for MQRECV messages within 5 minutes after command sent
                ack_message = MqttRecMessages.objects.using('third_db').filter(
                    imei=imei,
                    topic="MQRECV",
                    created_at__gte=cmd.sent_at,
                    created_at__lte=cmd.sent_at + timedelta(minutes=5)
                ).order_by('-created_at').first()
            
            # Update command status if ACK found and not already marked
            if ack_message and not cmd.ack_received:
                cmd.ack_received = True
                cmd.ack_received_at = ack_message.created_at
                cmd.status = "acknowledged"
                cmd.save(using='default')
            
            # Check if needs retry (30 min passed without ACK)
            needs_retry = False
            if cmd.status == "sent" and not ack_message:
                if cmd.sent_at and timezone.now() > cmd.sent_at + timedelta(minutes=30):
                    needs_retry = True
            
            commands_data.append({
                'id': cmd.id,
                'command_type': cmd.command_type,
                'status': cmd.status,
                'payload': json.loads(cmd.payload) if cmd.payload else {},
                'sent_at': cmd.sent_at.isoformat() if cmd.sent_at else None,
                'ack_received': cmd.ack_received,
                'ack_received_at': cmd.ack_received_at.isoformat() if cmd.ack_received_at else None,
                'ack_payload': json.loads(ack_message.rec_payload) if ack_message and ack_message.rec_payload else None,
                'needs_retry': needs_retry,
                'retry_count': cmd.retry_count,
                'error_message': cmd.error_message
            })
        
        return JsonResponse({
            'status': 'success',
            'commands': commands_data,
            'count': len(commands_data)
        })
        
    except Exception as e:
        import traceback
        return JsonResponse({
            'status': 'error',
            'error': str(e),
            'traceback': traceback.format_exc(),
            'commands': [],
            'count': 0
        }, status=500)


# ============================
# GET DEVICE STATUS
# ============================
def get_device_status(request):
    """Fetch latest status and history for a device"""
    if request.method != "GET":
        return JsonResponse({"error": "GET only"}, status=405)
    
    imei = request.GET.get("imei")
    if not imei:
        return JsonResponse({"error": "IMEI required"}, status=400)
    
    try:
        # Fetch from third_db
        latest = MqttRecMessages.objects.using('third_db').filter(imei=imei).order_by('-created_at').first()
        history = MqttRecMessages.objects.using('third_db').filter(
            imei=imei,
            created_at__gte=timezone.now() - timedelta(minutes=10)
        ).order_by('-created_at')[:10]
        
        latest_data = None
        if latest:
            latest_data = {
                'id': latest.id,
                'imei': latest.imei,
                'device': latest.device,
                'topic': latest.topic,
                'vin': safe_float(latest.vin),
                'vbat': safe_float(latest.vbat),
                'sig': latest.sig,
                'source_dt': latest.source_dt.isoformat() if latest.source_dt else None,
                'created_at': latest.created_at.isoformat(),
                'status': latest.status
            }
        
        history_data = [
            {
                'id': msg.id,
                'imei': msg.imei,
                'device': msg.device,
                'topic': msg.topic,
                'vin': safe_float(msg.vin),
                'vbat': safe_float(msg.vbat),
                'sig': msg.sig,
                'source_dt': msg.source_dt.isoformat() if msg.source_dt else None,
                'created_at': msg.created_at.isoformat(),
                'status': msg.status
            }
            for msg in history
        ]
        
        return JsonResponse({
            'status': 'success',
            'latest': latest_data,
            'history': history_data,
            'count': len(history_data)
        })
        
    except Exception as e:
        return JsonResponse({'error': str(e)}, status=500)


# ============================
# RETRY FAILED COMMAND
# ============================
@csrf_exempt
def retry_command(request):
    """Manually retry a failed command"""
    if request.method != "POST":
        return JsonResponse({"error": "Method not allowed"}, status=405)
    
    try:
        command_id = request.POST.get("command_id")
        command = MqttCommandRequest.objects.using('default').get(id=command_id)
        
        # Check max retry limit
        if command.retry_count >= 3:
            return JsonResponse({"error": "Maximum retry limit reached"}, status=400)
        
        # Update retry count
        command.retry_count += 1
        command.status = "sent"
        command.sent_at = timezone.now()
        command.next_retry_at = timezone.now() + timedelta(minutes=30)
        command.ack_received = False
        command.ack_received_at = None
        command.save(using='default')
        
        # Republish MQTT command
        client = mqtt.Client()
        client.connect(BROKER, PORT, 60)
        client.publish(command.topic, command.payload)
        client.disconnect()
        
        return JsonResponse({
            "status": "success",
            "message": f"Command retried successfully (Attempt {command.retry_count}/3)"
        })
        
    except MqttCommandRequest.DoesNotExist:
        return JsonResponse({"error": "Command not found"}, status=404)
    except Exception as e:
        return JsonResponse({"error": str(e)}, status=500)
        
        
        
        
        
def dashboard_snmp(request):
    return render(request,'snmp/live_alarms.html')


def parameters_snmp(request):
    return render(request,'snmp/parameters.html')
def live_dashboad(request):
    return render(request,'snmp/live_dashboad.html')
    
from django.http import JsonResponse
from django.db import connections

def dashboard_api(request):
    try:
        conn = connections['fifth_db']  # or your DB name
        cursor = conn.cursor()

        # LIVE ALARMS
        cursor.execute("SELECT * FROM live_alarms ORDER BY start_time DESC LIMIT 500")
        columns = [col[0] for col in cursor.description]
        live_alarms = [dict(zip(columns, row)) for row in cursor.fetchall()]

        # SMPS SPS
        cursor.execute("SELECT * FROM orion_smps_sps_alarms ORDER BY id DESC LIMIT 1")
        columns = [col[0] for col in cursor.description]
        smps_sps = dict(zip(columns, cursor.fetchone() or []))

        # IPMS
        cursor.execute("SELECT * FROM orion_ipms_alarms ORDER BY id DESC LIMIT 1")
        columns = [col[0] for col in cursor.description]
        ipms = dict(zip(columns, cursor.fetchone() or []))

        # LIB
        cursor.execute("SELECT * FROM orion_lib_alarms ORDER BY id DESC LIMIT 1")
        columns = [col[0] for col in cursor.description]
        lib = dict(zip(columns, cursor.fetchone() or []))

        # SMPS LIB
        cursor.execute("SELECT * FROM orion_smps_lib_alarms ORDER BY id DESC LIMIT 1")
        columns = [col[0] for col in cursor.description]
        smps_lib = dict(zip(columns, cursor.fetchone() or []))

        # UNKNOWN
        cursor.execute("SELECT * FROM unknown_alarms ORDER BY start_time DESC LIMIT 200")
        columns = [col[0] for col in cursor.description]
        unknown = [dict(zip(columns, row)) for row in cursor.fetchall()]

        # PARAMETERS
        cursor.execute("SELECT * FROM orion_smps_sps_parameters ORDER BY id DESC LIMIT 1")
        columns = [col[0] for col in cursor.description]
        smps_param = dict(zip(columns, cursor.fetchone() or []))

        cursor.execute("SELECT * FROM orion_ipms_parameters ORDER BY id DESC LIMIT 1")
        columns = [col[0] for col in cursor.description]
        ipms_param = dict(zip(columns, cursor.fetchone() or []))

        return JsonResponse({
            "live_alarms": live_alarms,
            "smps_sps": smps_sps,
            "ipms": ipms,
            "lib": lib,
            "smps_lib": smps_lib,
            "unknown": unknown,
            "smps_param": smps_param,
            "ipms_param": ipms_param
        }, safe=False)

    except Exception as e:
        return JsonResponse({"error": str(e)})
