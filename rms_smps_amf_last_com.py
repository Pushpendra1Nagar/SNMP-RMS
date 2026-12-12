import os
import sys
from pathlib import Path
import mysql.connector
from mysql.connector import Error
import logging
from datetime import datetime

_ROOT_DIR = Path(__file__).resolve().parent
_DJANGO_DIR = _ROOT_DIR / 'RMS_project'
if str(_DJANGO_DIR) not in sys.path:
    sys.path.insert(0, str(_DJANGO_DIR))

from RMS_project.env_loader import load_env

load_env([_ROOT_DIR / '.env', _DJANGO_DIR / '.env'])


def _db_config(prefix):
    """Build a mysql.connector connection dict from prefixed environment variables."""
    return {
        'host': os.environ.get(f'{prefix}_HOST', ''),
        'user': os.environ.get(f'{prefix}_USER', ''),
        'password': os.environ.get(f'{prefix}_PASSWORD', ''),
        'database': os.environ.get(f'{prefix}_NAME', ''),
    }


# Source DB (30 server)
SOURCE_DB = _db_config('SYNC_SOURCE_DB')

# Destination DB (40 server)
DEST_DB = _db_config('SYNC_DEST_DB')

AMF_TABLES = [
    ("delta_dataa_3_0", "created_dt"),
    ("amf_AMINTEL2_device_logs", "created_at"),
    ("amf_AMINTEL6_device_logs", "created_dt"),
    ("amf_AMINTEL3_device_logs", "created_at"),
    ("vnt_amf_device_energy_logs", "created_dt"),
    ("amf_measurement", "created_dt"),
    ("test_amfc", "msg_time")
]

SMPS_TABLES = [
    ("smver_inf_device_logs", "created_dt"),
    ("smver_btal_device_logs", "created_dt"),
    ("smver_bms_1_device_logs", "created_dt"),
    ("or_serial_temp", "created_dt"),
    ("or_energy_log", "create_at"),
    ("or_setting_parameter", "created_at"),
    ("dkd_energy_logs", "created_at")
]

DCEM_TABLES=[
    ("ti_event","created_dt")
    
]

TARGET_TABLE = "rms_smps_amf_last_com"

def to_dt(v):
    return v if isinstance(v, datetime) else datetime.strptime(str(v), "%Y-%m-%d %H:%M:%S")
    
def get_last_com(cursor, imei, tables):
    latest = None
    for table, dt_col in tables:
        query = f"""
            SELECT {dt_col}
            FROM (
                SELECT {dt_col},
                       ROW_NUMBER() OVER (PARTITION BY imei ORDER BY {dt_col} DESC) AS rn
                FROM {table}
                WHERE imei = %s
            ) t
            WHERE rn = 1
        """
        try:
            cursor.execute(query, (imei,))
            row = cursor.fetchone()
            if row and row[0]:
                row_dt = to_dt(row[0])
                if latest is None or row_dt > latest:
                    latest = row_dt
        except:
            pass
    return latest
def get_dcem_last_com_with_validation(cursor, imei):
    """
    DCEM last COM only if:
    - ti_event.temp_id exists and != 0
    - temp_id matches mqtt_rec_messages.id
    - mqtt_rec_messages.device = 'DCEM_2'
    """

    query = """
        SELECT MAX(t.created_dt)
        FROM ti_event t
        JOIN mqtt_rec_messages m
             ON m.id = t.temp_id
        WHERE t.imei = %s
          AND t.temp_id IS NOT NULL
          AND t.temp_id != 0
          AND m.device = 'DCEM_2'
    """
    try:
        cursor.execute(query, (imei,))
        row = cursor.fetchone()
        return row[0] if row and row[0] else None
    except:
        return None

def update_last_com():
    logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s")

    src_conn = None
    dest_conn = None

    try:
        logging.info("Connecting to 40 server (destination) to read IMEIs...")
        dest_conn = mysql.connector.connect(**DEST_DB)
        dest_cursor = dest_conn.cursor(buffered=True)

        # READ all IMEIs from rms_smps_amf_last_com
        dest_cursor.execute(f"SELECT imei FROM {TARGET_TABLE}")
        imeis = [row[0] for row in dest_cursor.fetchall()]
        logging.info(f"Found {len(imeis)} IMEIs to process")

        logging.info("Connecting to 30 server (source) to find COM timestamps...")
        src_conn = mysql.connector.connect(**SOURCE_DB)
        src_cursor = src_conn.cursor(buffered=True)

        for imei in imeis:
            logging.info(f"Processing IMEI: {imei}")

            amf_last = get_last_com(src_cursor, imei, AMF_TABLES)
            smps_last = get_last_com(src_cursor, imei, SMPS_TABLES)
            dcem_last = get_dcem_last_com_with_validation(src_cursor, imei)

            # UPDATE ONLY (NO INSERT)
            update_query = f"""
                UPDATE {TARGET_TABLE}
                SET AMF_LAST_COM = %s,
                    SMPS_LAST_COM = %s,
                    DCEM_Last_Com = %s
                WHERE imei = %s
            """

            dest_cursor.execute(update_query, (amf_last, smps_last, dcem_last, imei))
            dest_conn.commit()

            logging.info(f"UPDATED -> {imei} | AMF:{amf_last} | SMPS:{smps_last} | DCEM:{dcem_last}")

        logging.info("All IMEIs successfully updated.")

    except Error as e:
        logging.error(f"Database Error: {e}")

    finally:
        if src_conn and src_conn.is_connected():
            src_conn.close()
        if dest_conn and dest_conn.is_connected():
            dest_conn.close()


if __name__ == "__main__":
    update_last_com()
