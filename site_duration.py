#!/usr/bin/env python3
import os
import sys
import django
import requests
import logging
from datetime import datetime

# -------------------------------
# Django Setup
# -------------------------------
PROJECT_DIR = "/www/wwwroot/RMS/RMS_project"
sys.path.append(PROJECT_DIR)
os.environ.setdefault("DJANGO_SETTINGS_MODULE", "RMS_project.settings")
django.setup()

# -------------------------------
# Logging Setup
# -------------------------------
LOG_DIR = "/www/wwwroot/RMS/logs"
os.makedirs(LOG_DIR, exist_ok=True)
LOG_FILE = os.path.join(LOG_DIR, "site_duration_cron.log")

logging.basicConfig(
    filename=LOG_FILE,
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
)

def log_and_print(message, level="info"):
    """Helper to log and print simultaneously"""
    if level == "error":
        logging.error(message)
        print(f"❌ {message}")
    elif level == "warning":
        logging.warning(message)
        print(f"⚠️ {message}")
    else:
        logging.info(message)
        print(f"✅ {message}")

# -------------------------------
# CRON Job Settings
# -------------------------------
API_URL = "https://rms.shrotitele.com/api/backfill-historical-data/"
DEFAULT_DAYS_BACK = 1
DEFAULT_BATCH_SIZE = 100
FORCE_RECALCULATE = True
DETAILED = True


def run_backfill(days_back=DEFAULT_DAYS_BACK, batch_size=DEFAULT_BATCH_SIZE, force=False):
    """Calls the Django API endpoint for historical backfill."""
    try:
        params = {
            "days_back": days_back,
            "batch_size": batch_size,
            "force_recalculate": str(force).lower(),
            "detailed": str(DETAILED).lower(),
        }

        log_and_print(f"Starting backfill job with parameters: {params}")

        response = requests.get(API_URL, params=params, timeout=1200)  # 20 min timeout

        if response.status_code == 200:
            result = response.json()
            summary = result.get("summary", {})
            log_and_print(f"Backfill completed successfully ✅\nSummary: {summary}")
        else:
            log_and_print(
                f"API responded with {response.status_code}: {response.text}",
                level="error"
            )

    except Exception as e:
        log_and_print(f"Error while running backfill job: {e}", level="error")


if __name__ == "__main__":
    start_time = datetime.now()
    log_and_print(f"🚀 Cron job started at {start_time}")

    run_backfill(
        days_back=DEFAULT_DAYS_BACK,
        batch_size=DEFAULT_BATCH_SIZE,
        force=FORCE_RECALCULATE
    )

    end_time = datetime.now()
    duration = end_time - start_time
    log_and_print(f"🏁 Cron job finished at {end_time}, duration: {duration}")
