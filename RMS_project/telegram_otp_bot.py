import os, time, secrets, requests

os.environ.setdefault("DJANGO_SETTINGS_MODULE", "RMS_project.settings")
import django
django.setup()

from django.conf import settings
from django.db import connections, close_old_connections

API = settings.TELEGRAM_API_URL


def send(chat_id, text):
    requests.post(API + "sendMessage", json={"chat_id": chat_id, "text": text}, timeout=10)


def handle(update):
    msg = update.get("message") or {}
    text = (msg.get("text") or "").strip()
    chat_id = (msg.get("chat") or {}).get("id")
    sender = msg.get("from") or {}

    if not chat_id or not text.startswith("/start"):
        return

    name = " ".join(filter(None, [sender.get("first_name"), sender.get("last_name")]))
    otp = f"{secrets.randbelow(1000000):06d}"

    with connections['second_db'].cursor() as cur:
        cur.execute(
            "INSERT INTO wa_otp_logs (wa_id, name, otp_code, created_dt) "
            "VALUES (%s, %s, %s, NOW())",
            [str(chat_id), name, otp],
        )
    send(chat_id, f"Your OTP is: {otp}\nValid for 5 minutes.")
    print("OTP sent to chat", chat_id)


def main():
    # polling and webhook can't be used together
    requests.post(API + "deleteWebhook", timeout=10)
    offset = None
    print("Telegram OTP bot started")
    while True:
        try:
            close_old_connections()
            params = {"timeout": 30}
            if offset:
                params["offset"] = offset
            data = requests.get(API + "getUpdates", params=params, timeout=40).json()
            for upd in data.get("result", []):
                offset = upd["update_id"] + 1
                handle(upd)
        except Exception as e:
            # print only the type: request errors can contain the token URL
            print("error:", type(e).__name__)
            time.sleep(5)


if __name__ == "__main__":
    main()