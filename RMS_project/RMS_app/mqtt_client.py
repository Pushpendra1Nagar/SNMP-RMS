import json
import threading
import time
import uuid
from urllib.parse import parse_qsl

import paho.mqtt.client as mqtt  # pip install paho-mqtt

MQTT_BROKER = "mqtt.shrotigroup.in"
MQTT_PORT = 1883
MQTT_KEEPALIVE = 15


def _parse_feedback_payload(raw):
    """
    Router feedback is NOT JSON — it's query-string style:
    mac=e438193b8455&ts=1794480000&action=snmp_set&status=success
    """
    try:
        text = raw.decode("utf-8", errors="replace").strip()
    except AttributeError:
        text = str(raw)

    if "=" in text:
        parsed = dict(parse_qsl(text))
        if parsed:
            return parsed

    try:
        return json.loads(text)
    except Exception:
        return {"raw": text}


def publish_command_and_wait_for_feedback(
    imei,
    command_payload,
    expected_action,
    timeout_sec=8,
    feedback_suffix="response",
):
    """
    Publishes `command_payload` to config/<imei>/command and waits up to
    `timeout_sec` for a message on config/<imei>/<feedback_suffix> whose
    parsed 'action' matches `expected_action`.

    Returns: (success: bool, feedback: dict|None, error: str|None)

    LIMITATION: the router's ack carries no request id — only mac/ts/
    action/status. If two commands with the same expected_action are
    in flight for the same IMEI at once, this will accept whichever
    matching ack arrives first. That's a firmware limitation, not
    something this client can fix.
    """
    command_topic = f"config/{imei}/command"
    feedback_topic = f"config/{imei}/{feedback_suffix}"

    result = {"msg": None}
    done_event = threading.Event()

    def on_connect(client, userdata, flags, rc):
        if rc != 0:
            done_event.set()
            return
        client.subscribe(feedback_topic, qos=1)

    def on_message(client, userdata, msg):
        parsed = _parse_feedback_payload(msg.payload)
        if parsed.get("action") == expected_action:
            result["msg"] = parsed
            done_event.set()

    client = mqtt.Client(client_id=f"django-snmp-{uuid.uuid4().hex[:8]}")
    client.on_connect = on_connect
    client.on_message = on_message

    try:
        client.connect(MQTT_BROKER, MQTT_PORT, keepalive=MQTT_KEEPALIVE)
    except Exception as e:
        return False, None, f"MQTT connect failed: {e}"

    client.loop_start()
    try:
        time.sleep(0.3)  # let the subscribe land before we publish
        client.publish(command_topic, json.dumps(command_payload), qos=1)
        done_event.wait(timeout=timeout_sec)
    finally:
        client.loop_stop()
        client.disconnect()

    if result["msg"] is None:
        return False, None, (
            f"No '{expected_action}' acknowledgement received from router "
            f"within {timeout_sec}s"
        )

    status = str(result["msg"].get("status", "")).lower()
    if status != "success":
        return False, result["msg"], f"Router reported status='{result['msg'].get('status')}'"

    return True, result["msg"], None