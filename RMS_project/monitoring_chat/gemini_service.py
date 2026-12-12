"""
deepseek_service.py — Chat service using DeepSeek API (OpenAI-compatible format).
Works on Python 3.7+. Only requires 'requests'.

Required setting in settings.py:
    DEEPSEEK_API_KEY = "sk-..."
"""

import json
import logging

import requests
from django.conf import settings

from . import api_client

logger = logging.getLogger(__name__)

GROQ_URL = "https://api.groq.com/openai/v1/chat/completions"

# ── Tool declarations ─────────────────────────────────────────────────────────
_TOOLS = [
    {
        "type": "function",
        "function": {
            "name": "get_site_status",
            "description": (
                "Fetch live site data including site names, active/non-active status, "
                "battery voltage, last communication time, and state/district info. "
                "Use this for any question about sites, connectivity, or battery."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "site_id": {
                        "type": "string",
                        "description": "Optional site ID to get data for a single site.",
                    },
                },
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "get_site_summary",
            "description": (
                "Get a quick summary: total sites, how many are active, how many are non-active."
            ),
            "parameters": {
                "type": "object",
                "properties": {},
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "get_live_alarms",
            "description": (
                "Fetch live alarms for the user's sites — both OPEN alarms and alarms "
                "CLOSED today. Includes alarm name, site, IMEI, start/end time, duration, "
                "and voltage. Use this for any question about alarms, faults, or issues "
                "on sites. Can be filtered by site_id, status (OPEN/CLOSED), state, "
                "district, cluster, imei, site_name, etc."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "site_id": {"type": "string", "description": "Filter by a specific site ID."},
                    "imei": {"type": "string", "description": "Filter by a specific tracker IMEI."},
                    "status": {
                        "type": "string",
                        "enum": ["OPEN", "CLOSED"],
                        "description": "Filter alarms by status.",
                    },
                    "site_name": {"type": "string", "description": "Filter by site name (partial match)."},
                    "state_id": {"type": "string", "description": "Filter by state ID."},
                    "dist_id": {"type": "string", "description": "Filter by district ID."},
                    "cluster_id": {"type": "string", "description": "Filter by cluster ID."},
                },
            },
        },
    },
]

_FUNCTION_MAP = {
    "get_site_status":  api_client.get_site_status,
    "get_site_summary": api_client.get_site_summary,
    "get_live_alarms":  api_client.get_live_alarms,
}

_SYSTEM_PROMPT = (
    "You are an intelligent assistant for a remote monitoring system. "
    "Your job is to help operators understand the current health of all monitored sites. "
    "You have access to tools that query live data: site status (active/non-active), "
    "battery voltage, last communication time, site summary, and live alarms "
    "(open faults and alarms closed today). "
    "IMPORTANT RULES: "
    "1. For greetings or casual messages (hi, hello, how are you, etc.), reply conversationally WITHOUT calling any tools. "
    "2. Only call tools when the user asks about sites, alarms, status, battery, or monitoring data. "
    "3. When answering monitoring questions, always call the relevant tool(s) first. "
    "4. Present numbers clearly (e.g. '4 out of 4 sites are active', '3 open alarms'). "
    "5. Highlight anything that needs immediate attention, especially OPEN alarms. "
    "6. Keep responses concise and actionable for field operators."
)


def _execute_function(name, args, request):
    fn = _FUNCTION_MAP.get(name)
    if fn is None:
        return json.dumps({"error": "Unknown function: {}".format(name)})
    try:
        result = fn(request=request, **(args or {}))
        return json.dumps(result, default=str)
    except Exception as exc:
        logger.exception("Function call %s failed", name)
        return json.dumps({"error": str(exc)})


def _call_deepseek(messages):
    """Make a POST request to DeepSeek API."""
    payload = {
        "model": "llama-3.3-70b-versatile",
        "messages": messages,
        "tools": _TOOLS,
        "tool_choice": "auto",
        "max_tokens": 1024,
    }
    response = requests.post(
        GROQ_URL,
        headers={
            "Content-Type": "application/json",
            "Authorization": "Bearer {}".format(settings.GROQ_API_KEY),
        },
        data=json.dumps(payload),
        timeout=30,
    )
    response.raise_for_status()
    return response.json()


def chat(conversation_history, request):
    """
    Send conversation history to DeepSeek with function-calling loop.
    Returns the final text reply.

    conversation_history format:
        [{"role": "user"|"assistant", "content": "..."}, ...]
    """
    # Build messages with system prompt
    messages = [{"role": "system", "content": _SYSTEM_PROMPT}]

    # Convert history to DeepSeek format (role: user/assistant, content: text)
    for turn in conversation_history:
        role = turn.get("role", "user")
        # Map Gemini's "model" role to "assistant" for DeepSeek
        if role == "model":
            role = "assistant"
        parts = turn.get("parts", [])
        if parts and isinstance(parts[0], dict) and "text" in parts[0]:
            content = parts[0]["text"]
            messages.append({"role": role, "content": content})

    # Function-calling loop — max 5 rounds
    for _ in range(5):
        try:
            data = _call_deepseek(messages)
        except requests.RequestException as exc:
            logger.error("Internal error: %s", exc)
            return "Sorry, I could not able to fetch. Please try again."

        choice = data.get("choices", [{}])[0]
        message = choice.get("message", {})
        finish_reason = choice.get("finish_reason", "")

        # No tool call — return final text answer
        if finish_reason == "stop" or not message.get("tool_calls"):
            return message.get("content", "No response generated.")

        # Append assistant's tool-call message
        messages.append(message)

        # Execute each tool call and append results
        for tool_call in message.get("tool_calls", []):
            fn_name = tool_call["function"]["name"]
            try:
                fn_args = json.loads(tool_call["function"]["arguments"])
            except (ValueError, KeyError):
                fn_args = {}

            result_json = _execute_function(fn_name, fn_args, request)

            messages.append({
                "role": "tool",
                "tool_call_id": tool_call["id"],
                "content": result_json,
            })

    return "I was unable to retrieve a complete answer. Please try again."