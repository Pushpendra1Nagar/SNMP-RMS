"""views.py — Chat page + AJAX message endpoint."""

import json
import logging

from django.http import JsonResponse
from django.shortcuts import render
from django.views.decorators.csrf import csrf_exempt
from django.views.decorators.http import require_http_methods

from . import gemini_service

logger = logging.getLogger(__name__)

SESSION_KEY = "monitoring_chat_history"


def chat_view(request):
    """Render the chat page. GET resets, or preserves session history."""
    if request.method == "GET" and request.GET.get("reset"):
        request.session.pop(SESSION_KEY, None)
    return render(request, "monitoring_chat/chat.html")


@csrf_exempt
@require_http_methods(["POST"])
def send_message(request):
    try:
        body = json.loads(request.body)
        user_message = body.get("message", "").strip()
        if not user_message:
            return JsonResponse({"error": "Empty message."}, status=400)

        # ── No history — every message is standalone ──
        history = [{"role": "user", "parts": [{"text": user_message}]}]

        reply = gemini_service.chat(history, request)

        return JsonResponse({"reply": reply})

    except Exception as exc:
        logger.exception("Chat error")
        return JsonResponse({"error": "Server error: {}".format(exc)}, status=500)


@require_http_methods(["POST"])
def clear_chat(request):
    """Clear the conversation history."""
    request.session.pop(SESSION_KEY, None)
    return JsonResponse({"status": "cleared"})
