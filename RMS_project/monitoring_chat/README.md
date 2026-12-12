# monitoring_chat — Django App

An AI-powered chat interface for your Remote Monitoring System.  
Uses **Gemini 1.5 Flash** (function-calling) to query your internal REST APIs
and deliver grounded analysis of alarm data and site status.

---

## 1. Install dependencies

```bash
pip install google-generativeai requests
```

---

## 2. Copy the app into your project

```
your_django_project/
├── monitoring_chat/        ← drop this folder here
│   ├── __init__.py
│   ├── apps.py
│   ├── urls.py
│   ├── views.py
│   ├── api_client.py
│   ├── gemini_service.py
│   ├── templates/
│   │   └── monitoring_chat/
│   │       └── chat.html
│   └── static/
│       └── monitoring_chat/
│           ├── css/chat.css
│           └── js/chat.js
```

---

## 3. Register the app — `settings.py`

```python
INSTALLED_APPS = [
    ...
    "monitoring_chat",
]

# Gemini API key
GEMINI_API_KEY = "AIza..."          # or read from env: os.environ["GEMINI_API_KEY"]

# Your internal monitoring REST API
MONITORING_API = {
    "BASE_URL": "https://your-internal-api.example.com",  # no trailing slash
    "API_KEY":  "your-internal-api-key",                  # Bearer token
    "TIMEOUT":  10,
}
```

---

## 4. Wire up URLs — project `urls.py`

```python
from django.urls import path, include

urlpatterns = [
    ...
    path("monitoring-chat/", include("monitoring_chat.urls")),
]
```

---

## 5. Enable sessions (already on by default in Django)

```python
# settings.py — these are defaults; confirm they are present
SESSION_ENGINE = "django.contrib.sessions.backends.db"
MIDDLEWARE = [
    ...
    "django.contrib.sessions.middleware.SessionMiddleware",
    ...
]
```

```bash
python manage.py migrate   # creates session table if not present
```

---

## 6. Collect static files (production)

```bash
python manage.py collectstatic
```

---

## 7. Adapt `api_client.py` to your real endpoints

Open `api_client.py` and update the endpoint paths to match your API:

| Helper                | Default endpoint            | Purpose                          |
|-----------------------|-----------------------------|----------------------------------|
| `get_alarm_data()`    | `GET /api/alarms/`          | Active alarms, filter by site/severity |
| `get_site_status()`   | `GET /api/sites/status/`    | Active / non-active sites        |
| `get_site_summary()`  | `GET /api/sites/summary/`   | Dashboard totals                 |
| `get_alarm_history()` | `GET /api/alarms/history/`  | Trend data                       |

Each function returns the parsed JSON dict from your API directly to Gemini.

---

## 8. Visit the chat

```
http://localhost:8000/monitoring-chat/
```

---

## Architecture

```
Browser
  │  POST /monitoring-chat/api/send/  { message }
  ▼
Django view (views.py)
  │  loads session history, appends user turn
  ▼
gemini_service.chat()
  │  sends history + tool declarations to Gemini 1.5 Flash
  │
  ├─ Gemini requests function call (e.g. get_alarm_data)
  │     │
  │     └─ api_client.get_alarm_data() → your REST API → JSON
  │
  ├─ Gemini requests another function (e.g. get_site_status)
  │     └─ api_client.get_site_status() → your REST API → JSON
  │
  └─ Gemini produces final text answer
  │
Django view saves updated history to session
  │
  ▼
Browser renders reply
```

---

## Quick-prompts available in the sidebar

- **System Summary** — active/inactive sites + alarm counts
- **Critical Alarms** — all critical & major alarms
- **Offline Sites** — non-active sites
- **Alarm Trends** — 24-hour trend analysis
- **Worst Site** — site with most active alarms
