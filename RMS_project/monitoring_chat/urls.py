from django.urls import path
from . import views, api_client

app_name = "monitoring_chat"

urlpatterns = [
    path("", views.chat_view, name="chat"),
    path("api/send/", views.send_message, name="send_message"),
    path("api/clear/", views.clear_chat, name="clear_chat"),
    path("api/live-alarms/", api_client.live_alarms_snmp, name="live_alarms_snmp"),
]