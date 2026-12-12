"""
URL configuration for hello project.

The `urlpatterns` list routes URLs to views. For more information please see:
    https://docs.djangoproject.com/en/5.1/topics/http/urls/
Examples:
Function views
    1. Add an import:  from my_app import views
    2. Add a URL to urlpatterns:  path('', views.home, name='home')
Class-based views
    1. Add an import:  from other_app.views import Home
    2. Add a URL to urlpatterns:  path('', Home.as_view(), name='home')
Including another URLconf
    1. Import the include() function: from django.urls import include, path
    2. Add a URL to urlpatterns:  path('blog/', include('blog.urls'))
"""
from django.contrib import admin
from django.urls import path, include

urlpatterns = [
    path('', include('RMS_app.urls')),
    # path('accounts/', include('django.contrib.auth.urls')),
    path('',include('rms_app22.urls')),
    path('',include('RMS_app33.urls')),
    path('',include('RMS_APP4_FOR_MQTT.urls')),
    path("monitoring-chat/", include("monitoring_chat.urls")),
]
