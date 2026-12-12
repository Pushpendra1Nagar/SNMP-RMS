from rest_framework import serializers
from .models import RmsAlarmTable

class RmsAlarmCommonSerializer(serializers.ModelSerializer):
    class Meta:
        model = RmsAlarmTable
        fields = '__all__'  # Or specify fields explicitly



