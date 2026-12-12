from django.db import models
from django.db import connections
from django.db import connections
from django.contrib.auth.models import User
from django.utils import timezone
from django.contrib.auth import get_user_model
User = get_user_model()


class RmsEnergyLogs(models.Model):
    event_id = models.IntegerField(null=True, blank=True)
    imei = models.CharField(max_length=50, null=True, blank=True)
    source = models.CharField(max_length=100, null=True, blank=True)
    btsBattVolt = models.DecimalField(max_digits=10, decimal_places=2, null=True, blank=True, default=0.00)
    start_volt = models.DecimalField(max_digits=10, decimal_places=2, null=True, blank=True, default=0.00)
    end_volt = models.DecimalField(max_digits=10, decimal_places=2, null=True, blank=True, default=0.00)
    start_time = models.DateTimeField(null=True, blank=True)
    end_time = models.DateTimeField(null=True, blank=True)
    alarm_desc = models.CharField(max_length=200, null=True, blank=True)
    end_event_id = models.IntegerField(null=True, blank=True)
    created_dt = models.DateTimeField(null=True, blank=True)

    class Meta:
        db_table = 'rms_energy_logs'
        managed = False   # table already exists, Django won't touch it

    def __str__(self):
        return f"{self.imei} | {self.source} | {self.start_time}"
        
        
class RmsSiteStatusDurations(models.Model):
    id = models.AutoField(primary_key=True)
    site_id = models.CharField(max_length=50, db_collation='utf8_general_ci')
    site_name = models.CharField(max_length=255, db_collation='utf8_general_ci', blank=True, null=True)
    imei = models.CharField(max_length=50, db_collation='utf8_general_ci', blank=True, null=True)
    record_date = models.DateField()
    soeb_duration = models.CharField(max_length=10, db_collation='utf8_general_ci', default='00:00:00')
    sodg_duration = models.CharField(max_length=10, db_collation='utf8_general_ci', default='00:00:00')
    sobt_duration = models.CharField(max_length=10, db_collation='utf8_general_ci', default='00:00:00')
    non_comm_duration = models.CharField(
    max_length=10,
    default='00:00:00',
    blank=True,
    null=True
    )
    battery_sessions = models.TextField(blank=True, null=True)  # JSON string
    dg_sessions = models.TextField(blank=True, null=True)  # JSON string
    mains_sessions = models.TextField(blank=True, null=True)  # JSON string
    non_comm_sessions = models.TextField(
    blank=True,
    null=True
    )
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        managed = False
        db_table = 'rms_site_status_durations'
        unique_together = ('site_id', 'record_date')
        indexes = [
            models.Index(fields=['site_id', 'record_date']),
            models.Index(fields=['record_date']),
        ]

class RmsSiteStatusDurationsBack(models.Model):
    id = models.AutoField(primary_key=True)
    site_id = models.CharField(max_length=50, db_collation='utf8_general_ci')
    site_name = models.CharField(max_length=255, db_collation='utf8_general_ci', blank=True, null=True)
    imei = models.CharField(max_length=50, db_collation='utf8_general_ci', blank=True, null=True)
    record_date = models.DateField()

    soeb_duration = models.CharField(max_length=10, default='00:00:00')
    sodg_duration = models.CharField(max_length=10, default='00:00:00')
    sobt_duration = models.CharField(max_length=10, default='00:00:00')
    non_comm_duration = models.CharField(
        max_length=10,
        default='00:00:00',
        blank=True,
        null=True
    )
    battery_sessions = models.TextField(blank=True, null=True)
    dg_sessions = models.TextField(blank=True, null=True)
    mains_sessions = models.TextField(blank=True, null=True)
    non_comm_sessions = models.TextField(
        blank=True,
        null=True
    )
    updated_at = models.DateTimeField()

    class Meta:
        managed = False
        db_table = 'rms_site_status_durations_back'
        indexes = [
            models.Index(fields=['site_id', 'record_date']),
            models.Index(fields=['record_date']),
        ]
        
class RmsSiteStatusDurations2(models.Model):
    site_id = models.CharField(max_length=50, db_index=True)
    site_name = models.CharField(max_length=255, null=True, blank=True)
    imei = models.CharField(max_length=50, null=True, blank=True)

    record_date = models.DateField(db_index=True)

    # Current status info
    current_status = models.CharField(max_length=20, null=True, blank=True)
    current_session_duration = models.CharField(max_length=10, null=True, blank=True)
    last_communication = models.DateTimeField(null=True, blank=True)

    # Total durations
    soeb_duration = models.CharField(max_length=10, default="00:00:00")
    sodg_duration = models.CharField(max_length=10, default="00:00:00")
    sobt_duration = models.CharField(max_length=10, default="00:00:00")
    non_comm_duration = models.CharField(max_length=10, default="00:00:00")

    # Voltage values
    mains_volt_r = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)
    mains_volt_y = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)
    mains_volt_b = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)

    dg_volt_r = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)
    dg_volt_y = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)
    dg_volt_b = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)

    bts_batt_volt = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)
    voltage_last_updated = models.DateTimeField(null=True, blank=True)

    # Sessions (stored as JSON text)
    battery_sessions = models.TextField(null=True, blank=True)
    dg_sessions = models.TextField(null=True, blank=True)
    mains_sessions = models.TextField(null=True, blank=True)
    non_comm_sessions = models.TextField(null=True, blank=True)

    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        db_table = "rms_site_status_durations_2"
        indexes = [
            models.Index(fields=["site_id", "record_date"]),
        ]

    def __str__(self):
        return f"{self.site_id} | {self.record_date}"

class RmsSiteStatusDurationsBack2(models.Model):
    site_id = models.CharField(max_length=50, db_index=True)
    site_name = models.CharField(max_length=255, null=True, blank=True)
    imei = models.CharField(max_length=50, null=True, blank=True)

    record_date = models.DateField(db_index=True)

    # Current status info
    current_status = models.CharField(max_length=20, null=True, blank=True)
    current_session_duration = models.CharField(max_length=10, null=True, blank=True)
    last_communication = models.DateTimeField(null=True, blank=True)

    # Total durations
    soeb_duration = models.CharField(max_length=10, default="00:00:00")
    sodg_duration = models.CharField(max_length=10, default="00:00:00")
    sobt_duration = models.CharField(max_length=10, default="00:00:00")
    non_comm_duration = models.CharField(max_length=10, default="00:00:00")

    # Voltage values
    mains_volt_r = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)
    mains_volt_y = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)
    mains_volt_b = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)

    dg_volt_r = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)
    dg_volt_y = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)
    dg_volt_b = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)

    bts_batt_volt = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)
    voltage_last_updated = models.DateTimeField(null=True, blank=True)

    # Sessions (stored as JSON text)
    battery_sessions = models.TextField(null=True, blank=True)
    dg_sessions = models.TextField(null=True, blank=True)
    mains_sessions = models.TextField(null=True, blank=True)
    non_comm_sessions = models.TextField(null=True, blank=True)

    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        db_table = "rms_site_status_durations_back_2"
        indexes = [
            models.Index(fields=["site_id", "record_date"]),
        ]

    def __str__(self):
        return f"{self.site_id} | {self.record_date}"

class RmsSiteStatusTimeline(models.Model):
    site_id = models.CharField(max_length=64, db_index=True)
    imei = models.CharField(max_length=32, db_index=True)

    status = models.CharField(
        max_length=10,
        choices=[
            ("SOEB", "Site on Mains"),
            ("SOBT", "Site on Battery"),
            ("SODG", "Site on DG"),
            ("NON_COMM", "Non Communication"),
        ],
        db_index=True
    )

    status_time = models.DateTimeField(db_index=True)

    detection_source = models.CharField(
        max_length=50,
        default="alarm_voltage"
    )

    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        db_table = "rms_site_status_timeline"
        ordering = ["status_time"]

class RmsAlarmLog(models.Model):
    id = models.AutoField(primary_key=True)

    imei = models.CharField(
        max_length=50, null=True, blank=True, db_index=True
    )
    site_id = models.CharField(max_length=255, null=True, blank=True)
    site_name = models.CharField(max_length=255, null=True, blank=True)

    DOOR_ALARM = models.CharField(max_length=50, null=True, blank=True)
    MAINS_FAIL = models.CharField(max_length=50, null=True, blank=True)
    DG_ON = models.CharField(max_length=50, null=True, blank=True)
    DG_Failed_to_start = models.CharField(max_length=50, null=True, blank=True)
    DG_FUEL_LEVEL_LOW1 = models.CharField(max_length=50, null=True, blank=True)
    SITE_ON_BATTERY = models.CharField(max_length=50, null=True, blank=True)

    HIGH_TEMPERATURE = models.CharField(max_length=50, null=True, blank=True)
    FIRE_and_SMOKE = models.CharField(max_length=50, null=True, blank=True)
    LOW_BATTERY_VOLTAGE = models.CharField(max_length=50, null=True, blank=True)
    EMERGENCY_FAULT = models.CharField(max_length=50, null=True, blank=True)
    LLOP_FAULT = models.CharField(max_length=50, null=True, blank=True)
    DG_OVERLOAD = models.CharField(max_length=50, null=True, blank=True)
    DG_FUEL_LEVEL_LOW2 = models.CharField(max_length=50, null=True, blank=True)
    ALTERNATOR_FAULT = models.CharField(max_length=50, null=True, blank=True)
    DG_Failed_to_stop = models.CharField(max_length=50, null=True, blank=True)

    reserve = models.CharField(max_length=50, null=True, blank=True)

    created_dt = models.DateTimeField(auto_now_add=True)
    alarm_desc = models.CharField(max_length=100, null=True, blank=True)

    start_time = models.DateTimeField(null=True, blank=True)
    event_id = models.BigIntegerField(null=True, blank=True)

    end_time = models.DateTimeField(null=True, blank=True, db_index=True)
    end_event_id = models.BigIntegerField(null=True, blank=True)

    status = models.IntegerField(default=1)

    start_volt = models.DecimalField(
        max_digits=10, decimal_places=2, null=True, blank=True
    )
    end_volt = models.DecimalField(
        max_digits=10, decimal_places=2, null=True, blank=True
    )

    class Meta:
        db_table = "rms_alarm_log"
        indexes = [
            models.Index(fields=["imei"], name="idx_active_alarm"),
            models.Index(fields=["end_time"], name="idx_end_time"),
        ]

    def __str__(self):
        return f"{self.imei} - {self.alarm_desc}"



class FastRealTimeAlarmData(models.Model):
    interval_id = models.AutoField(primary_key=True)
    client_version = models.CharField(max_length=10, db_collation='utf8mb4_general_ci')
    imei = models.CharField(max_length=20)
    alarm_id = models.IntegerField()
    alarm_name = models.CharField(max_length=100, blank=True, null=True)
    create_dt = models.DateTimeField()
    end_time = models.CharField(max_length=19, db_collation='utf8mb4_unicode_ci', blank=True, null=True)
    site_id = models.CharField(max_length=50, db_collation='utf8mb4_general_ci', blank=True, null=True)
    site_name = models.CharField(max_length=50, db_collation='utf8mb4_general_ci', blank=True, null=True)
    site_type = models.CharField(max_length=50, db_collation='utf8mb4_general_ci', blank=True, null=True)
    state_name = models.CharField(max_length=30, db_collation='utf8mb4_general_ci')
    volt = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    color_code = models.CharField(max_length=255, db_collation='latin1_swedish_ci', blank=True, null=True)
    priority_id = models.IntegerField(blank=True, null=True)
    l1_number = models.CharField(max_length=20, blank=True, null=True)
    l2_number = models.CharField(max_length=20, blank=True, null=True)
    l3_number = models.CharField(max_length=20, blank=True, null=True)
    l4_number = models.CharField(max_length=20, blank=True, null=True)
    al_status = models.IntegerField()
    ctmid = models.IntegerField()
    state_id = models.IntegerField(blank=True, null=True)
    dist_id = models.IntegerField(blank=True, null=True)
    cluster_id = models.IntegerField(blank=True, null=True)
    aid_l1 = models.IntegerField(blank=True, null=True)
    aid_l2 = models.IntegerField(blank=True, null=True)
    aid_l3 = models.IntegerField(blank=True, null=True)
    aid_l4 = models.IntegerField(blank=True, null=True)
    aid_l5 = models.IntegerField(blank=True, null=True)
    globel_id = models.CharField(max_length=50, blank=True, null=True)
    update_at = models.DateTimeField()

    class Meta:
        managed = False
        db_table = 'fast_real_time_alarm_data'


class RmsCurrentCommonTable(models.Model):
    site_id = models.CharField(max_length=255, blank=True, null=True)
    site_name = models.CharField(max_length=255, blank=True, null=True)
    imei = models.CharField(max_length=255, blank=True, null=True)
    companyname = models.CharField(db_column='companyName', max_length=255, blank=True, null=True)  # Field name made lowercase.
    productid = models.CharField(db_column='productId', max_length=255, blank=True, null=True)  # Field name made lowercase.
    softwarever = models.CharField(db_column='softwareVer', max_length=255, blank=True, null=True)  # Field name made lowercase.
    hardwarever = models.CharField(db_column='hardwareVer', max_length=255, blank=True, null=True)  # Field name made lowercase.
    reserverd = models.CharField(max_length=255, blank=True, null=True)
    customerid = models.CharField(db_column='customerId', max_length=255, blank=True, null=True)  # Field name made lowercase.
    timehh = models.IntegerField(db_column='timeHH', blank=True, null=True)  # Field name made lowercase.
    timemm = models.IntegerField(db_column='timeMM', blank=True, null=True)  # Field name made lowercase.
    timess = models.IntegerField(db_column='timeSS', blank=True, null=True)  # Field name made lowercase.
    datedd = models.IntegerField(db_column='dateDD', blank=True, null=True)  # Field name made lowercase.
    datemm = models.IntegerField(db_column='dateMM', blank=True, null=True)  # Field name made lowercase.
    dateyy = models.IntegerField(db_column='dateYY', blank=True, null=True)  # Field name made lowercase.
    mainsvoltr = models.DecimalField(db_column='mainsVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainsvolty = models.DecimalField(db_column='mainsVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainsvoltb = models.DecimalField(db_column='mainsVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvoltr = models.DecimalField(db_column='dgVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvolty = models.DecimalField(db_column='dgVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvoltb = models.DecimalField(db_column='dgVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcuvoltr = models.DecimalField(db_column='dg2LcuVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcuvolty = models.DecimalField(db_column='dg2LcuVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcuvoltb = models.DecimalField(db_column='dg2LcuVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscurr = models.DecimalField(db_column='mainsCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscury = models.DecimalField(db_column='mainsCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscurb = models.DecimalField(db_column='mainsCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcurr = models.DecimalField(db_column='dgCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcury = models.DecimalField(db_column='dgCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcurb = models.DecimalField(db_column='dgCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucurr = models.DecimalField(db_column='dg2LcuCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucury = models.DecimalField(db_column='dg2LcuCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucurb = models.DecimalField(db_column='dg2LcuCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    btsbattvolt = models.DecimalField(db_column='btsBattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    btsbattcur = models.DecimalField(db_column='btsBattCur', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgbattvolt = models.DecimalField(db_column='dgBattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2battvolt = models.DecimalField(db_column='dg2BattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch1 = models.DecimalField(db_column='curCH1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch2 = models.DecimalField(db_column='curCH2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch3 = models.DecimalField(db_column='curCH3', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch4 = models.DecimalField(db_column='curCH4', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    alarmdata1 = models.CharField(db_column='alarmData1', max_length=255, blank=True, null=True)  # Field name made lowercase.
    alarmdata2 = models.CharField(db_column='alarmData2', max_length=255, blank=True, null=True)  # Field name made lowercase.
    alarmdata3 = models.CharField(db_column='alarmData3', max_length=255, blank=True, null=True)  # Field name made lowercase.
    alarmdata4 = models.CharField(db_column='alarmData4', max_length=255, blank=True, null=True)  # Field name made lowercase.
    room_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    temperature2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    systemmodepiu = models.CharField(db_column='systemModePIU', max_length=255, blank=True, null=True)  # Field name made lowercase.
    kwhmains = models.DecimalField(db_column='kwhMains', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhbts = models.DecimalField(db_column='kwhBTS', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhdg1 = models.DecimalField(db_column='kwhDG1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhdg2 = models.DecimalField(db_column='kwhDG2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator1 = models.DecimalField(db_column='kwhOperator1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator2 = models.DecimalField(db_column='kwhOperator2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator3 = models.DecimalField(db_column='kwhOperator3', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator4 = models.DecimalField(db_column='kwhOperator4', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mains_frequency = models.DecimalField(db_column='Mains_Frequency', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgfreq = models.DecimalField(db_column='dgFreq', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    lcudg2freq = models.CharField(db_column='lcuDg2Freq', max_length=255, blank=True, null=True)  # Field name made lowercase.
    state_name = models.CharField(max_length=255, blank=True, null=True)
    dist_name = models.CharField(max_length=255, blank=True, null=True)
    cluster_name = models.CharField(max_length=255, blank=True, null=True)
    source_table = models.CharField(db_column='Source_Table', max_length=255, blank=True, null=True)  # Field name made lowercase.
    source_detail = models.CharField(db_column='Source_Detail', max_length=255, blank=True, null=True)  # Field name made lowercase.
    updated_dt = models.DateTimeField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'rms_current_common_table'


# Create your models here.
class TpmsClientTypeMaster(models.Model):
    ctmid = models.AutoField(primary_key=True)
    client_type_name = models.CharField(max_length=50)
    client_logo = models.CharField(max_length=300)
    id_definition = models.CharField(max_length=20, blank=True, null=True)
    h1name_display = models.CharField(max_length=20, blank=True, null=True)
    h2name_display = models.CharField(max_length=20, blank=True, null=True)
    status = models.CharField(max_length=15)
    client_version = models.CharField(max_length=10)
    created_date = models.DateField()
    updated_date = models.DateField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'tpms_client_type_master'
        
        
class LoginTableForRms(models.Model):
    name = models.CharField(max_length=60)
    user_name = models.CharField(max_length=60)
    password = models.CharField(max_length=255)
    role = models.CharField(max_length=40)

    class Meta:
        managed = False
        db_table = 'login_table_for_rms'
        
class CommonEnergyData(models.Model):
    productid = models.CharField(db_column='productId', max_length=100, blank=True, null=True)  # Field name made lowercase.
    softwarever = models.CharField(db_column='softwareVer', max_length=100, blank=True, null=True)  # Field name made lowercase.
    hardwarever = models.CharField(db_column='hardwareVer', max_length=100, blank=True, null=True)  # Field name made lowercase.
    systemmodepiu = models.CharField(db_column='systemModePIU', max_length=100, blank=True, null=True)  # Field name made lowercase.
    datedd = models.DateField(db_column='dateDD', blank=True, null=True)  # Field name made lowercase.
    datemm = models.IntegerField(db_column='dateMM', blank=True, null=True)  # Field name made lowercase.
    dateyy = models.IntegerField(db_column='dateYY', blank=True, null=True)  # Field name made lowercase.
    datetime = models.TimeField(db_column='dateTime', blank=True, null=True)  # Field name made lowercase.
    reserverd = models.CharField(max_length=100, blank=True, null=True)
    customerid = models.CharField(db_column='customerId', max_length=100, blank=True, null=True)  # Field name made lowercase.
    timehh = models.IntegerField(db_column='timeHH', blank=True, null=True)  # Field name made lowercase.
    timemm = models.IntegerField(db_column='timeMM', blank=True, null=True)  # Field name made lowercase.
    timess = models.IntegerField(db_column='timeSS', blank=True, null=True)  # Field name made lowercase.
    mainsvoltr = models.DecimalField(db_column='mainsVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainsvolty = models.DecimalField(db_column='mainsVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainsvoltb = models.DecimalField(db_column='mainsVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvoltr = models.DecimalField(db_column='dgVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvolty = models.DecimalField(db_column='dgVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvoltb = models.DecimalField(db_column='dgVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2battvolt = models.DecimalField(db_column='dg2BattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    btsbattvolt = models.DecimalField(db_column='btsBattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    btsbattcur = models.DecimalField(db_column='btsBattCur', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgbattvolt = models.DecimalField(db_column='dgBattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch1 = models.DecimalField(db_column='curCH1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch2 = models.DecimalField(db_column='curCH2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch3 = models.DecimalField(db_column='curCH3', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch4 = models.DecimalField(db_column='curCH4', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucurr = models.DecimalField(db_column='dg2LcuCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucury = models.DecimalField(db_column='dg2LcuCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucurb = models.DecimalField(db_column='dg2LcuCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscury = models.DecimalField(db_column='mainsCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscurb = models.DecimalField(db_column='mainsCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcurr = models.DecimalField(db_column='dgCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcury = models.DecimalField(db_column='dgCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcurb = models.DecimalField(db_column='dgCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    alarmdata1 = models.CharField(db_column='alarmData1', max_length=50, blank=True, null=True)  # Field name made lowercase.
    alarmdata2 = models.CharField(db_column='alarmData2', max_length=50, blank=True, null=True)  # Field name made lowercase.
    alarmdata3 = models.CharField(db_column='alarmData3', max_length=50, blank=True, null=True)  # Field name made lowercase.
    alarmdata4 = models.CharField(db_column='alarmData4', max_length=50, blank=True, null=True)  # Field name made lowercase.
    mains_frequency = models.DecimalField(db_column='Mains_Frequency', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgfreq = models.DecimalField(db_column='dgFreq', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    lcudg2freq = models.DecimalField(db_column='lcuDg2Freq', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    temperature1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    temperature2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    kwhmains = models.DecimalField(db_column='kwhMains', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhdg1 = models.DecimalField(db_column='kwhDG1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhdg2 = models.DecimalField(db_column='kwhDG2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhbts = models.DecimalField(db_column='kwhBTS', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator1 = models.DecimalField(db_column='kwhOperator1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator2 = models.DecimalField(db_column='kwhOperator2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator3 = models.DecimalField(db_column='kwhOperator3', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator4 = models.DecimalField(db_column='kwhOperator4', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    companyname = models.CharField(db_column='companyName', max_length=255, blank=True, null=True)  # Field name made lowercase.
    source_table = models.CharField(db_column='Source_Table', max_length=50, blank=True, null=True)  # Field name made lowercase.
    source_detail = models.CharField(db_column='Source_Detail', max_length=100, blank=True, null=True)  # Field name made lowercase.

    class Meta:
        managed = False
        db_table = 'common_energy_data'
        


class TpmsStateMaster(models.Model):
    state_id = models.AutoField(primary_key=True)
    state_name = models.CharField(max_length=30)
    state_code = models.CharField(max_length=20)
    status = models.CharField(max_length=15)
    created_date = models.DateField()
    updated_date = models.DateField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'tpms_state_master'


class TpmsDistrictMaster(models.Model):
    dist_id = models.AutoField(primary_key=True)
    state_id = models.IntegerField()
    district_name = models.CharField(max_length=30, blank=True, null=True)
    status = models.TextField()
    created_date = models.DateField()
    updated_date = models.DateField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'tpms_district_master'


class TpmsClusterMaster(models.Model):
    cluster_id = models.AutoField(primary_key=True)
    dist_id = models.IntegerField()
    state_id = models.IntegerField()
    cluster_name = models.CharField(max_length=30, blank=True, null=True)
    status = models.TextField()
    created_date = models.DateField()
    updated_date = models.DateField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'tpms_cluster_master'
        
        
class TpmsTrackerMaster(models.Model):
    tracker_id = models.AutoField(primary_key=True)
    ctmid = models.IntegerField()
    simid = models.IntegerField(blank=True, null=True)
    aid_l1 = models.IntegerField(blank=True, null=True)
    aid_l2 = models.IntegerField(blank=True, null=True)
    aid_l3 = models.IntegerField(blank=True, null=True)
    aid_l4 = models.IntegerField(blank=True, null=True)
    aid_l5 = models.IntegerField(blank=True, null=True)
    techid = models.IntegerField(blank=True, null=True)
    state_id = models.IntegerField(blank=True, null=True)
    dist_id = models.IntegerField(blank=True, null=True)
    cluster_id = models.IntegerField(blank=True, null=True)
    gsm_imei_no = models.CharField(unique=True, max_length=50)
    site_name = models.CharField(max_length=50, blank=True, null=True)
    system_serial_no = models.CharField(max_length=50, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    site_type = models.CharField(max_length=50, blank=True, null=True)
    globel_id = models.CharField(max_length=50, blank=True, null=True)
    system_version_type = models.CharField(max_length=50, blank=True, null=True)
    i_c_date = models.DateField(blank=True, null=True)
    sow_status = models.CharField(max_length=30, blank=True, null=True)
    no_of_battery_bank = models.CharField(max_length=10, blank=True, null=True)
    door_sensor = models.CharField(max_length=20, blank=True, null=True)
    antenna = models.CharField(max_length=20, blank=True, null=True)
    hooter = models.CharField(max_length=20, blank=True, null=True)
    other_mention_check = models.IntegerField(blank=True, null=True)
    other_mention = models.CharField(max_length=30, blank=True, null=True)
    tpmsbattrybank = models.IntegerField(blank=True, null=True)
    tpmsrru = models.IntegerField(blank=True, null=True)
    tpmsbts = models.IntegerField(blank=True, null=True)
    tpmscable = models.IntegerField(blank=True, null=True)
    tpmsdg = models.IntegerField(blank=True, null=True)
    battery_bank_one = models.CharField(max_length=30, blank=True, null=True)
    battery_bank_two = models.CharField(max_length=30, blank=True, null=True)
    battery_bank_three = models.CharField(max_length=30, blank=True, null=True)
    battery_bank_four = models.CharField(max_length=30, blank=True, null=True)
    shroti_team_name = models.CharField(max_length=30, blank=True, null=True)
    shroti_team_no = models.CharField(max_length=20, blank=True, null=True)
    hub = models.CharField(max_length=50, blank=True, null=True)
    po_no = models.CharField(max_length=30, blank=True, null=True)
    po_date = models.DateField(blank=True, null=True)
    po_line_no = models.CharField(max_length=30, blank=True, null=True)
    total_amt = models.CharField(max_length=10, blank=True, null=True)
    invoice_no = models.CharField(max_length=20, blank=True, null=True)
    invoice_date = models.DateField(blank=True, null=True)
    gps_device_installed = models.IntegerField()
    gps_imei_no = models.CharField(max_length=20)
    gps_mobile_no = models.CharField(max_length=20)
    energy_meter_installed = models.IntegerField()
    ch1 = models.CharField(max_length=30, blank=True, null=True)
    ch2 = models.CharField(max_length=30, blank=True, null=True)
    ch3 = models.CharField(max_length=30, blank=True, null=True)
    ch4 = models.CharField(max_length=30, blank=True, null=True)
    ch5 = models.CharField(max_length=30, blank=True, null=True)
    created_date = models.DateTimeField()
    updated_date = models.DateTimeField()
    status = models.CharField(max_length=10)
    is_chargeable = models.CharField(max_length=1)
    biling_name = models.CharField(max_length=255, blank=True, null=True)
    biling_st_id = models.CharField(max_length=255, blank=True, null=True)
    ptye = models.IntegerField(blank=True, null=True)
    func_type = models.IntegerField()
    no_of_rru = models.CharField(max_length=10, blank=True, null=True)
    no_of_bts = models.CharField(max_length=10, blank=True, null=True)
    

    class Meta:
        managed = False
        db_table = 'tpms_tracker_master'

# Model for the live status data from devices
class TiCurrentStatus(models.Model):
    imei = models.CharField(unique=True, max_length=50)
    iams = models.IntegerField()
    iams_change = models.IntegerField()
    tpms = models.IntegerField()
    tpms_change = models.IntegerField()
    volt = models.DecimalField(max_digits=10, decimal_places=2)
    temp = models.DecimalField(max_digits=10, decimal_places=0)
    vdc = models.DecimalField(max_digits=10, decimal_places=2)
    idc1 = models.DecimalField(max_digits=10, decimal_places=2)
    idc2 = models.DecimalField(max_digits=10, decimal_places=2)
    idc3 = models.DecimalField(max_digits=10, decimal_places=2)
    idc4 = models.DecimalField(max_digits=10, decimal_places=2)
    idc5 = models.DecimalField(max_digits=10, decimal_places=2)
    idc6 = models.DecimalField(max_digits=10, decimal_places=2)
    kwh1 = models.DecimalField(max_digits=10, decimal_places=2)
    kwh2 = models.DecimalField(max_digits=10, decimal_places=2)
    kwh3 = models.DecimalField(max_digits=10, decimal_places=2)
    kwh4 = models.DecimalField(max_digits=10, decimal_places=2)
    kwh5 = models.DecimalField(max_digits=10, decimal_places=2)
    kwh6 = models.DecimalField(max_digits=10, decimal_places=2)
    iccid = models.CharField(max_length=25, blank=True, null=True)
    imsi = models.CharField(max_length=25, blank=True, null=True)
    sig = models.IntegerField()
    update_at = models.DateTimeField()
    btlv = models.DecimalField(max_digits=10, decimal_places=0)
    hrt = models.DecimalField(max_digits=10, decimal_places=0)
    v_offset = models.DecimalField(max_digits=10, decimal_places=2)
    t_offset = models.DecimalField(max_digits=10, decimal_places=2)
    iams_mask = models.IntegerField()
    tpms_mask = models.IntegerField()
    hooter_mask = models.IntegerField()
    tpms_no_mask = models.IntegerField()
    dg_auto = models.IntegerField()
    created_dt = models.DateTimeField()

    class Meta:
        managed = False
        db_table = 'ti_current_status'

class AlEscalationMaster(models.Model):
    site_entry_id = models.AutoField(primary_key=True)
    site_id = models.CharField(max_length=50, db_collation='utf8_general_ci')
    site_number = models.CharField(max_length=20, db_collation='utf8_general_ci')
    imei = models.CharField(unique=True, max_length=20, db_collation='utf8_general_ci')
    l1_number = models.CharField(max_length=20, db_collation='utf8_general_ci', blank=True, null=True)
    l2_number = models.CharField(max_length=20, db_collation='utf8_general_ci', blank=True, null=True)
    l3_number = models.CharField(max_length=20, db_collation='utf8_general_ci', blank=True, null=True)
    l4_number = models.CharField(max_length=20, db_collation='utf8_general_ci', blank=True, null=True)
    l5_number = models.CharField(max_length=20, db_collation='utf8_general_ci', blank=True, null=True)
    btlv_level = models.FloatField(blank=True, null=True)
    temp_level = models.FloatField(blank=True, null=True)
    alarm_mask = models.PositiveIntegerField()
    update_dt = models.DateTimeField()
    client = models.CharField(max_length=30, db_collation='utf8_general_ci', blank=True, null=True)
    circle = models.CharField(max_length=30, db_collation='utf8_general_ci', blank=True, null=True)
    zone = models.CharField(max_length=30, db_collation='utf8_general_ci', blank=True, null=True)
    cluster = models.CharField(max_length=30, db_collation='utf8_general_ci', blank=True, null=True)
    site_id_ref = models.CharField(max_length=30, db_collation='utf8_general_ci', blank=True, null=True)
    global_id = models.CharField(max_length=30, db_collation='utf8_general_ci', blank=True, null=True)
    site_name = models.CharField(max_length=50, db_collation='utf8_general_ci', blank=True, null=True)
    ver = models.CharField(max_length=30, db_collation='utf8_general_ci', blank=True, null=True)
    volt_offset = models.FloatField()
    temp_offset = models.FloatField()
    inc_dt = models.DateField()
    create_dt = models.DateTimeField()

    class Meta:
        managed = False
        db_table = 'al_escalation_master'


class AlarmTable(models.Model):
    imei = models.CharField(max_length=25, blank=True, null=True)
    created_dt = models.DateTimeField(blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    site_name = models.CharField(max_length=255, blank=True, null=True)
    cluster_id = models.CharField(max_length=50, blank=True, null=True)
    dist_id = models.CharField(max_length=50, blank=True, null=True)
    state_id = models.CharField(max_length=50, blank=True, null=True)
    door_alarm = models.IntegerField(db_column='DOOR_ALARM', blank=True, null=True)  # Field name made lowercase.
    mains_fail = models.IntegerField(db_column='MAINS_FAIL', blank=True, null=True)  # Field name made lowercase.
    dg_on = models.IntegerField(db_column='DG_ON', blank=True, null=True)  # Field name made lowercase.
    dg_failed_to_start = models.IntegerField(db_column='DG_Failed_to_start', blank=True, null=True)  # Field name made lowercase.
    dg_fuel_level_low1 = models.IntegerField(db_column='DG_FUEL_LEVEL_LOW1', blank=True, null=True)  # Field name made lowercase.
    site_on_battery = models.IntegerField(db_column='SITE_ON_BATTERY', blank=True, null=True)  # Field name made lowercase.
    high_temperature = models.IntegerField(db_column='HIGH_TEMPERATURE', blank=True, null=True)  # Field name made lowercase.
    fire_and_smoke = models.IntegerField(db_column='FIRE_and_SMOKE', blank=True, null=True)  # Field name made lowercase.
    low_battery_voltage = models.IntegerField(db_column='LOW_BATTERY_VOLTAGE', blank=True, null=True)  # Field name made lowercase.
    emergency_fault = models.IntegerField(db_column='EMERGENCY_FAULT', blank=True, null=True)  # Field name made lowercase.
    llop_fault = models.IntegerField(db_column='LLOP_FAULT', blank=True, null=True)  # Field name made lowercase.
    dg_overload = models.IntegerField(db_column='DG_OVERLOAD', blank=True, null=True)  # Field name made lowercase.
    dg_fuel_level_low2 = models.IntegerField(db_column='DG_FUEL_LEVEL_LOW2', blank=True, null=True)  # Field name made lowercase.
    alternator_fault = models.IntegerField(db_column='ALTERNATOR_FAULT', blank=True, null=True)  # Field name made lowercase.
    dg_failed_to_stop = models.IntegerField(db_column='DG_Failed_to_stop', blank=True, null=True)  # Field name made lowercase.
    reserve = models.CharField(max_length=255, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'Alarm_table'
        
        

class RmsAlarmTable(models.Model):
    id = models.AutoField(primary_key=True)  # Add this line to match the database
    imei = models.CharField(max_length=50, blank=True, null=True)
    site_id = models.CharField(max_length=255, blank=True, null=True)
    site_name = models.CharField(max_length=255, blank=True, null=True)
    # cluster_name = models.CharField(max_length=255, blank=True, null=True)
    # dist_name = models.CharField(max_length=255, blank=True, null=True)
    # state_name = models.CharField(max_length=255, blank=True, null=True)
    door_alarm = models.CharField(db_column='DOOR_ALARM', max_length=50, blank=True, null=True)  # Field name made lowercase.
    mains_fail = models.CharField(db_column='MAINS_FAIL', max_length=50, blank=True, null=True)  # Field name made lowercase.
    dg_on = models.CharField(db_column='DG_ON', max_length=50, blank=True, null=True)  # Field name made lowercase.
    dg_failed_to_start = models.CharField(db_column='DG_Failed_to_start', max_length=50, blank=True, null=True)  # Field name made lowercase.
    dg_fuel_level_low1 = models.CharField(db_column='DG_FUEL_LEVEL_LOW1', max_length=50, blank=True, null=True)  # Field name made lowercase.
    site_on_battery = models.CharField(db_column='SITE_ON_BATTERY', max_length=50, blank=True, null=True)  # Field name made lowercase.
    high_temperature = models.CharField(db_column='HIGH_TEMPERATURE', max_length=50, blank=True, null=True)  # Field name made lowercase.
    fire_and_smoke = models.CharField(db_column='FIRE_and_SMOKE', max_length=50, blank=True, null=True)  # Field name made lowercase.
    low_battery_voltage = models.CharField(db_column='LOW_BATTERY_VOLTAGE', max_length=50, blank=True, null=True)  # Field name made lowercase.
    emergency_fault = models.CharField(db_column='EMERGENCY_FAULT', max_length=50, blank=True, null=True)  # Field name made lowercase.
    llop_fault = models.CharField(db_column='LLOP_FAULT', max_length=50, blank=True, null=True)  # Field name made lowercase.
    dg_overload = models.CharField(db_column='DG_OVERLOAD', max_length=50, blank=True, null=True)  # Field name made lowercase.
    dg_fuel_level_low2 = models.CharField(db_column='DG_FUEL_LEVEL_LOW2', max_length=50, blank=True, null=True)  # Field name made lowercase.
    alternator_fault = models.CharField(db_column='ALTERNATOR_FAULT', max_length=50, blank=True, null=True)  # Field name made lowercase.
    dg_failed_to_stop = models.CharField(db_column='DG_Failed_to_stop', max_length=50, blank=True, null=True)  # Field name made lowercase.
    reserve = models.CharField(max_length=50, blank=True, null=True)
    created_dt = models.DateTimeField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'rms_alarm_table'
        
        
        
class RmsRoboCallData(models.Model):
    imei = models.BigIntegerField()
    site_id = models.CharField(max_length=50)
    call_number = models.BigIntegerField()
    call_time = models.DateTimeField()
    alarm_name = models.CharField(max_length=200)

    class Meta:
        managed = False
        db_table = 'RMS_ROBO_CALL_DATA'
        
        
class RmsCommonTable(models.Model):
    site_id = models.CharField(max_length=255, blank=True, null=True)
    site_name = models.CharField(max_length=255, blank=True, null=True)
    # state_name = models.CharField(max_length=255, blank=True, null=True)
    # dist_name = models.CharField(max_length=255, blank=True, null=True)
    # cluster_name = models.CharField(max_length=255, blank=True, null=True)
    updated_dt = models.DateTimeField(blank=True, null=True)
    imei = models.CharField(max_length=255, blank=True, null=True)
    btsbattvolt = models.DecimalField(db_column='btsBattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainsvoltr = models.DecimalField(db_column='mainsVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainsvolty = models.DecimalField(db_column='mainsVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainsvoltb = models.DecimalField(db_column='mainsVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mains_frequency = models.DecimalField(db_column='Mains_Frequency', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvoltr = models.DecimalField(db_column='dgVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvolty = models.DecimalField(db_column='dgVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvoltb = models.DecimalField(db_column='dgVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgfreq = models.DecimalField(db_column='dgFreq', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhmains = models.DecimalField(db_column='kwhMains', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhdg1 = models.DecimalField(db_column='kwhDG1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhdg2 = models.DecimalField(db_column='kwhDG2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhbts = models.DecimalField(db_column='kwhBTS', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch1 = models.DecimalField(db_column='curCH1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch2 = models.DecimalField(db_column='curCH2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch3 = models.DecimalField(db_column='curCH3', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch4 = models.DecimalField(db_column='curCH4', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    alarmdata1 = models.CharField(db_column='alarmData1', max_length=255, blank=True, null=True)  # Field name made lowercase.
    alarmdata2 = models.CharField(db_column='alarmData2', max_length=255, blank=True, null=True)  # Field name made lowercase.
    alarmdata3 = models.CharField(db_column='alarmData3', max_length=255, blank=True, null=True)  # Field name made lowercase.
    alarmdata4 = models.CharField(db_column='alarmData4', max_length=255, blank=True, null=True)  # Field name made lowercase.
    companyname = models.CharField(db_column='companyName', max_length=255, blank=True, null=True)  # Field name made lowercase.
    productid = models.CharField(db_column='productId', max_length=255, blank=True, null=True)  # Field name made lowercase.
    softwarever = models.CharField(db_column='softwareVer', max_length=255, blank=True, null=True)  # Field name made lowercase.
    hardwarever = models.CharField(db_column='hardwareVer', max_length=255, blank=True, null=True)  # Field name made lowercase.
    timehh = models.IntegerField(db_column='timeHH', blank=True, null=True)  # Field name made lowercase.
    timemm = models.IntegerField(db_column='timeMM', blank=True, null=True)  # Field name made lowercase.
    timess = models.IntegerField(db_column='timeSS', blank=True, null=True)  # Field name made lowercase.
    datedd = models.IntegerField(db_column='dateDD', blank=True, null=True)  # Field name made lowercase.
    datemm = models.IntegerField(db_column='dateMM', blank=True, null=True)  # Field name made lowercase.
    dateyy = models.IntegerField(db_column='dateYY', blank=True, null=True)  # Field name made lowercase.
    dg2lcuvoltr = models.DecimalField(db_column='dg2LcuVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcuvolty = models.DecimalField(db_column='dg2LcuVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcuvoltb = models.DecimalField(db_column='dg2LcuVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscurr = models.DecimalField(db_column='mainsCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscury = models.DecimalField(db_column='mainsCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscurb = models.DecimalField(db_column='mainsCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainstotalkw = models.DecimalField(db_column='mainsTotalkw', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgtotalkw = models.DecimalField(db_column='dgTotalkw', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcurr = models.DecimalField(db_column='dgCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcury = models.DecimalField(db_column='dgCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcurb = models.DecimalField(db_column='dgCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucurr = models.DecimalField(db_column='dg2LcuCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucury = models.DecimalField(db_column='dg2LcuCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucurb = models.DecimalField(db_column='dg2LcuCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    btsbattcur = models.DecimalField(db_column='btsBattCur', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgbattvolt = models.DecimalField(db_column='dgBattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2battvolt = models.DecimalField(db_column='dg2BattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    room_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    temperature2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    systemmodepiu = models.CharField(db_column='systemModePIU', max_length=255, blank=True, null=True)  # Field name made lowercase.
    kwhoperator1 = models.DecimalField(db_column='kwhOperator1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator2 = models.DecimalField(db_column='kwhOperator2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator3 = models.DecimalField(db_column='kwhOperator3', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator4 = models.DecimalField(db_column='kwhOperator4', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    lcudg2freq = models.CharField(db_column='lcuDg2Freq', max_length=255, blank=True, null=True)  # Field name made lowercase.
    # source_table = models.CharField(db_column='Source_Table', max_length=255, blank=True, null=True)  # Field name made lowercase.
    source_detail = models.CharField(db_column='Source_Detail', max_length=255, blank=True, null=True)  # Field name made lowercase.
    battery_lvd_trip_setting = models.DecimalField(db_column='Battery_LVD_Trip_Setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    load_lvd_trip_setting = models.DecimalField(db_column='Load_LVD_Trip_Setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    battery_low_alarm_setting = models.DecimalField(db_column='Battery_Low_alarm_setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    vrla_ah_setting = models.DecimalField(db_column='VRLA_AH_Setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    vrla_charging_current_setting = models.DecimalField(db_column='VRLA_charging_current_setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    each_lib_charging_current_setting = models.DecimalField(db_column='Each_LIB_charging_current_setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    created_dt = models.DateTimeField()
    status = models.IntegerField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'rms_common_table'
        
class TpmsAdminLogin(models.Model):
    aid = models.AutoField(primary_key=True)
    login_id = models.CharField(max_length=30)
    emp_type = models.IntegerField()
    user_type = models.CharField(max_length=30)
    lowest_level = models.IntegerField()
    superior = models.IntegerField()
    designation = models.IntegerField()
    corporate_no = models.CharField(max_length=30, blank=True, null=True)
    fullname = models.CharField(max_length=30)
    state = models.CharField(max_length=30)
    district = models.CharField(max_length=30)
    emailid = models.CharField(max_length=50)
    notification_ref_no = models.CharField(max_length=15)
    mobile = models.CharField(max_length=15)
    user_password = models.CharField(max_length=50)
    status = models.CharField(max_length=30)
    inserted_date = models.DateField(blank=True, null=True)
    inserted_time = models.TimeField()
    updated_date = models.DateField(blank=True, null=True)
    logout_status = models.CharField(max_length=1)
    escalation_acess = models.CharField(max_length=1)
    cc1 = models.CharField(max_length=30, blank=True, null=True)
    cc2 = models.CharField(max_length=30, blank=True, null=True)
    cc3 = models.CharField(max_length=30, blank=True, null=True)
    cc4 = models.CharField(max_length=30, blank=True, null=True)
    cc5 = models.CharField(max_length=30, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'tpms_admin_login'
        
        
class FastAlarmReport(models.Model):
    client_version = models.CharField(max_length=10, blank=True, null=True)
    gsm_imei_no = models.CharField(max_length=20, blank=True, null=True)
    alarm_id = models.IntegerField(blank=True, null=True)
    alarm_name = models.CharField(max_length=255, blank=True, null=True)
    start_time = models.DateTimeField(blank=True, null=True)
    end_time = models.DateTimeField(blank=True, null=True)
    globel_id = models.CharField(max_length=50, blank=True, null=True)
    site_name = models.CharField(max_length=255, blank=True, null=True)
    state_name = models.CharField(max_length=100, blank=True, null=True)
    district_name = models.CharField(max_length=100, blank=True, null=True)
    cluster_name = models.CharField(max_length=100, blank=True, null=True)
    volt = models.DecimalField(max_digits=5, decimal_places=2, blank=True, null=True)
    temp = models.DecimalField(max_digits=5, decimal_places=2, blank=True, null=True)
    sig = models.IntegerField(blank=True, null=True)
    iams = models.CharField(max_length=255, blank=True, null=True)
    alarm_status = models.IntegerField(blank=True, null=True)
    acknowledge = models.TextField(blank=True, null=True)
    create_dt = models.DateTimeField(blank=True, null=True)
    ctmid = models.IntegerField(blank=True, null=True)
    state_id = models.IntegerField(blank=True, null=True)
    dist_id = models.IntegerField(blank=True, null=True)
    cluster_id = models.IntegerField(blank=True, null=True)
    aid_l1 = models.IntegerField(blank=True, null=True)
    aid_l2 = models.IntegerField(blank=True, null=True)
    aid_l3 = models.IntegerField(blank=True, null=True)
    aid_l4 = models.IntegerField(blank=True, null=True)
    event_id = models.BigIntegerField(unique=True, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'fast_alarm_report'

class TpmsTrackerMasterr(models.Model):
    tracker_id = models.AutoField(primary_key=True)
    ctmid = models.IntegerField()
    simid = models.IntegerField(blank=True, null=True)
    aid_l1 = models.IntegerField(blank=True, null=True)
    aid_l2 = models.IntegerField(blank=True, null=True)
    aid_l3 = models.IntegerField(blank=True, null=True)
    aid_l4 = models.IntegerField(blank=True, null=True)
    aid_l5 = models.IntegerField(blank=True, null=True)
    techid = models.IntegerField(blank=True, null=True)
    state_id = models.IntegerField(blank=True, null=True)
    dist_id = models.IntegerField(blank=True, null=True)
    cluster_id = models.IntegerField(blank=True, null=True)
    gsm_imei_no = models.CharField(unique=True, max_length=50)
    site_name = models.CharField(max_length=50, blank=True, null=True)
    system_serial_no = models.CharField(max_length=50, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    site_type = models.CharField(max_length=50, blank=True, null=True)
    globel_id = models.CharField(max_length=50, blank=True, null=True)
    system_version_type = models.CharField(max_length=50, blank=True, null=True)
    i_c_date = models.DateField(blank=True, null=True)
    sow_status = models.CharField(max_length=30, blank=True, null=True)
    no_of_battery_bank = models.CharField(max_length=10, blank=True, null=True)
    door_sensor = models.CharField(max_length=20, blank=True, null=True)
    antenna = models.CharField(max_length=20, blank=True, null=True)
    hooter = models.CharField(max_length=20, blank=True, null=True)
    other_mention_check = models.IntegerField(blank=True, null=True)
    other_mention = models.CharField(max_length=30, blank=True, null=True)
    tpmsbattrybank = models.IntegerField(blank=True, null=True)
    tpmsrru = models.IntegerField(blank=True, null=True)
    tpmsbts = models.IntegerField(blank=True, null=True)
    tpmscable = models.IntegerField(blank=True, null=True)
    tpmsdg = models.IntegerField(blank=True, null=True)
    battery_bank_one = models.CharField(max_length=30, blank=True, null=True)
    battery_bank_two = models.CharField(max_length=30, blank=True, null=True)
    battery_bank_three = models.CharField(max_length=30, blank=True, null=True)
    battery_bank_four = models.CharField(max_length=30, blank=True, null=True)
    shroti_team_name = models.CharField(max_length=30, blank=True, null=True)
    shroti_team_no = models.CharField(max_length=20, blank=True, null=True)
    hub = models.CharField(max_length=50, blank=True, null=True)
    po_no = models.CharField(max_length=30, blank=True, null=True)
    po_date = models.DateField(blank=True, null=True)
    po_line_no = models.CharField(max_length=30, blank=True, null=True)
    total_amt = models.CharField(max_length=10, blank=True, null=True)
    invoice_no = models.CharField(max_length=20, blank=True, null=True)
    invoice_date = models.DateField(blank=True, null=True)
    gps_device_installed = models.IntegerField()
    gps_imei_no = models.CharField(max_length=20)
    gps_mobile_no = models.CharField(max_length=20)
    energy_meter_installed = models.IntegerField()
    ch1 = models.CharField(max_length=30, blank=True, null=True)
    ch2 = models.CharField(max_length=30, blank=True, null=True)
    ch3 = models.CharField(max_length=30, blank=True, null=True)
    ch4 = models.CharField(max_length=30, blank=True, null=True)
    ch5 = models.CharField(max_length=30, blank=True, null=True)
    created_date = models.DateTimeField()
    updated_date = models.DateTimeField()
    status = models.CharField(max_length=10)
    is_chargeable = models.CharField(max_length=1)
    biling_name = models.CharField(max_length=255, blank=True, null=True)
    biling_st_id = models.CharField(max_length=255, blank=True, null=True)
    ptye = models.IntegerField(blank=True, null=True)
    func_type = models.IntegerField()
    no_of_rru = models.CharField(max_length=10, blank=True, null=True)
    no_of_bts = models.CharField(max_length=10, blank=True, null=True)
    site_type_according_to_bsc = models.CharField(max_length=50, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'tpms_tracker_master'
        
        
        
class DevUpdate(models.Model):
    imei = models.CharField(unique=True, max_length=30)
    fw_ver = models.CharField(max_length=20, blank=True, null=True)
    fs_ver = models.CharField(max_length=20, blank=True, null=True)
    update_at = models.DateTimeField()
    fw_up_ver = models.CharField(max_length=50, blank=True, null=True)
    fs_up_ver = models.CharField(max_length=50, blank=True, null=True)
    fw_url = models.CharField(max_length=100, blank=True, null=True)
    fs_url = models.CharField(max_length=100, blank=True, null=True)
    fw_sha256 = models.CharField(max_length=70, blank=True, null=True)
    fs_sha256 = models.CharField(max_length=70, blank=True, null=True)
    created_at = models.DateTimeField()

    class Meta:
        managed = False
        db_table = 'dev_update'       
        
        
        
class RmsCurrentAlarmTable(models.Model):
    source_id = models.IntegerField(blank=True, null=True)
    imei = models.CharField(max_length=50, blank=True, null=True)
    site_id = models.CharField(max_length=255, blank=True, null=True)
    site_name = models.CharField(max_length=255, blank=True, null=True)
    cluster_name = models.CharField(max_length=255, blank=True, null=True)
    dist_name = models.CharField(max_length=255, blank=True, null=True)
    state_name = models.CharField(max_length=255, blank=True, null=True)
    door_alarm = models.CharField(db_column='DOOR_ALARM', max_length=50, blank=True, null=True)  # Field name made lowercase.
    mains_fail = models.CharField(db_column='MAINS_FAIL', max_length=50, blank=True, null=True)  # Field name made lowercase.
    dg_on = models.CharField(db_column='DG_ON', max_length=50, blank=True, null=True)  # Field name made lowercase.
    dg_failed_to_start = models.CharField(db_column='DG_Failed_to_start', max_length=50, blank=True, null=True)  # Field name made lowercase.
    dg_fuel_level_low1 = models.CharField(db_column='DG_FUEL_LEVEL_LOW1', max_length=50, blank=True, null=True)  # Field name made lowercase.
    site_on_battery = models.CharField(db_column='SITE_ON_BATTERY', max_length=50, blank=True, null=True)  # Field name made lowercase.
    high_temperature = models.CharField(db_column='HIGH_TEMPERATURE', max_length=50, blank=True, null=True)  # Field name made lowercase.
    fire_and_smoke = models.CharField(db_column='FIRE_and_SMOKE', max_length=50, blank=True, null=True)  # Field name made lowercase.
    low_battery_voltage = models.CharField(db_column='LOW_BATTERY_VOLTAGE', max_length=50, blank=True, null=True)  # Field name made lowercase.
    emergency_fault = models.CharField(db_column='EMERGENCY_FAULT', max_length=50, blank=True, null=True)  # Field name made lowercase.
    llop_fault = models.CharField(db_column='LLOP_FAULT', max_length=50, blank=True, null=True)  # Field name made lowercase.
    dg_overload = models.CharField(db_column='DG_OVERLOAD', max_length=50, blank=True, null=True)  # Field name made lowercase.
    dg_fuel_level_low2 = models.CharField(db_column='DG_FUEL_LEVEL_LOW2', max_length=50, blank=True, null=True)  # Field name made lowercase.
    alternator_fault = models.CharField(db_column='ALTERNATOR_FAULT', max_length=50, blank=True, null=True)  # Field name made lowercase.
    dg_failed_to_stop = models.CharField(db_column='DG_Failed_to_stop', max_length=50, blank=True, null=True)  # Field name made lowercase.
    reserve = models.CharField(max_length=50, blank=True, null=True)
    created_dt = models.DateTimeField(blank=True, null=True)
    updated_dt = models.DateTimeField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'rms_current_alarm_table'
        

class TtTool(models.Model):
    site_id = models.CharField(max_length=100)
    issue_category = models.CharField(max_length=100)
    issue_description = models.TextField()
    priority = models.CharField(max_length=50)
    image = models.FileField(upload_to="uploads/", blank=True, null=True)
    raised_date = models.DateTimeField(auto_now_add=True)
    assigned_to = models.CharField(max_length=100, blank=True, null=True)
    status = models.CharField(max_length=50, default="open")
    closed_date = models.DateTimeField(blank=True, null=True)
    closed_by = models.CharField(max_length=100, blank=True, null=True)
    resolution_time = models.CharField(max_length=50, blank=True, null=True)
    aid = models.IntegerField(null=True, blank=True) 
    class Meta:
        db_table = "rms_tt_tool"
                
        
class RmsCurrentStatus(models.Model):
    site_id = models.CharField(max_length=255, blank=True, null=True)
    site_name = models.CharField(max_length=255, blank=True, null=True)
    # state_name = models.CharField(max_length=255, blank=True, null=True)
    # dist_name = models.CharField(max_length=255, blank=True, null=True)
    # cluster_name = models.CharField(max_length=255, blank=True, null=True)
    updated_dt = models.DateTimeField(blank=True, null=True)
    imei = models.CharField(unique=True, max_length=255, blank=True, null=True)
    btsbattvolt = models.DecimalField(db_column='btsBattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainsvoltr = models.DecimalField(db_column='mainsVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainsvolty = models.DecimalField(db_column='mainsVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainsvoltb = models.DecimalField(db_column='mainsVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mains_frequency = models.DecimalField(db_column='Mains_Frequency', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvoltr = models.DecimalField(db_column='dgVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvolty = models.DecimalField(db_column='dgVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvoltb = models.DecimalField(db_column='dgVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgfreq = models.DecimalField(db_column='dgFreq', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhmains = models.DecimalField(db_column='kwhMains', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhdg1 = models.DecimalField(db_column='kwhDG1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhdg2 = models.DecimalField(db_column='kwhDG2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhbts = models.DecimalField(db_column='kwhBTS', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch1 = models.DecimalField(db_column='curCH1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch2 = models.DecimalField(db_column='curCH2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch3 = models.DecimalField(db_column='curCH3', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch4 = models.DecimalField(db_column='curCH4', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    alarmdata1 = models.CharField(db_column='alarmData1', max_length=255, blank=True, null=True)  # Field name made lowercase.
    alarmdata2 = models.CharField(db_column='alarmData2', max_length=255, blank=True, null=True)  # Field name made lowercase.
    alarmdata3 = models.CharField(db_column='alarmData3', max_length=255, blank=True, null=True)  # Field name made lowercase.
    alarmdata4 = models.CharField(db_column='alarmData4', max_length=255, blank=True, null=True)  # Field name made lowercase.
    companyname = models.CharField(db_column='companyName', max_length=255, blank=True, null=True)  # Field name made lowercase.
    productid = models.CharField(db_column='productId', max_length=255, blank=True, null=True)  # Field name made lowercase.
    softwarever = models.CharField(db_column='softwareVer', max_length=255, blank=True, null=True)  # Field name made lowercase.
    hardwarever = models.CharField(db_column='hardwareVer', max_length=255, blank=True, null=True)  # Field name made lowercase.
    timehh = models.IntegerField(db_column='timeHH', blank=True, null=True)  # Field name made lowercase.
    timemm = models.IntegerField(db_column='timeMM', blank=True, null=True)  # Field name made lowercase.
    timess = models.IntegerField(db_column='timeSS', blank=True, null=True)  # Field name made lowercase.
    datedd = models.IntegerField(db_column='dateDD', blank=True, null=True)  # Field name made lowercase.
    datemm = models.IntegerField(db_column='dateMM', blank=True, null=True)  # Field name made lowercase.
    dateyy = models.IntegerField(db_column='dateYY', blank=True, null=True)  # Field name made lowercase.
    dg2lcuvoltr = models.DecimalField(db_column='dg2LcuVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcuvolty = models.DecimalField(db_column='dg2LcuVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcuvoltb = models.DecimalField(db_column='dg2LcuVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscurr = models.DecimalField(db_column='mainsCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscury = models.DecimalField(db_column='mainsCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscurb = models.DecimalField(db_column='mainsCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainstotalkw = models.DecimalField(db_column='mainsTotalkw', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgtotalkw = models.DecimalField(db_column='dgTotalkw', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcurr = models.DecimalField(db_column='dgCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcury = models.DecimalField(db_column='dgCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcurb = models.DecimalField(db_column='dgCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucurr = models.DecimalField(db_column='dg2LcuCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucury = models.DecimalField(db_column='dg2LcuCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucurb = models.DecimalField(db_column='dg2LcuCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    btsbattcur = models.DecimalField(db_column='btsBattCur', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgbattvolt = models.DecimalField(db_column='dgBattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2battvolt = models.DecimalField(db_column='dg2BattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    room_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    temperature2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    systemmodepiu = models.CharField(db_column='systemModePIU', max_length=255, blank=True, null=True)  # Field name made lowercase.
    kwhoperator1 = models.DecimalField(db_column='kwhOperator1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator2 = models.DecimalField(db_column='kwhOperator2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator3 = models.DecimalField(db_column='kwhOperator3', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator4 = models.DecimalField(db_column='kwhOperator4', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    lcudg2freq = models.CharField(db_column='lcuDg2Freq', max_length=255, blank=True, null=True)  # Field name made lowercase.
    # source_table = models.CharField(db_column='Source_Table', max_length=255, blank=True, null=True)  # Field name made lowercase.
    source_detail = models.CharField(db_column='Source_Detail', max_length=255, blank=True, null=True)  # Field name made lowercase.
    battery_lvd_trip_setting = models.DecimalField(db_column='Battery_LVD_Trip_Setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    load_lvd_trip_setting = models.DecimalField(db_column='Load_LVD_Trip_Setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    battery_low_alarm_setting = models.DecimalField(db_column='Battery_Low_alarm_setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    vrla_ah_setting = models.DecimalField(db_column='VRLA_AH_Setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    vrla_charging_current_setting = models.DecimalField(db_column='VRLA_charging_current_setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    each_lib_charging_current_setting = models.DecimalField(db_column='Each_LIB_charging_current_setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.

    class Meta:
        managed = False
        db_table = 'rms_current_status'  
        
        
        
        
class AmfAlarm(models.Model):
    imei = models.CharField(max_length=50)
    device_name = models.CharField(max_length=50, blank=True, null=True)
    no_operation = models.IntegerField(blank=True, null=True)
    dgfst = models.IntegerField(db_column='DGFST', blank=True, null=True)  # Field name made lowercase.
    dgfsp = models.IntegerField(db_column='DGFSP', blank=True, null=True)  # Field name made lowercase.
    llop = models.IntegerField(db_column='LLOP', blank=True, null=True)  # Field name made lowercase.
    hct_hwt = models.IntegerField(db_column='HCT_HWT', blank=True, null=True)  # Field name made lowercase.
    lfl = models.IntegerField(db_column='LFL', blank=True, null=True)  # Field name made lowercase.
    dg_over_speed = models.IntegerField(blank=True, null=True)
    dg_under_speed = models.IntegerField(blank=True, null=True)
    dg_ideal_run = models.IntegerField(blank=True, null=True)
    dg_batt_low = models.IntegerField(blank=True, null=True)
    eb_fail = models.IntegerField(blank=True, null=True)
    eb_on = models.IntegerField(blank=True, null=True)
    dg_on = models.IntegerField(blank=True, null=True)
    dg_vlot_fail = models.IntegerField(blank=True, null=True)
    eb_on_load = models.IntegerField(blank=True, null=True)
    dg_on_load = models.IntegerField(blank=True, null=True)
    dg_overload = models.IntegerField(blank=True, null=True)
    air_charger = models.IntegerField(blank=True, null=True)
    emergency_stop = models.IntegerField(blank=True, null=True)
    btlv = models.IntegerField(db_column='BTLV', blank=True, null=True)  # Field name made lowercase.
    hrt = models.IntegerField(db_column='HRT', blank=True, null=True)  # Field name made lowercase.
    alternator_fault = models.IntegerField(blank=True, null=True)
    eb_volt_low = models.IntegerField(blank=True, null=True)
    eb_volt_high = models.IntegerField(blank=True, null=True)
    dg_fault = models.IntegerField(blank=True, null=True)
    alarm_1 = models.IntegerField(blank=True, null=True)
    alarm_2 = models.IntegerField(blank=True, null=True)
    alarm_3 = models.IntegerField(blank=True, null=True)
    alarm_4_rect_fail = models.IntegerField(blank=True, null=True)
    dopn = models.IntegerField(db_column='DOPN', blank=True, null=True)  # Field name made lowercase.
    fsmk = models.IntegerField(db_column='FSMK', blank=True, null=True)  # Field name made lowercase.
    al_auto_manual = models.CharField(max_length=20, blank=True, null=True)
    emergency = models.IntegerField(db_column='EMERGENCY')  # Field name made lowercase.
    phase_sequence = models.IntegerField(db_column='PHASE_SEQUENCE')  # Field name made lowercase.
    over_load = models.IntegerField(db_column='OVER_LOAD')  # Field name made lowercase.
    dg_contactor = models.IntegerField(db_column='DG_CONTACTOR')  # Field name made lowercase.
    mains_contactor = models.IntegerField(db_column='MAINS_CONTACTOR')  # Field name made lowercase.
    msg_time = models.DateTimeField(blank=True, null=True)
    create_dt = models.DateTimeField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'amf_alarm'
        
        
class AmfMeasurement(models.Model):
    device_name = models.CharField(max_length=50, blank=True, null=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    dg_batt_volt = models.FloatField(blank=True, null=True)
    dg_volt_r = models.FloatField(blank=True, null=True)
    dg_volt_y = models.FloatField(blank=True, null=True)
    dg_volt_b = models.FloatField(blank=True, null=True)
    dg_freq = models.DecimalField(max_digits=20, decimal_places=2, blank=True, null=True)
    bts_voltage = models.FloatField(blank=True, null=True)
    room_temperature = models.FloatField(blank=True, null=True)
    main_volt_r = models.FloatField(blank=True, null=True)
    main_volt_y = models.FloatField(blank=True, null=True)
    main_volt_b = models.FloatField(blank=True, null=True)
    load_current_r = models.FloatField(blank=True, null=True)
    load_current_y = models.FloatField(blank=True, null=True)
    load_current_b = models.FloatField(blank=True, null=True)
    mains_kwh = models.FloatField(blank=True, null=True)
    dg_kwh = models.FloatField(blank=True, null=True)
    fuel_bar = models.IntegerField(blank=True, null=True)
    mains_kw_r = models.FloatField(blank=True, null=True)
    mains_kw_y = models.FloatField(blank=True, null=True)
    mains_kw_b = models.FloatField(blank=True, null=True)
    dg_kw_r = models.FloatField(blank=True, null=True)
    dg_kw_y = models.FloatField(blank=True, null=True)
    dg_kw_b = models.FloatField(blank=True, null=True)
    rpm = models.IntegerField(blank=True, null=True)
    alternator_voltage = models.FloatField(blank=True, null=True)
    oil_pressure = models.FloatField(blank=True, null=True)
    mains_volt_ry = models.FloatField(blank=True, null=True)
    mains_volt_yb = models.FloatField(blank=True, null=True)
    mains_volt_br = models.FloatField(blank=True, null=True)
    dg_volt_ry = models.FloatField(blank=True, null=True)
    dg_volt_yb = models.FloatField(blank=True, null=True)
    dg_volt_br = models.FloatField(blank=True, null=True)
    mains_pf_r = models.FloatField(blank=True, null=True)
    mains_pf_y = models.FloatField(blank=True, null=True)
    mains_pf_b = models.FloatField(blank=True, null=True)
    dg_pf_r = models.FloatField(blank=True, null=True)
    dg_pf_y = models.FloatField(blank=True, null=True)
    dg_pf_b = models.FloatField(blank=True, null=True)
    mains_kva_r = models.FloatField(blank=True, null=True)
    mains_kva_y = models.FloatField(blank=True, null=True)
    mains_kva_b = models.FloatField(blank=True, null=True)
    dg_kva_r = models.FloatField(blank=True, null=True)
    dg_kva_y = models.FloatField(blank=True, null=True)
    dg_kva_b = models.FloatField(blank=True, null=True)
    service_hours = models.IntegerField(blank=True, null=True)
    msg_time = models.DateTimeField(blank=True, null=True)
    rtc_date = models.IntegerField(blank=True, null=True)
    rtc_month = models.IntegerField(blank=True, null=True)
    rtc_year = models.IntegerField(blank=True, null=True)
    rtc_hour = models.IntegerField(blank=True, null=True)
    rtc_minute = models.IntegerField(blank=True, null=True)
    rtc_second = models.IntegerField(blank=True, null=True)
    dg_curr_r = models.FloatField(blank=True, null=True)
    dg_curr_y = models.FloatField(blank=True, null=True)
    dg_curr_b = models.FloatField(blank=True, null=True)
    eb_freq = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    cycle_count = models.IntegerField(blank=True, null=True)
    auto_manual = models.IntegerField(blank=True, null=True)
    alarm_out = models.IntegerField(blank=True, null=True)
    eb_runtime = models.DecimalField(max_digits=20, decimal_places=4, blank=True, null=True)
    dg_runtime = models.DecimalField(max_digits=20, decimal_places=4, blank=True, null=True)
    dg_run_al_time = models.DecimalField(max_digits=20, decimal_places=4, blank=True, null=True)
    dg_run_anl_time = models.DecimalField(max_digits=20, decimal_places=4, blank=True, null=True)
    dg_run_ml_time = models.DecimalField(max_digits=20, decimal_places=4, blank=True, null=True)
    dg_run_mnl_time = models.DecimalField(max_digits=20, decimal_places=4, blank=True, null=True)
    created_dt = models.DateTimeField()

    class Meta:
        managed = False
        db_table = 'amf_measurement'
        
        
class VntAmfAlarm(models.Model):
    imei = models.CharField(max_length=30)
    device_name = models.CharField(max_length=50)
    llop = models.IntegerField(db_column='LLOP')  # Field name made lowercase
    hct = models.IntegerField(db_column='HCT')  # Field name made lowercase.
    fuel_2 = models.IntegerField(db_column='FUEL_2')  # Field name made lowercase.
    fuel_1 = models.IntegerField(db_column='FUEL_1')  # Field name made lowercase.
    emergency = models.IntegerField(db_column='Emergency')  # Field name made lowercase.
    charging_alternator = models.IntegerField(db_column='Charging_Alternator')  # Field name made lowercase.
    door_open = models.IntegerField(db_column='DOOR_OPEN')  # Field name made lowercase.
    mains_r_phase_ok = models.IntegerField(db_column='Mains_R_Phase_Ok')  # Field name made lowercase.
    mains_y_phase_ok = models.IntegerField(db_column='Mains_Y_Phase_Ok')  # Field name made lowercase.
    mains_b_phase_ok = models.IntegerField(db_column='Mains_B_Phase_Ok')  # Field name made lowercase.
    mains_neutral_amp_ok = models.IntegerField(db_column='Mains_Neutral_Amp_Ok')  # Field name made lowercase.
    dg_run_on_load = models.IntegerField(db_column='DG_Run_On_Load')  # Field name made lowercase.
    pre_heat = models.IntegerField(db_column='Pre_Heat')  # Field name made lowercase.
    bts_battery_low = models.IntegerField(db_column='BTS_Battery_Low')  # Field name made lowercase.
    mains_fail = models.IntegerField(db_column='Mains_Fail')  # Field name made lowercase.
    hrt = models.IntegerField(db_column='HRT')  # Field name made lowercase.
    fire_and_smoke = models.IntegerField(db_column='Fire_and_Smoke')  # Field name made lowercase.
    load_on_mains = models.IntegerField(db_column='Load_On_Mains')  # Field name made lowercase.
    load_on_genset = models.IntegerField(db_column='Load_On_Genset')  # Field name made lowercase.
    dg_top = models.IntegerField(db_column='DG _top')  # Field name made lowercase. Field renamed to remove unsuitable characters.
    dg_start = models.IntegerField(db_column='DG_Start')  # Field name made lowercase.
    av_lamp = models.IntegerField(db_column='AV_Lamp')  # Field name made lowercase.
    dg_fail_to_stop = models.IntegerField(db_column='DG_Fail_to_stop')  # Field name made lowercase.
    dg_fail_to_start = models.IntegerField(db_column='DG_Fail_To_Start')  # Field name made lowercase.
    dg_over_load = models.IntegerField(db_column='DG_Over_Load')  # Field name made lowercase.
    dg_over_speed = models.IntegerField(db_column='DG_Over_Speed')  # Field name made lowercase.
    dg_battery_low = models.IntegerField(db_column='DG_Battery_Low')  # Field name made lowercase.
    hooter = models.IntegerField(db_column='Hooter')  # Field name made lowercase.
    created_dt = models.DateTimeField()

    class Meta:
        managed = False
        db_table = 'vnt_amf_alarm'
        
        
        
class AmfAmintel4DeviceLogs(models.Model):
    log_id = models.AutoField(primary_key=True)
    imei = models.CharField(max_length=20)
    created_at = models.DateTimeField()
    fire_smoke = models.IntegerField(blank=True, null=True)
    shelter_door_open = models.IntegerField(blank=True, null=True)
    mains_fail = models.IntegerField(blank=True, null=True)
    site_on_battery = models.IntegerField(blank=True, null=True)
    load_on_dg = models.IntegerField(blank=True, null=True)
    low_battery_voltage = models.IntegerField(blank=True, null=True)
    gen_fail_to_start = models.IntegerField(blank=True, null=True)
    gen_common_fault = models.IntegerField(blank=True, null=True)
    gen_fail_to_stop = models.IntegerField(blank=True, null=True)
    llop_fault = models.IntegerField(blank=True, null=True)
    gen_alternator_fault = models.IntegerField(blank=True, null=True)
    low_fuel_at_15_percent = models.IntegerField(blank=True, null=True)
    room_temp_high = models.IntegerField(blank=True, null=True)
    char_over_temp_protect = models.IntegerField(blank=True, null=True)
    dischar_over_temp_protect = models.IntegerField(blank=True, null=True)
    low_temp_protect = models.IntegerField(blank=True, null=True)
    gen_idle_run = models.IntegerField(blank=True, null=True)
    neutral_fail = models.IntegerField(blank=True, null=True)
    mains_on_battery_discharge = models.IntegerField(blank=True, null=True)
    gen_overload = models.IntegerField(blank=True, null=True)
    gen_battery_low = models.IntegerField(blank=True, null=True)
    tampering = models.IntegerField(blank=True, null=True)
    cabinet_temp_high = models.IntegerField(blank=True, null=True)
    spd_fail = models.IntegerField(blank=True, null=True)
    mains_overload = models.IntegerField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'amf_AMINTEL4_device_logs'

class RmsCommonTableHistory(models.Model):
    site_id = models.CharField(max_length=255, blank=True, null=True)
    site_name = models.CharField(max_length=255, blank=True, null=True)
    state_name = models.CharField(max_length=255, blank=True, null=True)
    dist_name = models.CharField(max_length=255, blank=True, null=True)
    cluster_name = models.CharField(max_length=255, blank=True, null=True)
    updated_dt = models.DateTimeField(blank=True, null=True)
    imei = models.CharField(max_length=255, blank=True, null=True)
    btsbattvolt = models.DecimalField(db_column='btsBattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainsvoltr = models.DecimalField(db_column='mainsVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainsvolty = models.DecimalField(db_column='mainsVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainsvoltb = models.DecimalField(db_column='mainsVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mains_frequency = models.DecimalField(db_column='Mains_Frequency', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvoltr = models.DecimalField(db_column='dgVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvolty = models.DecimalField(db_column='dgVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgvoltb = models.DecimalField(db_column='dgVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgfreq = models.DecimalField(db_column='dgFreq', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhmains = models.DecimalField(db_column='kwhMains', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhdg1 = models.DecimalField(db_column='kwhDG1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhdg2 = models.DecimalField(db_column='kwhDG2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhbts = models.DecimalField(db_column='kwhBTS', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch1 = models.DecimalField(db_column='curCH1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch2 = models.DecimalField(db_column='curCH2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch3 = models.DecimalField(db_column='curCH3', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    curch4 = models.DecimalField(db_column='curCH4', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    alarmdata1 = models.CharField(db_column='alarmData1', max_length=255, blank=True, null=True)  # Field name made lowercase.
    alarmdata2 = models.CharField(db_column='alarmData2', max_length=255, blank=True, null=True)  # Field name made lowercase.
    alarmdata3 = models.CharField(db_column='alarmData3', max_length=255, blank=True, null=True)  # Field name made lowercase.
    alarmdata4 = models.CharField(db_column='alarmData4', max_length=255, blank=True, null=True)  # Field name made lowercase.
    companyname = models.CharField(db_column='companyName', max_length=255, blank=True, null=True)  # Field name made lowercase.
    productid = models.CharField(db_column='productId', max_length=255, blank=True, null=True)  # Field name made lowercase.
    softwarever = models.CharField(db_column='softwareVer', max_length=255, blank=True, null=True)  # Field name made lowercase.
    hardwarever = models.CharField(db_column='hardwareVer', max_length=255, blank=True, null=True)  # Field name made lowercase.
    timehh = models.IntegerField(db_column='timeHH', blank=True, null=True)  # Field name made lowercase.
    timemm = models.IntegerField(db_column='timeMM', blank=True, null=True)  # Field name made lowercase.
    timess = models.IntegerField(db_column='timeSS', blank=True, null=True)  # Field name made lowercase.
    datedd = models.IntegerField(db_column='dateDD', blank=True, null=True)  # Field name made lowercase.
    datemm = models.IntegerField(db_column='dateMM', blank=True, null=True)  # Field name made lowercase.
    dateyy = models.IntegerField(db_column='dateYY', blank=True, null=True)  # Field name made lowercase.
    dg2lcuvoltr = models.DecimalField(db_column='dg2LcuVoltR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcuvolty = models.DecimalField(db_column='dg2LcuVoltY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcuvoltb = models.DecimalField(db_column='dg2LcuVoltB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscurr = models.DecimalField(db_column='mainsCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscury = models.DecimalField(db_column='mainsCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainscurb = models.DecimalField(db_column='mainsCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    mainstotalkw = models.DecimalField(db_column='mainsTotalkw', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgtotalkw = models.DecimalField(db_column='dgTotalkw', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcurr = models.DecimalField(db_column='dgCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcury = models.DecimalField(db_column='dgCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgcurb = models.DecimalField(db_column='dgCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucurr = models.DecimalField(db_column='dg2LcuCurR', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucury = models.DecimalField(db_column='dg2LcuCurY', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2lcucurb = models.DecimalField(db_column='dg2LcuCurB', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    btsbattcur = models.DecimalField(db_column='btsBattCur', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dgbattvolt = models.DecimalField(db_column='dgBattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    dg2battvolt = models.DecimalField(db_column='dg2BattVolt', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    room_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    temperature2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    systemmodepiu = models.CharField(db_column='systemModePIU', max_length=255, blank=True, null=True)  # Field name made lowercase.
    kwhoperator1 = models.DecimalField(db_column='kwhOperator1', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator2 = models.DecimalField(db_column='kwhOperator2', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator3 = models.DecimalField(db_column='kwhOperator3', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    kwhoperator4 = models.DecimalField(db_column='kwhOperator4', max_digits=10, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    lcudg2freq = models.CharField(db_column='lcuDg2Freq', max_length=255, blank=True, null=True)  # Field name made lowercase.
    source_table = models.CharField(db_column='Source_Table', max_length=255, blank=True, null=True)  # Field name made lowercase.
    source_detail = models.CharField(db_column='Source_Detail', max_length=255, blank=True, null=True)  # Field name made lowercase.
    battery_lvd_trip_setting = models.DecimalField(db_column='Battery_LVD_Trip_Setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    load_lvd_trip_setting = models.DecimalField(db_column='Load_LVD_Trip_Setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    battery_low_alarm_setting = models.DecimalField(db_column='Battery_Low_alarm_setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    vrla_ah_setting = models.DecimalField(db_column='VRLA_AH_Setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    vrla_charging_current_setting = models.DecimalField(db_column='VRLA_charging_current_setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    each_lib_charging_current_setting = models.DecimalField(db_column='Each_LIB_charging_current_setting', max_digits=20, decimal_places=2, blank=True, null=True)  # Field name made lowercase.
    created_dt = models.DateTimeField()
    status = models.IntegerField()

    class Meta:
        managed = False
        db_table = 'rms_common_table_history'
        
        
        
        

class RmsSiteIncData(models.Model):
    timestamp = models.CharField(db_column='Timestamp', max_length=255, blank=True, null=True)  # Field name made lowercase.
    email_address = models.CharField(db_column='Email_Address', max_length=255, blank=True, null=True)  # Field name made lowercase.
    site_name = models.CharField(db_column='Site_Name', max_length=255, blank=True, null=True)  # Field name made lowercase.
    site_global_id = models.CharField(db_column='Site_Global_ID', max_length=255, blank=True, null=True)  # Field name made lowercase.
    imei_number = models.CharField(unique=True, max_length=255)
    site_type = models.CharField(db_column='Site_Type', max_length=255, blank=True, null=True)  # Field name made lowercase.
    fire_and_smoke_alarms_working = models.CharField(db_column='Fire_and_Smoke_Alarms_Working', max_length=255, blank=True, null=True)  # Field name made lowercase.
    site_visiting_date = models.CharField(db_column='Site_visiting_Date', max_length=255, blank=True, null=True)  # Field name made lowercase.
    is_external_daem_in_use = models.CharField(db_column='Is_External_DAEM_in_Use', max_length=255, blank=True, null=True)  # Field name made lowercase.
    dcem_make_and_type = models.CharField(db_column='DCEM_Make_and_Type', max_length=255, blank=True, null=True)  # Field name made lowercase.
    is_dcem_connected_with_rms = models.CharField(db_column='Is_DCEM_Connected_with_RMS', max_length=255, blank=True, null=True)  # Field name made lowercase.
    operator_1_name = models.CharField(db_column='Operator_1_Name', max_length=255, blank=True, null=True)  # Field name made lowercase.
    dcem_channel_number_for_operator_1 = models.CharField(db_column='DCEM_Channel_Number_for_operator_1', max_length=255, blank=True, null=True)  # Field name made lowercase.
    technology_for_operator_1 = models.CharField(db_column='Technology_for_Operator_1', max_length=255, blank=True, null=True)  # Field name made lowercase.
    operator_2_name = models.CharField(db_column='Operator_2_Name', max_length=255, blank=True, null=True)  # Field name made lowercase.
    dcem_channel_number_for_operator_2 = models.CharField(db_column='DCEM_Channel_Number_for_operator_2', max_length=255, blank=True, null=True)  # Field name made lowercase.
    technology_for_operator_2 = models.CharField(db_column='Technology_for_Operator_2', max_length=255, blank=True, null=True)  # Field name made lowercase.
    operator_3_name = models.CharField(db_column='Operator_3_Name', max_length=255, blank=True, null=True)  # Field name made lowercase.
    dcem_channel_number_for_operator_3 = models.CharField(db_column='DCEM_Channel_Number_for_operator_3', max_length=255, blank=True, null=True)  # Field name made lowercase.
    technology_for_operator_3 = models.CharField(db_column='Technology_for_Operator_3', max_length=255, blank=True, null=True)  # Field name made lowercase.
    operator_4_name = models.CharField(db_column='Operator_4_Name', max_length=255, blank=True, null=True)  # Field name made lowercase.
    dcem_channel_number_for_operator_4 = models.CharField(db_column='DCEM_Channel_Number_for_operator_4', max_length=255, blank=True, null=True)  # Field name made lowercase.
    technology_for_operator_4 = models.CharField(db_column='Technology_for_Operator_4', max_length=255, blank=True, null=True)  # Field name made lowercase.
    number_of_amf_units = models.CharField(db_column='Number_of_AMF_Units', max_length=255, blank=True, null=True)  # Field name made lowercase.
    serial_no = models.CharField(db_column='Serial_no', max_length=255, blank=True, null=True)  # Field name made lowercase.
    modal_no = models.CharField(db_column='Modal_no', max_length=255, blank=True, null=True)  # Field name made lowercase.
    fg_code = models.CharField(db_column='FG_Code', max_length=255, blank=True, null=True)  # Field name made lowercase.
    type_and_make = models.CharField(db_column='Type_and_Make', max_length=255, blank=True, null=True)  # Field name made lowercase.
    rating_in_kw = models.CharField(db_column='Rating_in_KW', max_length=255, blank=True, null=True)  # Field name made lowercase.
    controller_type = models.CharField(db_column='Controller_Type', max_length=255, blank=True, null=True)  # Field name made lowercase.
    software_version = models.CharField(db_column='Software_Version', max_length=255, blank=True, null=True)  # Field name made lowercase.
    number_of_smps_units = models.CharField(db_column='Number_of_SMPS_Units', max_length=255, blank=True, null=True)  # Field name made lowercase.
    for_smps_1 = models.CharField(db_column='For_SMPS_1', max_length=255, blank=True, null=True)  # Field name made lowercase.
    serial_no_of_smps_1 = models.CharField(db_column='Serial_no_of_SMPS_1', max_length=255, blank=True, null=True)  # Field name made lowercase.
    fg_code_of_smps_1 = models.CharField(db_column='FG_Code_of_SMPS_1', max_length=255, blank=True, null=True)  # Field name made lowercase.
    controller_type_smps_1 = models.CharField(db_column='Controller_Type_SMPS_1', max_length=255, blank=True, null=True)  # Field name made lowercase.
    software_version_smps_1 = models.CharField(db_column='Software_Version_SMPS_1', max_length=255, blank=True, null=True)  # Field name made lowercase.
    rating_in_kw_of_smps_1 = models.CharField(db_column='Rating_in_KW_of_SMPS_1', max_length=255, blank=True, null=True)  # Field name made lowercase.
    dcem_used_smps_1 = models.CharField(db_column='DCEM_Used_SMPS_1', max_length=255, blank=True, null=True)  # Field name made lowercase.
    for_smps_2 = models.CharField(db_column='For_SMPS_2', max_length=255, blank=True, null=True)  # Field name made lowercase.
    serial_no_smps_2 = models.CharField(db_column='Serial_no_SMPS_2', max_length=255, blank=True, null=True)  # Field name made lowercase.
    fg_code_of_smps_2 = models.CharField(db_column='FG_Code_of_SMPS_2', max_length=255, blank=True, null=True)  # Field name made lowercase.
    controller_type_smps_2 = models.CharField(db_column='Controller_Type_SMPS_2', max_length=255, blank=True, null=True)  # Field name made lowercase.
    software_version_smps_2 = models.CharField(db_column='Software_Version_SMPS_2', max_length=255, blank=True, null=True)  # Field name made lowercase.
    rating_in_kw_of_smps_2 = models.CharField(db_column='Rating_in_KW_of_SMPS_2', max_length=255, blank=True, null=True)  # Field name made lowercase.
    dcem_used_smps_2 = models.CharField(db_column='DCEM_Used_SMPS_2', max_length=255, blank=True, null=True)  # Field name made lowercase.
    number_of_battery_banks = models.CharField(db_column='Number_of_Battery_Banks', max_length=255, blank=True, null=True)  # Field name made lowercase.
    battery_bank_capacity_in_ah = models.CharField(db_column='Battery_Bank_Capacity_in_AH', max_length=255, blank=True, null=True)  # Field name made lowercase.
    battery_bank_2_capacity_in_ah = models.CharField(db_column='Battery_Bank_2_Capacity_in_AH', max_length=255, blank=True, null=True)  # Field name made lowercase.
    battery_bank_3_capacity_in_ah = models.CharField(db_column='Battery_Bank_3_Capacity_in_AH', max_length=255, blank=True, null=True)  # Field name made lowercase.
    battery_bank_4_capacity_in_ah = models.CharField(db_column='Battery_Bank_4_Capacity_in_AH', max_length=255, blank=True, null=True)  # Field name made lowercase.
    battery_type = models.CharField(db_column='Battery_Type', max_length=255, blank=True, null=True)  # Field name made lowercase.
    total_ah = models.CharField(db_column='Total_ah', max_length=10)  # Field name made lowercase.
    parallel = models.CharField(db_column='Parallel', max_length=10)  # Field name made lowercase.
    year = models.CharField(max_length=10)
    backup = models.CharField(db_column='Backup', max_length=10)  # Field name made lowercase.
    make_model_type = models.CharField(db_column='Make_Model_Type', max_length=255, blank=True, null=True)  # Field name made lowercase.
    voltage_v = models.CharField(db_column='Voltage_V', max_length=255, blank=True, null=True)  # Field name made lowercase.
    different_ratings_of_bb_in_parallel = models.CharField(db_column='Different_Ratings_of_BB_in_Parallel', max_length=255, blank=True, null=True)  # Field name made lowercase.
    battery_serial_no = models.CharField(db_column='Battery_Serial_no', max_length=255, blank=True, null=True)  # Field name made lowercase.
    battery_model_no = models.CharField(db_column='Battery_Model_no', max_length=255, blank=True, null=True)  # Field name made lowercase.
    battery_make_and_type = models.CharField(db_column='Battery_Make_and_Type', max_length=255, blank=True, null=True)  # Field name made lowercase.
    dg_phase_available = models.CharField(db_column='DG_Phase_Available', max_length=255, blank=True, null=True)  # Field name made lowercase.
    dg_voltage_in_volts = models.CharField(db_column='DG_Voltage_in_Volts', max_length=255, blank=True, null=True)  # Field name made lowercase.
    installation_notes_remarks = models.CharField(db_column='Installation_Notes_Remarks', max_length=255, blank=True, null=True)  # Field name made lowercase.
    is_mode_bus_option_present_in_daem = models.CharField(db_column='Is_Mode_Bus_Option_Present_in_DAEM', max_length=255, blank=True, null=True)  # Field name made lowercase.
    number_of_channels_in_dcem = models.CharField(db_column='Number_of_Channels_in_DCEM', max_length=255, blank=True, null=True)  # Field name made lowercase.
    create_dt = models.DateTimeField()
    number_of_alarms = models.IntegerField(blank=True, null=True)
    alarms_configured = models.TextField(blank=True, null=True)
    other_alarms_configured = models.TextField(blank=True, null=True)
    dg_presence = models.CharField(max_length=225, blank=True, null=True)
    eb_presence = models.CharField(max_length=225, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'rms_site_inc_data'
        
        

   


class TiVoiceCommunication(models.Model):
    id = models.AutoField(primary_key=True)
    event_id = models.IntegerField()
    imei = models.CharField(max_length=30)
    number = models.CharField(max_length=20)
    site_id = models.CharField(max_length=50)
    voltage = models.DecimalField(max_digits=10, decimal_places=2, null=True, blank=True)
    temp = models.DecimalField(max_digits=10, decimal_places=2, null=True, blank=True)
    msg = models.CharField(max_length=600, null=True, blank=True)
    create_dt = models.DateTimeField(auto_now_add=True)  # CURRENT_TIMESTAMP
    call_try = models.PositiveSmallIntegerField(default=0)
    lead_id = models.IntegerField(null=True, blank=True)
    call_status = models.PositiveSmallIntegerField(default=0)
    list_id = models.IntegerField(null=True, blank=True)
    call_result = models.CharField(max_length=40, null=True, blank=True)
    call_result_1 = models.CharField(max_length=30, null=True, blank=True)
    call_time = models.DateTimeField(null=True, blank=True)
    iams_change = models.IntegerField(default=0)
    tpms_change = models.IntegerField(default=0)
    intim_id = models.IntegerField(null=True, blank=True)
    level = models.IntegerField(null=True, blank=True)

    class Meta:
        db_table = 'ti_voice_communication'
        indexes = [
            models.Index(fields=['event_id']),
            models.Index(fields=['imei']),
            models.Index(fields=['level']),
        ]
class MqttRecMessages(models.Model):
    topic = models.CharField(max_length=30, blank=True, null=True)
    device = models.CharField(max_length=50, blank=True, null=True)
    imei = models.CharField(max_length=50)
    base64_data = models.TextField(blank=True, null=True)
    source_dt = models.DateTimeField()
    tpms = models.IntegerField()
    iams = models.IntegerField()
    vin = models.DecimalField(max_digits=10, decimal_places=2)
    vbat = models.DecimalField(max_digits=10, decimal_places=2)
    sig = models.IntegerField()
    created_at = models.DateTimeField()
    rec_topic = models.CharField(max_length=255)
    rec_payload = models.TextField(db_collation='utf8mb4_bin')
    status = models.IntegerField()

    class Meta:
        managed = False
        db_table = 'mqtt_rec_messages'
        
        
class OrSettingParameter(models.Model):
    imei = models.CharField(max_length=20)
    device_name = models.CharField(max_length=10)

    Battery_LVD_Trip_Setting = models.DecimalField(
        max_digits=20, decimal_places=2, null=True, blank=True
    )
    Load_LVD_Trip_Setting = models.DecimalField(
        max_digits=20, decimal_places=2, null=True, blank=True
    )
    Battery_Low_alarm_setting = models.DecimalField(
        max_digits=20, decimal_places=2, null=True, blank=True
    )
    VRLA_AH_Setting = models.DecimalField(
        max_digits=20, decimal_places=2, null=True, blank=True
    )
    VRLA_charging_current_setting = models.DecimalField(
        max_digits=20, decimal_places=2, null=True, blank=True
    )
    Each_LIB_charging_current_setting = models.DecimalField(
        max_digits=20, decimal_places=2, null=True, blank=True
    )

    created_at = models.DateTimeField(auto_now_add=True)
    status = models.IntegerField(default=1)

    class Meta:
        db_table = 'or_setting_parameter'

    def __str__(self):
        return f"{self.device_name} ({self.imei})"




from django.utils import timezone

class MqttCommandRequest(models.Model):
    """
    Single table to track all MQTT command requests and responses
    Connection: third_db (same as mqtt_temp_request and mqtt_response_main_data)
    """
    # Device Information
    imei = models.CharField(max_length=50, db_index=True)
    device_name = models.CharField(max_length=100, blank=True, null=True)
    topic = models.CharField(max_length=255)
    
    # Command Details
    command_type = models.CharField(max_length=50)  # PARAM, REBOOT, HOOTER_ON, etc.
    payload = models.TextField()  # JSON payload sent to device
    
    # Status Tracking
    STATUS_CHOICES = [
        ('pending', 'Pending'),      # Waiting to be sent
        ('sent', 'Sent'),            # Sent to device, waiting for ACK
        ('ack', 'Acknowledged'),     # ACK received (MQRECV)
        ('success', 'Success'),      # Response received (RESPONSE)
        ('failed', 'Failed'),        # Failed after retries
        ('timeout', 'Timeout'),      # No response within time limit
    ]
    status = models.CharField(max_length=20, default='pending', choices=STATUS_CHOICES)
    
    # Response Tracking
    ack_received = models.BooleanField(default=False)  # MQRECV received
    ack_received_at = models.DateTimeField(null=True, blank=True)
    
    response_received = models.BooleanField(default=False)  # RESPONSE received
    response_payload = models.TextField(blank=True, null=True)  # Response from device
    response_received_at = models.DateTimeField(null=True, blank=True)
    
    # Timestamps
    created_at = models.DateTimeField(auto_now_add=True)  # When command was created
    sent_at = models.DateTimeField(null=True, blank=True)  # When sent to MQTT
    completed_at = models.DateTimeField(null=True, blank=True)  # When fully completed
    
    # Retry Logic
    retry_count = models.IntegerField(default=0)
    max_retries = models.IntegerField(default=3)
    next_retry_at = models.DateTimeField(null=True, blank=True)
    
    # Error Tracking
    error_message = models.TextField(blank=True, null=True)
    last_error_at = models.DateTimeField(null=True, blank=True)
    
    # Metadata
    created_by = models.CharField(max_length=50, blank=True, null=True)  # User who created
    notes = models.TextField(blank=True, null=True)  # Additional notes
    
    class Meta:
        managed = False  # Let Django manage this table
        db_table = 'mqtt_command_request'
        ordering = ['-created_at']
        indexes = [
            models.Index(fields=['imei', 'status']),
            models.Index(fields=['status', 'created_at']),
            models.Index(fields=['next_retry_at']),
        ]
    
    def __str__(self):
        return f"{self.imei} - {self.command_type} - {self.status}"
    
    def is_complete(self):
        """Check if command is in final state"""
        return self.status in ['success', 'failed', 'timeout']
    
    def should_retry(self):
        """Check if command should be retried"""
        return (
            self.status in ['pending', 'sent', 'timeout'] and
            self.retry_count < self.max_retries and
            not self.is_complete()
        )


class  SmverBms1DeviceLogs(models.Model):
    imei = models.CharField(max_length=50)
    device_name = models.CharField(max_length=50)

    Battery_LVD_Trip_Voltage = models.DecimalField(
        max_digits=10, decimal_places=1, null=True, blank=True
    )
    Load_LVD_Trip_Voltage = models.DecimalField(
        max_digits=10, decimal_places=1, null=True, blank=True
    )
    BLVD_Reconnect_Voltage = models.DecimalField(
        max_digits=10, decimal_places=1, null=True, blank=True
    )
    LLVD_Reconnect_Voltage = models.DecimalField(
        max_digits=10, decimal_places=1, null=True, blank=True
    )
    DC_Low_Voltage = models.DecimalField(
        max_digits=10, decimal_places=1, null=True, blank=True
    )
    DC_High_Voltage = models.DecimalField(
        max_digits=10, decimal_places=1, null=True, blank=True
    )

    Battery_Type = models.CharField(
        max_length=30, null=True, blank=True
    )
    Battery_Capacity = models.IntegerField(
        null=True, blank=True
    )

    Battery_Charging_Limit_in_perc_of_AH = models.DecimalField(
        max_digits=10, decimal_places=3, null=True, blank=True
    )
    Battery_Over_Charging_Limit_in_perc_of_AH = models.DecimalField(
        max_digits=10, decimal_places=3, null=True, blank=True
    )

    Temperature_Compensation_Base_Temperature = models.IntegerField(
        null=True, blank=True
    )
    Temperature_Compensation_Coefficient = models.IntegerField(
        null=True, blank=True
    )

    Float_Voltage = models.DecimalField(
        max_digits=10, decimal_places=2, null=True, blank=True
    )
    Boost_Voltage = models.DecimalField(
        max_digits=10, decimal_places=2, null=True, blank=True
    )

    Boost_Battery_Capacity_in_perc = models.DecimalField(
        max_digits=10, decimal_places=3, null=True, blank=True
    )
    Boost_Start_Amp_in_perc_of_Batt_AH = models.DecimalField(
        max_digits=10, decimal_places=3, null=True, blank=True
    )
    Boost_Stop_Amp_perc_of_Batt_AH = models.DecimalField(
        max_digits=10, decimal_places=3, null=True, blank=True
    )

    Boost_Stop_Min_Duration = models.IntegerField(
        null=True, blank=True
    )
    Boost_Max_Duration = models.IntegerField(
        null=True, blank=True
    )

    Equalize_duration = models.IntegerField(
        null=True, blank=True
    )
    Equalize_Interval = models.IntegerField(
        null=True, blank=True
    )

    created_dt = models.DateTimeField(auto_now_add=True)
    status = models.IntegerField(default=1)

    class Meta:
        db_table = 'smver_bms_1_device_logs'  # change if your actual table name is different

    def __str__(self):
        return f"{self.device_name} ({self.imei})"
        
        
        
        
        
class RmsEnergyLog(models.Model):
    id = models.BigAutoField(primary_key=True)
    site_id = models.CharField(max_length=50, null=True, blank=True)
    site_name = models.CharField(max_length=255, null=True, blank=True)
    imei = models.CharField(max_length=50, null=True, blank=True)
    updated_dt = models.DateTimeField(null=True, blank=True)
    mains_total_run_hours = models.DecimalField(
        max_digits=12, decimal_places=2, null=True, blank=True,
        db_column='Mains_Total_RUN_Hours'
    )
    mains_1_phase_hours = models.DecimalField(
        max_digits=12, decimal_places=2, null=True, blank=True,
        db_column='Mains_1_Phase_Hours'
    )
    mains_2_phase_hours = models.DecimalField(
        max_digits=12, decimal_places=2, null=True, blank=True,
        db_column='Mains_2_Phase_Hours'
    )
    mains_3_phase_hours = models.DecimalField(
        max_digits=12, decimal_places=2, null=True, blank=True,
        db_column='Mains_3_Phase_Hours'
    )
    dg_run_hours = models.DecimalField(
        max_digits=12, decimal_places=2, null=True, blank=True,
        db_column='Dg_Run_Hours'
    )
    bts_total_run_hours = models.DecimalField(
        max_digits=12, decimal_places=2, null=True, blank=True,
        db_column='BTS_Total_Run_Hours'
    )
    solar_energy = models.DecimalField(
        max_digits=10, decimal_places=2, null=True, blank=True,
        db_column='Solar_energy'
    )
    solar_run_hours = models.DecimalField(
        max_digits=12, decimal_places=2, null=True, blank=True,
        db_column='Solar_Run_hours'
    )
    solar_eb_run_hours = models.DecimalField(
        max_digits=12, decimal_places=2, null=True, blank=True,
        db_column='Solar_EB_RUN_Hours'
    )
    solar_dg_run_hours = models.DecimalField(
        max_digits=12, decimal_places=2, null=True, blank=True,
        db_column='Solar_DG_RUN_Hours'
    )
    solar_bb_run_hours = models.DecimalField(
        max_digits=12, decimal_places=2, null=True, blank=True,
        db_column='Solar_BB_RUN_Hours'
    )
    source_detail = models.CharField(
        max_length=50, null=True, blank=True,
        db_column='Source_Detail'
    )
    created_dt = models.DateTimeField(auto_now_add=True)

    class Meta:
        db_table = 'rms_energy_logs'
        managed = False
        ordering = ['-updated_dt']

    def __str__(self):
        return f"{self.site_name} - {self.updated_dt}"
        
        
        
#--------------------Fifth_db tables------------------------------------------------------------


#------------------------------------------------------------------------------------------------


#                         database of 46 server 


#------------------------------------------------------------------------------------------------


#------------------------------------------------------------------------------------------------



class LiveAlarms(models.Model):
    id = models.BigAutoField(primary_key=True)
    alarm_name = models.CharField(max_length=200)
    table_name = models.CharField(max_length=100)
    column_name = models.CharField(max_length=200)
    site_id = models.CharField(max_length=100, blank=True, null=True)
    imei = models.CharField(max_length=100, blank=True, null=True)
    start_value = models.CharField(max_length=20, default='1')
    end_value = models.CharField(max_length=20, blank=True, null=True)
    start_time = models.DateTimeField(auto_now_add=True)
    end_time = models.DateTimeField(blank=True, null=True)
    duration = models.CharField(max_length=50, blank=True, null=True)
    status = models.CharField(max_length=10, default='OPEN')
    start_volt = models.FloatField()
    end_volt = models.FloatField()

    class Meta:
        managed = False
        db_table = 'live_alarms'


class OrionIpmsAlarms(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=50, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    fir_smoke = models.IntegerField(blank=True, null=True)
    shelter_door_open = models.IntegerField(blank=True, null=True)
    mains_fail = models.IntegerField(blank=True, null=True)
    site_on_battery = models.IntegerField(blank=True, null=True)
    load_on_dg = models.IntegerField(blank=True, null=True)
    low_battery_voltage = models.IntegerField(blank=True, null=True)
    gen_fail_to_start = models.IntegerField(blank=True, null=True)
    gen_common_fault = models.IntegerField(blank=True, null=True)
    gen_fail_to_stop = models.IntegerField(blank=True, null=True)
    llop_fault = models.IntegerField(blank=True, null=True)
    gen_alternator_fault = models.IntegerField(blank=True, null=True)
    low_fuel_level = models.IntegerField(blank=True, null=True)
    shelter_temp_high = models.IntegerField(blank=True, null=True)
    gen_idle_run = models.IntegerField(blank=True, null=True)
    neutral_fail = models.IntegerField(blank=True, null=True)
    mains_on_battery_discharge = models.IntegerField(blank=True, null=True)
    gen_overload = models.IntegerField(blank=True, null=True)
    gen_battery_low = models.IntegerField(blank=True, null=True)
    ipms_tampering = models.IntegerField(blank=True, null=True)
    cabinet_temp_high = models.IntegerField(blank=True, null=True)
    spd_fail = models.IntegerField(blank=True, null=True)
    opco1_lvd = models.IntegerField(blank=True, null=True)
    opco2_lvd = models.IntegerField(blank=True, null=True)
    opco3_lvd = models.IntegerField(blank=True, null=True)
    opco4_lvd = models.IntegerField(blank=True, null=True)
    battery_lvd = models.IntegerField(blank=True, null=True)
    single_rectifier_fail = models.IntegerField(blank=True, null=True)
    multiple_rectifier_fail = models.IntegerField(blank=True, null=True)
    mains_on = models.IntegerField(blank=True, null=True)
    dg_on = models.IntegerField(blank=True, null=True)
    batt_high_temp = models.IntegerField(blank=True, null=True)
    batt_temp_sensor = models.IntegerField(blank=True, null=True)
    battery_fuse_fail = models.IntegerField(blank=True, null=True)
    load_fuse_fail = models.IntegerField(blank=True, null=True)
    float_mode = models.IntegerField(blank=True, null=True)
    boost_mode = models.IntegerField(blank=True, null=True)
    equalize_mode = models.IntegerField(blank=True, null=True)
    equalize_inprogress = models.IntegerField(blank=True, null=True)
    equalize_not_done = models.IntegerField(blank=True, null=True)
    lib_comm_fail = models.IntegerField(blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_ipms_alarms'


class OrionIpmsParameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    smps_product_serial_no = models.CharField(max_length=100, blank=True, null=True)
    mains_voltage_r_phase = models.CharField(max_length=100, blank=True, null=True)
    mains_voltage_y_phase = models.CharField(max_length=100, blank=True, null=True)
    mains_voltage_b_phase = models.CharField(max_length=100, blank=True, null=True)
    mains_freq_r_phase = models.CharField(max_length=100, blank=True, null=True)
    mains_freq_b_phase = models.CharField(max_length=100, blank=True, null=True)
    mains_freq_r_phase_2 = models.CharField(max_length=100, blank=True, null=True)
    dg_voltage_r_phase = models.CharField(max_length=100, blank=True, null=True)
    dg_voltage_y_phase = models.CharField(max_length=100, blank=True, null=True)
    dg_voltage_b_phase = models.CharField(max_length=100, blank=True, null=True)
    dg_freq = models.CharField(max_length=100, blank=True, null=True)
    mains_current_r_phase = models.CharField(max_length=100, blank=True, null=True)
    mains_current_y_phase = models.CharField(max_length=100, blank=True, null=True)
    mains_current_b_phase = models.CharField(max_length=100, blank=True, null=True)
    mains_run_hrs = models.CharField(max_length=100, blank=True, null=True)
    dg_run_hrs = models.CharField(max_length=100, blank=True, null=True)
    battery_run_hrs = models.CharField(max_length=100, blank=True, null=True)
    mains_power_r_in_kw = models.CharField(max_length=100, blank=True, null=True)
    mains_power_y_in_kw = models.CharField(max_length=100, blank=True, null=True)
    mains_power_b_in_kw = models.CharField(max_length=100, blank=True, null=True)
    mains_total_power_in_kw = models.CharField(max_length=100, blank=True, null=True)
    dg_power_in_kw = models.CharField(max_length=100, blank=True, null=True)
    mains_kwh = models.CharField(max_length=100, blank=True, null=True)
    mains_r_ph_kwh = models.CharField(max_length=100, blank=True, null=True)
    mains_y_ph_kwh = models.CharField(max_length=100, blank=True, null=True)
    mains_b_ph_kwh = models.CharField(max_length=100, blank=True, null=True)
    dg_kwh = models.CharField(max_length=100, blank=True, null=True)
    shelter_temperature = models.CharField(max_length=100, blank=True, null=True)
    cabinet_temperature = models.CharField(max_length=100, blank=True, null=True)
    battery_temperature = models.CharField(max_length=100, blank=True, null=True)
    dg_battery_voltage = models.CharField(max_length=100, blank=True, null=True)
    dg_current_r_phase = models.CharField(max_length=100, blank=True, null=True)
    dg_current_y_phase = models.CharField(max_length=100, blank=True, null=True)
    dg_current_b_phase = models.CharField(max_length=100, blank=True, null=True)
    smps_rectifier_modules_installed = models.CharField(max_length=100, blank=True, null=True)
    rectifier_1_serial_number = models.CharField(max_length=100, blank=True, null=True)
    rectifier_2_serial_number = models.CharField(max_length=100, blank=True, null=True)
    rectifier_3_serial_number = models.CharField(max_length=100, blank=True, null=True)
    rectifier_4_serial_number = models.CharField(max_length=100, blank=True, null=True)
    rectifier_5_serial_number = models.CharField(max_length=100, blank=True, null=True)
    rectifier_6_serial_number = models.CharField(max_length=100, blank=True, null=True)
    rectifier_voltage = models.CharField(max_length=100, blank=True, null=True)
    rectifier_current = models.CharField(max_length=100, blank=True, null=True)
    vrla_battery_capacity = models.CharField(max_length=100, blank=True, null=True)
    site_battery_current = models.CharField(max_length=100, blank=True, null=True)
    site_battery_voltage = models.CharField(max_length=100, blank=True, null=True)
    total_load_current = models.CharField(max_length=100, blank=True, null=True)
    channel_1_load_current = models.CharField(max_length=100, blank=True, null=True)
    channel_2_load_current = models.CharField(max_length=100, blank=True, null=True)
    channel_3_load_current = models.CharField(max_length=100, blank=True, null=True)
    channel_4_load_current = models.CharField(max_length=100, blank=True, null=True)
    rectifier_power_in_kw = models.CharField(max_length=100, blank=True, null=True)
    channel_1_power_in_watt = models.CharField(max_length=100, blank=True, null=True)
    channel_2_power_in_watt = models.CharField(max_length=100, blank=True, null=True)
    channel_3_power_in_watt = models.CharField(max_length=100, blank=True, null=True)
    channel_4_power_in_watt = models.CharField(max_length=100, blank=True, null=True)
    mains_run_hrs_2 = models.CharField(max_length=100, blank=True, null=True)
    battery_run_hrs_2 = models.CharField(max_length=100, blank=True, null=True)
    solar_current = models.CharField(max_length=100, blank=True, null=True)
    solar_voltage = models.CharField(max_length=100, blank=True, null=True)
    solar_rn_hrs = models.CharField(max_length=100, blank=True, null=True)
    solar_bb_rn_hrs = models.CharField(max_length=100, blank=True, null=True)
    solar_eb_rn_hrs = models.CharField(max_length=100, blank=True, null=True)
    solar_dg_rn_hrs = models.CharField(max_length=100, blank=True, null=True)
    solar_energy = models.CharField(max_length=100, blank=True, null=True)
    rectifier_energy = models.CharField(max_length=100, blank=True, null=True)
    site_battery_power_in_kw = models.CharField(max_length=100, blank=True, null=True)
    site_battery_kwh = models.CharField(max_length=100, blank=True, null=True)
    eipmstotalloadenergy = models.CharField(max_length=100, blank=True, null=True)
    channel_1_kwh = models.CharField(max_length=100, blank=True, null=True)
    channel_2_kwh = models.CharField(max_length=100, blank=True, null=True)
    channel_3_kwh = models.CharField(max_length=100, blank=True, null=True)
    channel_4_kwh = models.CharField(max_length=100, blank=True, null=True)
    mppt_installed = models.CharField(max_length=100, blank=True, null=True)
    active_mppt_modules = models.CharField(max_length=100, blank=True, null=True)
    total_lib_capacity = models.CharField(max_length=100, blank=True, null=True)
    mppt1_sr_no = models.CharField(max_length=100, blank=True, null=True)
    mppt2_sr_no = models.CharField(max_length=100, blank=True, null=True)
    mppt3_sr_no = models.CharField(max_length=100, blank=True, null=True)
    mppt4_sr_no = models.CharField(max_length=100, blank=True, null=True)
    mppt5_sr_no = models.CharField(max_length=100, blank=True, null=True)
    mppt1_energy = models.CharField(max_length=100, blank=True, null=True)
    mppt2_energy = models.CharField(max_length=100, blank=True, null=True)
    mppt3_energy = models.CharField(max_length=100, blank=True, null=True)
    mppt4_energy = models.CharField(max_length=100, blank=True, null=True)
    mppt5_energy = models.CharField(max_length=100, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_ipms_parameters'


class OrionIpmsSetParameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    dg_low_cutoff_set = models.CharField(max_length=100, blank=True, null=True)
    dg_high_cutoff_set = models.CharField(max_length=100, blank=True, null=True)
    dg_over_load_set = models.CharField(max_length=100, blank=True, null=True)
    dg_trigger_batt_volt_set = models.CharField(max_length=100, blank=True, null=True)
    eb_r_low_cutoff_set = models.CharField(max_length=100, blank=True, null=True)
    eb_y_low_cutoff_set = models.CharField(max_length=100, blank=True, null=True)
    eb_b_low_cutoff_set = models.CharField(max_length=100, blank=True, null=True)
    eb_r_low_cutin_set = models.CharField(max_length=100, blank=True, null=True)
    eb_ylow_cutin_set = models.CharField(max_length=100, blank=True, null=True)
    eb_b_low_cutin_set = models.CharField(max_length=100, blank=True, null=True)
    eb_r_high_cutoff_set = models.CharField(max_length=100, blank=True, null=True)
    eb_y_high_cutoff_set = models.CharField(max_length=100, blank=True, null=True)
    eb_b_high_cutoff_set = models.CharField(max_length=100, blank=True, null=True)
    eb_r_high_cutin_set = models.CharField(max_length=100, blank=True, null=True)
    eb_y_high_cutin_set = models.CharField(max_length=100, blank=True, null=True)
    eb_b_high_cutin_set = models.CharField(max_length=100, blank=True, null=True)
    battery_lvd_trip_set = models.CharField(max_length=100, blank=True, null=True)
    load1_lvd_trip_set = models.CharField(max_length=100, blank=True, null=True)
    load2_lvd_trip_set = models.CharField(max_length=100, blank=True, null=True)
    load3_lvd_trip_set = models.CharField(max_length=100, blank=True, null=True)
    load4_lvd_trip_set = models.CharField(max_length=100, blank=True, null=True)
    battery_low_voltage_set = models.CharField(max_length=100, blank=True, null=True)
    battery_ah_set = models.CharField(max_length=100, blank=True, null=True)
    vrla_battery_charging_set = models.CharField(max_length=100, blank=True, null=True)
    temp_comp_base_temp_set = models.CharField(max_length=100, blank=True, null=True)
    float_voltage_set = models.CharField(max_length=100, blank=True, null=True)
    boost_volatge_set = models.CharField(max_length=100, blank=True, null=True)
    equalize_volatge_set = models.CharField(max_length=100, blank=True, null=True)
    boost_start_amp_set = models.CharField(max_length=100, blank=True, null=True)
    boost_stop_amp_set = models.CharField(max_length=100, blank=True, null=True)
    boost_max_duration_set = models.CharField(max_length=100, blank=True, null=True)
    equalize_duration_set = models.CharField(max_length=100, blank=True, null=True)
    equalize_interval_set = models.CharField(max_length=100, blank=True, null=True)
    lib_max_batt_charging_set = models.CharField(max_length=100, blank=True, null=True)
    solar_vpgm_voltage_set = models.CharField(max_length=100, blank=True, null=True)
    lib_each_module_charging_set = models.CharField(max_length=100, blank=True, null=True)
    battery_lvd_trip_set_hysteresis = models.CharField(max_length=100, blank=True, null=True)
    load1_lvd_trip_set_hysteresis = models.CharField(max_length=100, blank=True, null=True)
    load2_lvd_trip_set_hysteresis = models.CharField(max_length=100, blank=True, null=True)
    load3_lvd_trip_set_hysteresis = models.CharField(max_length=100, blank=True, null=True)
    load4_lvd_trip_set_hysteresis = models.CharField(max_length=100, blank=True, null=True)
    battery_low_voltage_set_hysteresis = models.CharField(max_length=100, blank=True, null=True)
    vrla_charging_current_set = models.CharField(max_length=100, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_ipms_set_parameters'


class OrionLib10Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    packvoltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingkwh = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingkwh = models.CharField(max_length=100, blank=True, null=True)
    maximumcelltemeprature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_10_parameters'


class OrionLib11Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    packvoltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingkwh = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingkwh = models.CharField(max_length=100, blank=True, null=True)
    maximumcelltemeprature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_11_parameters'


class OrionLib12Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    packvoltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingkwh = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingkwh = models.CharField(max_length=100, blank=True, null=True)
    maximumcelltemeprature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_12_parameters'


class OrionLib13Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    packvoltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingkwh = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingkwh = models.CharField(max_length=100, blank=True, null=True)
    maximumcelltemeprature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_13_parameters'


class OrionLib14Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    packvoltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingkwh = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingkwh = models.CharField(max_length=100, blank=True, null=True)
    maximumcelltemeprature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_14_parameters'


class OrionLib15Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    packvoltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingkwh = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingkwh = models.CharField(max_length=100, blank=True, null=True)
    maximumcelltemeprature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)
    lib_chargecurrentlimit = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_15_parameters'


class OrionLib1Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    packvoltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingkwh = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingkwh = models.CharField(max_length=100, blank=True, null=True)
    maximumcelltemeprature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    internaltemperature = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_1_parameters'


class OrionLib2Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    voltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    chargekwh = models.CharField(max_length=100, blank=True, null=True)
    dischargekwh = models.CharField(max_length=100, blank=True, null=True)
    maxcelltemperature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    internaltemperature = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_2_parameters'


class OrionLib3Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    packvoltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingkwh = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingkwh = models.CharField(max_length=100, blank=True, null=True)
    maximumcelltemeprature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    internaltemperature = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_3_parameters'


class OrionLib4Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    voltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    chargekwh = models.CharField(max_length=100, blank=True, null=True)
    dischargekwh = models.CharField(max_length=100, blank=True, null=True)
    maxcelltemperature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    internaltemperature = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_4_parameters'


class OrionLib5Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    voltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    chargekwh = models.CharField(max_length=100, blank=True, null=True)
    dischargekwh = models.CharField(max_length=100, blank=True, null=True)
    maxcelltemperature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    internaltemperature = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_5_parameters'


class OrionLib6Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    voltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    chargekwh = models.CharField(max_length=100, blank=True, null=True)
    dischargekwh = models.CharField(max_length=100, blank=True, null=True)
    maxcelltemperature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    internaltemperature = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_6_parameters'


class OrionLib7Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    lib_7manufacturername = models.CharField(max_length=100, blank=True, null=True)
    lib_7current = models.CharField(max_length=100, blank=True, null=True)
    lib_7packvoltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7soc = models.CharField(max_length=100, blank=True, null=True)
    lib_7soh = models.CharField(max_length=100, blank=True, null=True)
    lib_7cumulativechargingkwh = models.CharField(max_length=100, blank=True, null=True)
    lib_7cumulativedischargingkwh = models.CharField(max_length=100, blank=True, null=True)
    lib_7maximumcelltemeprature = models.CharField(max_length=100, blank=True, null=True)
    lib_7cyclecount = models.CharField(max_length=100, blank=True, null=True)
    lib_7totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    lib_7serialnumber = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    lib_7celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    lib_7celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    lib_7celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    lib_7celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    lib_7celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    lib_7celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    lib_7bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    lib_7battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    lib_7minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    lib_7cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    lib_7batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    lib_7remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    lib_7estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    lib_7battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    lib_7battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    lib_7moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    lib_7cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    lib_7cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    lib_7bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    lib_7batt_status = models.CharField(max_length=100, blank=True, null=True)
    lib_7batt_warning = models.CharField(max_length=100, blank=True, null=True)
    lib_7batt_protection = models.CharField(max_length=100, blank=True, null=True)
    lib_7batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_7_parameters'


class OrionLib8Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    packvoltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingkwh = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingkwh = models.CharField(max_length=100, blank=True, null=True)
    maximumcelltemeprature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_8_parameters'


class OrionLib9Parameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    manufacturername = models.CharField(max_length=100, blank=True, null=True)
    current = models.CharField(max_length=100, blank=True, null=True)
    packvoltage = models.CharField(max_length=100, blank=True, null=True)
    soc = models.CharField(max_length=100, blank=True, null=True)
    soh = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingkwh = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingkwh = models.CharField(max_length=100, blank=True, null=True)
    maximumcelltemeprature = models.CharField(max_length=100, blank=True, null=True)
    cyclecount = models.CharField(max_length=100, blank=True, null=True)
    totalbatterycapacity = models.CharField(max_length=100, blank=True, null=True)
    serialnumber = models.CharField(max_length=100, blank=True, null=True)
    cell01voltage = models.CharField(max_length=100, blank=True, null=True)
    cell02voltage = models.CharField(max_length=100, blank=True, null=True)
    cell03voltage = models.CharField(max_length=100, blank=True, null=True)
    cell04voltage = models.CharField(max_length=100, blank=True, null=True)
    cell05voltage = models.CharField(max_length=100, blank=True, null=True)
    cell06voltage = models.CharField(max_length=100, blank=True, null=True)
    cell07voltage = models.CharField(max_length=100, blank=True, null=True)
    cell08voltage = models.CharField(max_length=100, blank=True, null=True)
    cell09voltage = models.CharField(max_length=100, blank=True, null=True)
    cell10voltage = models.CharField(max_length=100, blank=True, null=True)
    cell11voltage = models.CharField(max_length=100, blank=True, null=True)
    cell12voltage = models.CharField(max_length=100, blank=True, null=True)
    cell13voltage = models.CharField(max_length=100, blank=True, null=True)
    cell14voltage = models.CharField(max_length=100, blank=True, null=True)
    cell15voltage = models.CharField(max_length=100, blank=True, null=True)
    cell16voltage = models.CharField(max_length=100, blank=True, null=True)
    celltemp_1 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_2 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_3 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_4 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_5 = models.CharField(max_length=100, blank=True, null=True)
    celltemp_6 = models.CharField(max_length=100, blank=True, null=True)
    bmscoolingmosfettemp = models.CharField(max_length=100, blank=True, null=True)
    battmoduleinternalambienttemp = models.CharField(max_length=100, blank=True, null=True)
    minimumcelltemp = models.CharField(max_length=100, blank=True, null=True)
    cellvoltagedifference = models.CharField(max_length=100, blank=True, null=True)
    batteryremainkwh = models.CharField(max_length=100, blank=True, null=True)
    remainbatterycycles = models.CharField(max_length=100, blank=True, null=True)
    estimatedbackuptime = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronyear = models.CharField(max_length=100, blank=True, null=True)
    battinstallationpoweronmonth = models.CharField(max_length=100, blank=True, null=True)
    moduleremaining_ah = models.CharField(max_length=100, blank=True, null=True)
    cumulativechargingah = models.CharField(max_length=100, blank=True, null=True)
    cumulativedischargingah = models.CharField(max_length=100, blank=True, null=True)
    bmsversionno = models.CharField(max_length=100, blank=True, null=True)
    batt_status = models.CharField(max_length=100, blank=True, null=True)
    batt_warning = models.CharField(max_length=100, blank=True, null=True)
    batt_protection = models.CharField(max_length=100, blank=True, null=True)
    batt_error = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_lib_9_parameters'


class OrionLibAlarms(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=50, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    lib_1lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_1dischovertempwarning = models.IntegerField(blank=True, null=True)
    lib_1chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_1dischovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_1chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_1celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_1cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_1lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_1overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_2lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_2dischovertempwarning = models.IntegerField(blank=True, null=True)
    lib_2chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_2dischovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_2chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_2celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_2cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_2lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_2overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_3lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_3dischovertempwarning = models.IntegerField(blank=True, null=True)
    lib_3chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_3dischovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_3chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_3celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_3cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_3lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_3overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_4lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_4dischovertempwarning = models.IntegerField(blank=True, null=True)
    lib_4chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_4dischovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_4chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_4celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_4cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_4lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_4overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_5lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_5dischovertempwarning = models.IntegerField(blank=True, null=True)
    lib_5chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_5dischovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_5chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_5celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_5cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_5lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_5overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_6lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_6dischovertempwarning = models.IntegerField(blank=True, null=True)
    lib_6chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_6dischovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_6chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_6celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_6cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_6lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_6overvoltageprotection = models.IntegerField(blank=True, null=True)
    singlempptfail = models.IntegerField(blank=True, null=True)
    multiplempptfail = models.IntegerField(blank=True, null=True)
    lib_1lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_2lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_3lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_4lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_5lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_6lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_7lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_7dischargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_7chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_7dischargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_7chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_7celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_7cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_7lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_7overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_7lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_8lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_8dischargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_8chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_8dischargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_8chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_8celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_8cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_8lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_8overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_8lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_9lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_9dischargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_9chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_9dischargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_9chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_9celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_9cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_9lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_9overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_9lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_10lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_10dischargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_10chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_10dischargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_10chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_10celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_10cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_10lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_10overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_10lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_11lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_11dischargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_11chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_11dischargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_11chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_11celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_11cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_11lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_11overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_11lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_12lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_12dischargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_12chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_12dischargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_12chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_12celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_12cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_12lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_12overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_12lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_13lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_13dischargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_13chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_13dischargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_13chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_13celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_13cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_13lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_13overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_13lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_14lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_14dischargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_14chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_14dischargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_14chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_14celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_14cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_14lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_14overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_14lowsocwarning = models.IntegerField(blank=True, null=True)
    lib_15lowsohwarning = models.IntegerField(blank=True, null=True)
    lib_15dischargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_15chargeovertempwarning = models.IntegerField(blank=True, null=True)
    lib_15dischargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_15chargeovercurrentwarning = models.IntegerField(blank=True, null=True)
    lib_15celllowvoltwarning = models.IntegerField(blank=True, null=True)
    lib_15cellovervoltwarning = models.IntegerField(blank=True, null=True)
    lib_15lowvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_15overvoltageprotection = models.IntegerField(blank=True, null=True)
    lib_15lowsocwarning = models.IntegerField(blank=True, null=True)
    created_at = models.DateTimeField()

    class Meta:
        managed = False
        db_table = 'orion_lib_alarms'


class OrionSmpsLibAlarms(models.Model):
    id = models.BigAutoField(primary_key=True)
    site_id = models.CharField(max_length=255, blank=True, null=True)
    imei = models.CharField(max_length=50, blank=True, null=True)
    li_ion_bms_communication_lost = models.IntegerField(blank=True, null=True)
    lib_1_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_1_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_1_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_1_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_1_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_1_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_1_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_1_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_1_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_1_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_1_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_1_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_1_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_1_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_1_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_1_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_1_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_1_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_1_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_1_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_1_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_1_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_1_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_1_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_1_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_1_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_1_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_1_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_1_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_1_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_1_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_2_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_2_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_2_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_2_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_2_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_2_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_2_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_2_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_2_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_2_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_2_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_2_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_2_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_2_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_2_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_2_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_2_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_2_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_2_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_2_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_2_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_2_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_2_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_2_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_2_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_2_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_2_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_2_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_2_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_2_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_2_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_3_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_3_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_3_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_3_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_3_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_3_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_3_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_3_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_3_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_3_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_3_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_3_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_3_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_3_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_3_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_3_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_3_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_3_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_3_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_3_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_3_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_3_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_3_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_3_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_3_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_3_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_3_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_3_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_3_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_3_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_3_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_4_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_4_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_4_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_4_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_4_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_4_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_4_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_4_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_4_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_4_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_4_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_4_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_4_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_4_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_4_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_4_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_4_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_4_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_4_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_4_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_4_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_4_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_4_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_4_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_4_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_4_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_4_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_4_chrage_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_4_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_4_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_4_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_5_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_5_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_5_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_5_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_5_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_5_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_5_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_5_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_5_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_5_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_5_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_5_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_5_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_5_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_5_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_5_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_5_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_5_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_5_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_5_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_5_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_5_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_5_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_5_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_5_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_5_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_5_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_5_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_5_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_5_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_5_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_6_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_6_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_6_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_6_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_6_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_6_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_6_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_6_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_6_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_6_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_6_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_6_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_6_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_6_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_6_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_6_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_6_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_6_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_6_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_6_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_6_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_6_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_6_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_6_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_6_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_6_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_6_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_6_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_6_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_6_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_6_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_7_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_7_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_7_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_7_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_7_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_7_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_7_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_7_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_7_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_7_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_7_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_7_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_7_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_7_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_7_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_7_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_7_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_7_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_7_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_7_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_7_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_7_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_7_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_7_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_7_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_7_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_7_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_7_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_7_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_7_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_7_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_8_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_8_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_8_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_8_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_8_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_8_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_8_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_8_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_8_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_8_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_8_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_8_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_8_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_8_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_8_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_8_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_8_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_8_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_8_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_8_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_8_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_8_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_8_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_8_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_8_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_8_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_8_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_8_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_8_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_8_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_8_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_9_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_9_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_9_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_9_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_9_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_9_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_9_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_9_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_9_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_9_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_9_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_9_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_9_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_9_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_9_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_9_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_9_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_9_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_9_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_9_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_9_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_9_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_9_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_9_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_9_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_9_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_9_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_9_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_9_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_9_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_9_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_10_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_10_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_10_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_10_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_10_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_10_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_10_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_10_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_10_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_10_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_10_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_10_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_10_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_10_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_10_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_10_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_10_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_10_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_10_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_10_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_10_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_10_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_10_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_10_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_10_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_10_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_10_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_10_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_10_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_10_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_10_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_11_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_11_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_11_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_11_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_11_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_11_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_11_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_11_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_11_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_11_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_11_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_11_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_11_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_11_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_11_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_11_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_11_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_11_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_11_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_11_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_11_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_11_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_11_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_11_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_11_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_11_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_11_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_11_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_11_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_11_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_11_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_12_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_12_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_12_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_12_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_12_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_12_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_12_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_12_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_12_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_12_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_12_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_12_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_12_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_12_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_12_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_12_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_12_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_12_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_12_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_12_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_12_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_12_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_12_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_12_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_12_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_12_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_12_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_12_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_12_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_12_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_12_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_13_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_13_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_13_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_13_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_13_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_13_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_13_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_13_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_13_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_13_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_13_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_13_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_13_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_13_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_13_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_13_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_13_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_13_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_13_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_13_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_13_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_13_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_13_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_13_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_13_mosfet_temp_out_of_range = models.IntegerField(blank=True, null=True)
    lib_13_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_13_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_13_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_13_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_13_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_13_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_14_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_14_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_14_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_14_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_14_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_14_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_14_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_14_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_14_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_14_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_14_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_14_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_14_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_14_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_14_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_14_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_14_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_14_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_14_discharge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_14_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_14_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_14_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_14_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_14_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_14_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_14_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_14_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_14_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_14_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_14_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_14_short_circuit_protection = models.IntegerField(blank=True, null=True)
    lib_15_low_soh_warning = models.IntegerField(blank=True, null=True)
    lib_15_discharge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_15_charge_over_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_15_discharge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_15_charge_over_current_warning = models.IntegerField(blank=True, null=True)
    lib_15_low_cell_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_15_cell_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_15_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_15_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_15_low_soc_warning = models.IntegerField(blank=True, null=True)
    lib_15_cell_over_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_15_cell_low_voltage_protection = models.IntegerField(blank=True, null=True)
    lib_15_cell_unbalance_warning = models.IntegerField(blank=True, null=True)
    lib_15_batt_low_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_15_batt_over_voltage_warning = models.IntegerField(blank=True, null=True)
    lib_15_charge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_15_discharge_over_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_15_charge_low_temperature_protection = models.IntegerField(blank=True, null=True)
    lib_15_charge_low_temperature_protection_2 = models.IntegerField(blank=True, null=True)
    lib_15_charge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_15_discharge_over_current_protection = models.IntegerField(blank=True, null=True)
    lib_15_module_isolated_warning = models.IntegerField(blank=True, null=True)
    lib_15_low_soc_protection = models.IntegerField(blank=True, null=True)
    lib_15_mosfet_over_temp_warning = models.IntegerField(blank=True, null=True)
    lib_15_temperature_measurement_error = models.IntegerField(blank=True, null=True)
    lib_15_module_emergency_alarm = models.IntegerField(blank=True, null=True)
    lib_15_mosfet_over_temp_protection = models.IntegerField(blank=True, null=True)
    lib_15_charge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_15_discharge_low_temperature_warning = models.IntegerField(blank=True, null=True)
    lib_15_voltage_measurement_error = models.IntegerField(blank=True, null=True)
    lib_15_short_circuit_protection = models.IntegerField(blank=True, null=True)
    created_at = models.DateTimeField()

    class Meta:
        managed = False
        db_table = 'orion_smps_lib_alarms'


class OrionSmpsLibParameters1(models.Model):
    id = models.BigAutoField(primary_key=True)
    site_id = models.CharField(max_length=255, blank=True, null=True)
    imei = models.CharField(max_length=255, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    lib_1_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_1_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_1_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cycle_count = models.IntegerField(blank=True, null=True)
    lib_1_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cell_voltage_diffrence = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_1_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_1_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_1_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_1_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_1_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_1_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_1_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_1_batt_error = models.CharField(max_length=255, blank=True, null=True)
    lib_2_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_2_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_2_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cycle_count = models.IntegerField(blank=True, null=True)
    lib_2_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cell_voltage_diffrence = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_2_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_2_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_2_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_2_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_2_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_2_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_2_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_2_batt_error = models.CharField(max_length=255, blank=True, null=True)
    lib_3_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_3_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_3_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cycle_count = models.IntegerField(blank=True, null=True)
    lib_3_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cell_voltage_difference = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_remianing_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_3_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_3_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_3_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_3_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_3_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_3_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_3_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_3_batt_error = models.CharField(max_length=255, blank=True, null=True)
    lib_4_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_4_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_4_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cycle_count = models.IntegerField(blank=True, null=True)
    lib_4_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cell_voltage_difference = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_4_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_4_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_4_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_4_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_4_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_4_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_4_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_4_batt_error = models.CharField(max_length=255, blank=True, null=True)
    lib_5_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_5_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_5_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cycle_count = models.IntegerField(blank=True, null=True)
    lib_5_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cell_voltage_diffrence = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_5_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_5_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_5_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_5_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_5_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_5_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_5_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_5_batt_error = models.CharField(max_length=255, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_smps_lib_parameters1'


class OrionSmpsLibParameters2(models.Model):
    id = models.OneToOneField(OrionSmpsLibParameters1, models.DO_NOTHING, db_column='id', primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    lib_6_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_6_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_6_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cycle_count = models.IntegerField(blank=True, null=True)
    lib_6_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cell_voltage_diffrence = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_6_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_6_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_6_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_6_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_6_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_6_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_6_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_6_batt_error = models.CharField(max_length=255, blank=True, null=True)
    lib_7_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_7_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_7_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cycle_count = models.IntegerField(blank=True, null=True)
    lib_7_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_spare_1 = models.CharField(max_length=255, blank=True, null=True)
    lib_7_spare_2 = models.CharField(max_length=255, blank=True, null=True)
    lib_7_spare_3 = models.CharField(max_length=255, blank=True, null=True)
    lib_7_spare_4 = models.CharField(max_length=255, blank=True, null=True)
    lib_7_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cell_voltage_diffrence = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_7_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_7_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_7_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_7_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_7_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_7_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_7_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_7_batt_error = models.CharField(max_length=255, blank=True, null=True)
    lib_8_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_8_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_8_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cycle_count = models.IntegerField(blank=True, null=True)
    lib_8_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cell_voltage_diffrence = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_8_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_8_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_8_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_8_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_8_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_8_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_8_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_8_batt_error = models.CharField(max_length=255, blank=True, null=True)
    lib_9_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_9_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_9_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cycle_count = models.IntegerField(blank=True, null=True)
    lib_9_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cell_voltage_diffrence = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_9_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_9_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_9_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_9_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_9_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_9_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_9_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_9_batt_error = models.CharField(max_length=255, blank=True, null=True)
    lib_10_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_10_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_10_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cycle_count = models.IntegerField(blank=True, null=True)
    lib_10_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cell_voltage_diffrence = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_10_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_10_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_10_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_10_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_10_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_10_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_10_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_10_batt_error = models.CharField(max_length=255, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_smps_lib_parameters2'


class OrionSmpsLibParameters3(models.Model):
    id = models.OneToOneField(OrionSmpsLibParameters1, models.DO_NOTHING, db_column='id', primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    lib_11_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_11_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_11_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cycle_count = models.IntegerField(blank=True, null=True)
    lib_11_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cell_voltage_difference = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_11_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_11_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_11_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_11_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_11_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_11_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_11_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_11_batt_error = models.CharField(max_length=255, blank=True, null=True)
    lib_12_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_12_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_12_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cycle_count = models.IntegerField(blank=True, null=True)
    lib_12_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cell_voltage_diffrence = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_12_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_12_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_12_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_12_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_12_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_12_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_12_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_12_batt_error = models.CharField(max_length=255, blank=True, null=True)
    lib_13_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_13_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_13_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cycle_count = models.IntegerField(blank=True, null=True)
    lib_13_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cell_voltage_diffrence = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_13_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_13_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_13_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_13_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_13_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_13_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_13_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_13_batt_error = models.CharField(max_length=255, blank=True, null=True)
    lib_14_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_14_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_14_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cycle_count = models.IntegerField(blank=True, null=True)
    lib_14_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cell_voltage_diffrence = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_14_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_14_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_14_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_14_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_14_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_14_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_14_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_14_batt_error = models.CharField(max_length=255, blank=True, null=True)
    lib_15_manufacturer_name = models.CharField(max_length=255, blank=True, null=True)
    lib_15_serial_no = models.CharField(max_length=255, blank=True, null=True)
    lib_15_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_pack_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_soc = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_soh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cumulative_charging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cumulative_discharging_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_maximum_cell_temeprature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cycle_count = models.IntegerField(blank=True, null=True)
    lib_15_total_batt_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell01_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell02_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell03_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell04_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell05_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell06_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell07_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell08_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell09_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell010_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell011_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell012_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell013_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell014_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell015_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell016_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell_temp_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell_temp_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell_temp_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell_temp_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell_temp_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell_temp_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_bms_cooling_mosfet_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_batt_module_internal_ambient_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_minimum_cell_temp = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cell_voltage_diffrence = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_remaining_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_remain_battery_cycles = models.IntegerField(blank=True, null=True)
    lib_15_estimated_backup_time = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_batt_installation_and_power_on_year = models.IntegerField(blank=True, null=True)
    lib_15_batt_installation_and_power_on_month = models.IntegerField(blank=True, null=True)
    lib_15_module_remaining_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cumulative_charging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_cumulative_discharging_ah = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_15_bms_version_no = models.CharField(max_length=255, blank=True, null=True)
    lib_15_batt_status = models.CharField(max_length=255, blank=True, null=True)
    lib_15_batt_warning = models.CharField(max_length=255, blank=True, null=True)
    lib_15_batt_protection = models.CharField(max_length=255, blank=True, null=True)
    lib_15_batt_error = models.CharField(max_length=255, blank=True, null=True)
    lion_charge_current_limit_module_1 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_2 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_3 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_4 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_5 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_6 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_7 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_8 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_9 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_10 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_11 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_12 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_13 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_14 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lion_charge_current_limit_module_15 = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_smps_lib_parameters3'


class OrionSmpsSpsAlarms(models.Model):
    id = models.BigAutoField(primary_key=True)
    site_id = models.CharField(max_length=255, blank=True, null=True)
    imei = models.CharField(max_length=50, blank=True, null=True)
    mains_fail = models.IntegerField(blank=True, null=True)
    site_on_battery = models.IntegerField(blank=True, null=True)
    low_battery_voltage = models.IntegerField(blank=True, null=True)
    rectifier_fail = models.IntegerField(blank=True, null=True)
    fire_smoke = models.IntegerField(blank=True, null=True)
    mains_input_fail = models.IntegerField(blank=True, null=True)
    load_fuse_fail = models.IntegerField(blank=True, null=True)
    llvd_disconnect = models.IntegerField(blank=True, null=True)
    blvd_disconnect = models.IntegerField(blank=True, null=True)
    fan_fail = models.IntegerField(blank=True, null=True)
    spd_fail = models.IntegerField(blank=True, null=True)
    battery_fuse_fail = models.IntegerField(blank=True, null=True)
    door_open = models.IntegerField(blank=True, null=True)
    mains_fail_sps = models.IntegerField(blank=True, null=True)
    hrt_high_room_temperature_sps = models.IntegerField(blank=True, null=True)
    dg_failed_to_start_sps = models.IntegerField(blank=True, null=True)
    dg_failed_to_stop_sps = models.IntegerField(blank=True, null=True)
    dg_on_load_sps = models.IntegerField(blank=True, null=True)
    llop_low_lube_oil_pressure_sps = models.IntegerField(blank=True, null=True)
    lfl_low_fuel_level_sps = models.IntegerField(blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_smps_sps_alarms'


class OrionSmpsSpsParameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    site_id = models.CharField(max_length=255, blank=True, null=True)
    imei = models.CharField(max_length=255, blank=True, null=True)
    sw_version = models.CharField(max_length=100, blank=True, null=True)
    product_s_no = models.CharField(max_length=100, blank=True, null=True)
    vrla_battery_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    total_lib_capacity = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    site_battery_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    site_battery_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    site_battery_power_in_kw = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    site_battery_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    channel_1_load_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    channel_2_load_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    channel_3_load_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    channel_4_load_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    channel_1_power_in_kw = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    channel_2_power_inkw = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    channel_3_power_in_kw = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    channel_4_power_in_kw = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    channel_1_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    channel_2_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    channel_3_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    channel_4_kwh = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    no_of_rectifiers = models.IntegerField(blank=True, null=True)
    rectifier_1_serial_number = models.CharField(max_length=100, blank=True, null=True)
    rectifier_2_serial_number = models.CharField(max_length=100, blank=True, null=True)
    rectifier_3_serial_number = models.CharField(max_length=100, blank=True, null=True)
    rectifier_4_serial_number = models.CharField(max_length=100, blank=True, null=True)
    rectifier_5_serial_number = models.CharField(max_length=100, blank=True, null=True)
    rectifier_6_serial_number = models.CharField(max_length=100, blank=True, null=True)
    rectifier_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    rectifier_current = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    rectifier_power_in_kw = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    blvd_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    llvd_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    dc_low_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    float_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    boost_voltage = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    battery_temperature = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    battery_run_hrs = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    mains_run_hrs = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    dg_run_hrs = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    dg_trigger_voltage_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    dg_trigger_temperature_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    n_current_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    n_e_voltage_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    mains_run_hrs_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    dg_run_hrs_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    mains_voltage_r_phase_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    mains_voltage_y_phase_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    mains_voltage_b_phase_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    sps_current_r_phase_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    sps_current_y_phase_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    sps_current_b_phase_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    sps_total_power_in_kw_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    mains_kwh_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    dg_voltage_r_phase_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    dg_voltage_y_phase_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    dg_voltage_b_phase_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    sps_output_power_r_in_kw_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    sps_output_power_y_in_kw_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    sps_output_power_b_in_kw_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    dg_power_in_kw_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    dg_kwh_sps = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_smps_sps_parameters'


class OrionSmpsSpsSetParameters(models.Model):
    id = models.BigAutoField(primary_key=True)
    site_id = models.CharField(max_length=255, blank=True, null=True)
    imei = models.CharField(max_length=255, blank=True, null=True)
    dg_low_cutoff_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    dg_high_cutoff_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    dg_over_load_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    dg_trigger_batt_volt_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    battery_lvd_trip_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    load1_lvd_trip_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    load2_lvd_trip_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    load3_lvd_trip_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    load4_lvd_trip_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    battery_low_voltage_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    battery_ah_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    vrla_battery_charging_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    temp_comp_base_temp_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    float_voltage_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    boost_volatge_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    equalize_volatge_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    boost_start_amp_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    boost_stop_amp_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    boost_max_duration_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    equalize_duration_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    equalize_interval_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_max_batt_charging_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    solar_vpgm_voltage_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    lib_each_module_charging_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    battery_lvd_trip_set_hysteresis = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    load1_lvd_trip_set_hysteresis = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    load2_lvd_trip_set_hysteresis = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    load3_lvd_trip_set_hysteresis = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    load4_lvd_trip_set_hysteresis = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    battery_low_voltage_set_hysteresis = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    vrla_charging_current_set = models.DecimalField(max_digits=10, decimal_places=2, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'orion_smps_sps_set_parameters'


class SnmpIpmsAlarms(models.Model):
    id = models.IntegerField(primary_key=True)
    alarm = models.CharField(max_length=255)
    oid = models.CharField(max_length=100)
    remarks = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'snmp_ipms_alarms'


class SnmpIpmsParameters(models.Model):
    id = models.IntegerField(primary_key=True)
    parameter_name = models.CharField(max_length=255)
    oid = models.CharField(max_length=100)
    remarks = models.CharField(max_length=100, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'snmp_ipms_parameters'


class SnmpIpmsSetParameters(models.Model):
    id = models.IntegerField(primary_key=True)
    settable_parameter = models.CharField(max_length=255)
    oid = models.CharField(max_length=100)

    class Meta:
        managed = False
        db_table = 'snmp_ipms_set_parameters'


class SnpmSmpsSpsAlarms(models.Model):
    id = models.IntegerField(primary_key=True)
    alarm_name = models.CharField(max_length=255)
    snmp_parameter = models.CharField(max_length=255)
    oid = models.CharField(max_length=100)
    integrate_with = models.CharField(max_length=50)

    class Meta:
        managed = False
        db_table = 'snpm_smps_sps_alarms'


class SnpmSmpsSpsParameters(models.Model):
    s_no = models.IntegerField(blank=True, null=True)
    parameters = models.CharField(max_length=500)
    oid = models.CharField(max_length=255, blank=True, null=True)
    unit = models.CharField(max_length=50, blank=True, null=True)
    integrate_with = models.CharField(max_length=50, blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'snpm_smps_sps_parameters'


class SnpmSmpsSpsSetParameters(models.Model):
    id = models.IntegerField(primary_key=True)
    settable_parameter = models.CharField(max_length=255)
    oid = models.CharField(max_length=100)

    class Meta:
        managed = False
        db_table = 'snpm_smps_sps_set_parameters'


class UnknownAlarms(models.Model):
    id = models.BigAutoField(primary_key=True)
    imei = models.CharField(max_length=20, blank=True, null=True)
    site_id = models.CharField(max_length=50, blank=True, null=True)
    sw_version = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(blank=True, null=True)
    oid = models.CharField(max_length=255)
    start_value = models.CharField(max_length=255)
    end_value = models.CharField(max_length=255, blank=True, null=True)
    start_time = models.DateTimeField()
    end_time = models.DateTimeField(blank=True, null=True)

    class Meta:
        managed = False
        db_table = 'unknown_alarms'

 
 
class SnWaQueue(models.Model):
    """
    Maps to sn_wa_queue (WhatsApp send queue/log), on the DB you point it at
    via .objects.using('<alias>') — Django's ORM can't join this across
    DB aliases against tpms_tracker_master, so the API view still does the
    merge in Python either way. This model is here for convenience (admin
    site, one-off shell queries) rather than as a requirement.
    """
    id = models.AutoField(primary_key=True)
    event_id = models.IntegerField(null=True, blank=True)
    imei = models.CharField(max_length=50, null=True, blank=True)
    site_id = models.CharField(max_length=255, null=True, blank=True)
    number = models.CharField(max_length=15, null=True, blank=True)
    alarm_name = models.CharField(max_length=255, null=True, blank=True)
    message = models.TextField(null=True, blank=True)
    level = models.IntegerField(null=True, blank=True, default=1)
    send_status = models.IntegerField(null=True, blank=True, default=0)
    message_id = models.CharField(max_length=255, null=True, blank=True)
    create_dt = models.DateTimeField(null=True, blank=True)
    send_time = models.DateTimeField(null=True, blank=True)
 
    class Meta:
        managed = False          # Django will never create/alter/drop this table
        db_table = 'sn_wa_queue'
 
    def __str__(self):
        return f"[WA {self.id}] {self.number} — {self.alarm_name}"
 
 
class SnTgQueue(models.Model):
    """Maps to sn_tg_queue (Telegram send queue/log). Same notes as SnWaQueue above."""
    id = models.AutoField(primary_key=True)
    event_id = models.IntegerField(null=True, blank=True)
    imei = models.CharField(max_length=50, null=True, blank=True)
    site_id = models.CharField(max_length=255, null=True, blank=True)
    number = models.CharField(max_length=15, null=True, blank=True)
    alarm_name = models.CharField(max_length=255, null=True, blank=True)
    message = models.TextField(null=True, blank=True)
    level = models.IntegerField(null=True, blank=True, default=1)
    send_status = models.IntegerField(null=True, blank=True, default=0)
    message_id = models.CharField(max_length=255, null=True, blank=True)
    create_dt = models.DateTimeField(null=True, blank=True)
    send_time = models.DateTimeField(null=True, blank=True)
 
    class Meta:
        managed = False
        db_table = 'sn_tg_queue'
 
    def __str__(self):
        return f"[TG {self.id}] {self.number} — {self.alarm_name}"
        