from django.contrib import admin
from django.urls import path, include
from . import views
from . import pcb_views
from .views import RmsAlarmCommonList, live_fast_alarms, FastRealTimeAlarmList
from rms_app22.views import site_variation_analysis, site_variation_data_api, site_logs
from django.urls import re_path
from rms_app22.views import operator_wise_energy_data, OperatorWiseEnergyAPI
from rms_app22 import views as app2_views
from RMS_app33 import views as app3_views
from RMS_APP4_FOR_MQTT import views as app4_views
from .views import StatusAPIView
from rms_app22.views import DCEMAnalyticsAPIView
from .views import serve_oid_file

from RMS_APP4_FOR_MQTT.views import dashboard_api
from .views import message_report, MessageReportAPIView, ExportMessagesCSVView



urlpatterns = [
    path('admin/', admin.site.urls),
    path('', views.login, name='login'),
    path('index/', views.index, name='index'),
    path('battery/', views.battery, name='battery'),
    path('useradmin/', views.useradmin, name='useradmin'),
    
    #--------------------SNMP------------------------------#
    path('api/live-alarms-snmp/', views.live_alarms_snmp_api, name='live_alarms_snmp'),
    # path('energy/', views.energy, name='energy'),
    path('grid_billing/', views.grid_billing, name='grid_billing'),
    path('api/grid-analytics/', views.grid_analytics_api, name='grid_analytics_api'),

    path('api/non-comm-aging/', views.non_comm_aging_api, name='non_comm_aging_api'),
    # path('assets_health_management/', views.assets_health_management, name='assets_health_management'),
    path('permit-to-work/', views.permit_to_work, name='permit_to_work'),
    path('filters/', views.filters, name='filters'),
    path('maps/', views.maps, name='maps'),
    # path('status/', views.status, name='status'),
    path('status/',           views.status,                          name='status'),           # this one stays as-is (it's still a function)
    path('api/status/',       views.StatusAPIView.as_view(),         name='status-api'),
    path('export_sites_excel/', views.export_sites_excel.as_view(),  name='export_sites_excel'),

    path('tool/',views.tool,name='tool'),
    path('api/tool/', views.tool_api, name='tool_api'),
    
    path('support_required/', views.support_required, name = 'support_required'),
    path('api/support/', views.support_required_api, name='support_required_api'),
    
    path('site_details/', views.site_details, name='site_details'),
    # path('reports/', views.reports, name='reports'),
    
    path('revenue/',          views.revenue,          name='revenue'),
    path('reports/',          views.reports,           name='reports'),
    path('api/revenue-data/', views.revenue_data_api,  name='revenue_data_api'),
    
    path('live_alarms/', views.live_alarms_snmp, name='live_alarms'),
    path('logout/', views.logout_view, name='logout'),
    path('get_districts_for_filter/<str:state_id>/', views.get_districts_for_filter, name='get_districts_for_filter'),
    path('get_clusters_for_filter/<str:dist_id>/', views.get_clusters_for_filter, name='get_clusters_for_filter'),
    path('client-data/', views.get_client_data, name='get_client_data'),
    # path('robotic_call_status', app3_views.robotic_call_status, name= 'robotic_call_status'),
    # path('api/robotic-calls/', app3_views.robotic_call_status_api, name='robotic_calls_api'),
    # path('api/robotic-calls/stream/', app3_views.robotic_call_stream_api, name='robotic_calls_stream'),
    # path('api/robotic-calls/bulk/', app3_views.robotic_call_bulk_api, name='robotic_calls_bulk'),
    # path('api/robotic-calls/fast/', app3_views.FastRoboticCallAPI.as_view(), name='fast_robotic_calls'),
    # path('api/alarms/', RmsAlarmCommonList.as_view(), name='api-alarms-list'),
    
    # path('robo-calls-insert/', views.robo_calls_insert_data_report, name='robo_calls_insert'),
    
    
    path("merge_get_state_name/", views.merge_get_state_name, name="merge_get_state_name"),
    path("merge_get_h1_name/", views.merge_get_h1_name, name="merge_get_h1_name"),
    path("merge_get_h2_name/", views.merge_get_h2_name, name="merge_get_h2_name"),
    # path("merge/", views.merge, name="merge"),
    
    # path("api/site-status/", views.site_status_api, name="api-site-status"),

    # path("merge_dashboard/", views.merge_dashboard, name="merge_dashboard"),
    
    # path('insert_all_alarm_data_in_rms/', views.insert_all_alarm_data_in_rms, name='insert_all_alarm_data_in_rms'),
    
    # path('insert_into_rms_common_table/', views.insert_into_rms_common_table, name='insert_into_rms_common_table'),
    
    # path("api/merge-real-time-alarms/", views.merge_real_time_alarm, name="api-merge-real-time-alarms"),
    
    path('api/live-fast-alarms/', views.live_fast_alarms, name='api-live-fast-alarms'),
    # Add this URL temporarily to your urls.py
    # path('debug/tables/', find_alarm_table, name='debug_tables'),
    
    path('api/alarms/', RmsAlarmCommonList.as_view(), name='api-alarms-list'),    
    path('export_alarms_excel/', app2_views.export_alarms_excel, name='export_alarms_excel'),

    
    path('api/fast-alarms/', FastRealTimeAlarmList.as_view(), name='api_fast_alarms'),
    # path('energyfilter/',views.energy_filter,name='energy_filter'),
    path('site_details2/', views.site_details2, name='site_details2'),
    path('dashboard/', views.dashboard, name='dashboard'),
    path('overview/', views.overview, name='overview'),
    
    path('api/site-status/', views.site_status_api, name='site_status_api'),
    path('api/site-health/', views.site_health_api, name='site_health_api'),
    
    path("daily-uptime-report/", views.daily_uptime_report, name="daily_uptime_report"),
    path('home-uptime-detail/', views.home_uptime_details, name="home_uptime_details"),
    path('api/home-uptime-detail/', views.home_uptime_details_api, name='home_uptime_details_api'),
    path('api/site-health-status/', views.get_site_counts_api, name='site-health-status'),
    path('site-health-details/', app2_views.site_health_details, name='site_health_details'),
    path('api/site-health-details/', app2_views.site_health_details_api, name='site_health_details_api'),
    path('site-health/export/', app2_views.export_site_health_excel, name='export_site_health_excel'),
    path('home1/',views.home1,name='home1'),
    path("api/total-bsc-and-hub-site/", views.total_bsc_and_hub_site, name="api-total-bsc-and-hub-site"),
    path('bsc/', views.bsc_page, name='bsc_page'),
    path('hub/', views.hub_page, name='hub_page'),
    path('site_vitals_details/', views.site_vitals_details, name='site_vitals_details'),
    path('api/site-vitals-details/', views.site_vitals_details_api, name='site_vitals_details_api'),
    
    # path('api/dcem-total-avg-current/', app2_views.dcem_total_avg_current_api, name='dcem_total_avg_current_api'),
    
    # new api for calculating site running status 
    # path("api/site-power-status-duration/", app2_views.site_power_status_duration_api, name='site-power-status-duration'),
    # path("site-power-status/export-excel/", app2_views.export_site_power_status_excel,name='site-power-status'),
    # path('api/site-power-status/', app2_views.site_running_status_from_db, name='site-power-status'),
    # path('api/site_run_hours_detail_from_db/<str:imei>/', app2_views.site_run_hours_detail_from_db, name='site_run_hours_detail_from_db'),
    # path('api/backup_usage_dashboard/', app2_views.backup_usage_dashboard, name='backup_usage_dashboard'),
    
    
    path('api/get-running-status-from-energy-logs/', app2_views.get_running_status_from_energy_logs, name='get_running_status_from_energy_logs'),
    path('api/get-datewise-running-duration/', app2_views.get_datewise_running_duration, name='get_datewise_running_duration'),
    path("api/sites-went-on-backup-count/",app2_views.sites_went_on_backup_count,name="sites_went_on_backup_count"),
    
    # Existing URLs
    # path('api/site-running-status/', app2_views.get_site_running_status, name='site_running_status'),
    
    # path(
    # 'api/site-running-status-summary/',
    # app2_views.get_site_running_status_summary,
    # name='site_running_status_summary'),
    
    path('site-running-status-dashboard/', app2_views.site_running_status_dashboard, name='site_running_status_dashboard'),
    
    # # Updated: Get site durations with date range support
    # path('api/site-durations/<str:site_id>/', app2_views.get_site_durations_from_db, name='site-durations-db'),
    
    # # Updated: Get all sites durations for a specific date
    # path('api/all-sites-durations/', app2_views.get_all_sites_durations_from_db, name='all-sites-durations-db'),
    
    # # NEW: Backfill historical data
    # path('api/backfill-historical-data/', app2_views.backfill_historical_data, name='backfill-historical-data'),
    
    # # Existing URLs
    # path('api/site-run-hours/<path:site_id>/', app2_views.get_site_run_hours_detailed, name='site_run_hours_detailed'),
    path('site-run-hours-detail/<str:imei>/', app2_views.site_run_hours_detail_page, name='site_run_hours_detail_page'),
    
    # path('api/site-details-by-imei/<str:imei>/', app2_views.get_site_details_by_imei, name='site-details-by-imei'),
    # path('api/site-durations-by-imei/<str:imei>/', app2_views.get_site_durations_by_imei, name='site-durations-by-imei'),
    
    # path('api/sites-went-on-backup-count/', app2_views.get_sites_went_on_backup_count, name='sites_went_on_backup_count'),
    path('backup-usage-dashboard/', app2_views.backup_usage_dashboard_view, name='backup_usage_dashboard'),
    # Live Sites Status
    path('live-sites-status/', views.live_sites_status, name='live_sites_status'),
    path('critical-sites/', views.critical_sites, name='critical_sites'),
    path('api/critical-sites/', views.critical_sites_api, name='critical_sites_api'),
    path('sites-at-risk/', views.sites_at_risk, name='sites_at_risk'),
    path('api/sites-at-risk/', views.sites_at_risk_api, name='sites_at_risk_api'),
    path('sites-at-risk/export/', views.sites_at_risk_export, name='sites_at_risk_export'),
    path('operational-sites/', views.operational_sites, name='operational_sites'),
    path('api/operational-sites/', views.operational_sites_api, name='operational_sites_api'),
    path('operational-sites/export/', views.export_operational_sites_excel, name='export_operational_sites_excel'),
       # HTML page — what the browser visits
    path('non-communicating-sites/',        views.non_communicating_sites_page,                   name='non_communicating_sites'),
    
    # JSON API — what the template's fetch() calls
    path('api/non-communicating-sites/',    views.non_communicating_sites.as_view(),              name='non_communicating_sites_api'),

    # Excel export — unchanged
    path('non-communicating-sites/export/', views.export_site_communication_excel, name='export_site_communication_excel'),
    
    
    
    path("api/site-communication-statuss/", views.site_communication_status_api, name="site_communication_status_api"),
    # Download functions
    path('download-alarm-log/<str:imei>/', views.download_alarm_log, name='download_alarm_log'),
    path('download-pm-report/<str:site_id>/', views.download_pm_report, name='download_pm_report'),
    path('download-bb-drain-test/<str:site_id>/', views.download_bb_drain_test, name='download_bb_drain_test'),


    path('uptime-sla/', views.uptime_sla_dashboard, name='uptime_sla_dashboard'),
    path('uptime-details/', views.uptime_site_details, name='uptime_site_details'),
    
    # API Endpoints
    path('api/uptime-sla/circle-wise/', views.circle_wise_uptime_api, name='circle_wise_uptime_api'),
    path('api/uptime-sla/site-wise/', views.site_wise_uptime_api, name='site_wise_uptime_api'),
    path('api/uptime-sla/opco-wise/', views.opco_wise_uptime_api, name='opco_wise_uptime_api'),                     #(working)
    path('api/uptime-sla/attribute-wise/', views.attribute_wise_analysis_api, name='attribute_wise_analysis_api'),  #(working)
    path('api/uptime-sla/repeat-outages/', views.repeat_outages_api, name='repeat_outages_api'),
    path('api/uptime-sla/sla-compliance/', views.sla_compliance_summary_api, name='sla_compliance_summary_api'),
    path('api/uptime-sla/seasonal-preparedness/', views.seasonal_preparedness_api, name='seasonal_preparedness_api'),
    path('api/uptime-sla/comparison/', views.uptime_comparison_api, name='uptime_comparison_api'),
    
    # path('dcem_monthly_report_data/', views.dcem_monthly_report_data,name='dcem_monthly_report_data'),
    path('dcem_monthly_report_data_debug/',views.dcem_monthly_report_data_debug,name='dcem_monthly_report_data_debug'),
    path('open_alarms/', views.open_alarms, name="open_alarms"),
    path('api/dcem/report-api/', views.dcem_report_api, name='dcem_report_api'),
    path('api/dcem-report/', views.dcem_report_api, name='dcem_report_api_alt'),
    # path('revenue/',views.revenue,name='revenue'),


    path('site-automation/', app2_views.site_automation_dashboard, name='site_automation_dashboard'),
    path('api/automation-status/', app2_views.automation_status_api, name='automation_status_api'),
    path('api/automation-details/', app2_views.automation_details_api, name='automation_details_api'),
    
    path('energy-run-hours/', views.energy_run_hours, name='energy_run_hours'),
    path('api/energy/run-hours/', views.energy_run_hours_api, name='energy_run_hours_api'),
    
    
    path('energy-run-hours/details/', views.energy_run_hours_details, name='energy_run_hours_details'),
    path(
        'api/energy/run-hours-details/',
        views.energy_run_hours_details_api,
        name='energy_run_hours_details_api',
    ),




    path('tower1/', views.tower1, name='tower1'),
    path('tower2/', views.tower2, name='tower2'),
    path('tower3/', views.tower3, name='tower3'),
    path('tower4/', views.tower4, name='tower4'),
    path('tower5/', views.tower5, name='tower5'),
    path('tower6/', views.tower6, name='tower6'),
    path('tower-common/', views.tower_common, name='tower_common'),
    path('dcem1/', app2_views.dcem1, name='dcem1'),
    
    # dcem =================================================
    
    path('dcem2/', app2_views.dcem2, name='dcem2'),
    path('api/dcem/analytics/', DCEMAnalyticsAPIView.as_view(), name='dcem-analytics'),
    
    path('dcem/monthly-report/',       views.dcem_monthly_report,     name='dcem_monthly_report'),
    path('api/dcem/monthly-report/',   views.dcem_monthly_report_api, name='dcem_monthly_report_api'),
    
    
    
    
    path('dcem3/', app2_views.dcem3, name='dcem3'),
    path('dcem-common/', app2_views.dcem_common, name='dcem_common'),
    path('tt_tools/',     views.tt_tools,     name='tt_tools'),  
    path('api/tt_tools/', views.tt_tools_api, name='tt_tools_api'),
    path('pm_analytics/', views.pm_analytics_view, name='pm_analytics'),
    
    path('analytics/', views.analytics, name='analytics'),
    path('api/noc-analytics/', views.noc_analytics_api, name='noc_analytics_api'),

    path('api/asset-health/battery/', app2_views.battery_health_api, name='api_battery_health'),                                         # (working)
    path('api/asset-health/dg/', app2_views.dg_health_api, name='api_dg_health'),                                                        # (working)
    path('api/asset-health/rectifier/', app2_views.rectifier_health_api, name='api_rectifier_health'),                                   # (working)
    path('api/asset-health/solar/', app2_views.solar_health_api, name='api_solar_health'),                                               # (working)
    path('api/asset-health/dg-battery/', app2_views.dg_battery_health_api, name='api_dg_battery_health'),                                # (working)
    path('api/asset-health/lightning-arrester/', app2_views.lightning_arrester_status_api, name='api_lightning_arrester_status'),        # (working)
    path('api/asset-health/overview/', app2_views.asset_health_overview_api, name='api_asset_health_overview'),                          # (working)
 # API endpoints for asset health tabs
    path('api/asset-health/overview/', app2_views.asset_health_overview_api, name='asset_health_overview_api'),                          #(not working)
    path('api/asset-health/battery/', app2_views.asset_health_battery_api, name='asset_health_battery_api'),                             #(yet to check)
    # path('api/asset-health/dg/', app2_views.asset_health_dg_api, name='asset_health_dg_api'),                                            #(working)
    path('api/asset-health/rectifier/', app2_views.asset_health_rectifier_api, name='asset_health_rectifier_api'),                       #(yet to check)
    path('api/asset-health/solar/', app2_views.asset_health_solar_api, name='asset_health_solar_api'),                                   #(not working)
    path('api/asset-health/dg-battery/', app2_views.asset_health_dg_battery_api, name='asset_health_dg_battery_api'),                    #(yet to check)
    path('api/asset-health/lightning-arrester/', app2_views.asset_health_lightning_api, name='asset_health_lightning_api'),              #(yet to check)
    # path('api/asset-health/ac/', views.asset_health_ac_api, name='asset_health_ac_api'),                                          #(yet to check)
    # path('api/asset-health/fcu/', views.asset_health_fcu_api, name='asset_health_fcu_api'),                                       #(yet to check)
    path('asset_health_dashboard/', app2_views.asset_health_dashboard, name='asset_health_dashboard'),
    path('resource_mapping/', views.resource_mapping, name='resource_mapping'),
    
    # path('display_data/', views.display_data, name='display_data'),
    
    path('data/',views.data,name='data'),
    
    # path('debug/battery-voltage/', views.debug_battery_voltage, name='debug_battery_voltage'),
    path('api/merge-site-details/', views.merge_site_details, name='merge_site_details_api'),
    # path('api/test-fast-alarms/', views.test_fast_alarms, name='test_fast_alarms'),
    path('api/analytics/trend/', views.analytics_trend_api, name='analytics_trend_api'),

    path('single_site_detail/<str:imei>/', views.single_site_detail, name='single_site_detail'),
    path('api/site/<str:imei>/', views.api_single_site_detail, name='api_single_site_detail'),
    path('export_sites_excel/', views.export_sites_excel, name='export_sites_excel'),
    path('operator-energy/', app2_views.operator_wise_energy_data, name='operator_energy_data'),
    path('api/operator-energy/', app2_views.OperatorWiseEnergyAPI, name='api_operator_energy'),
    path('operator-energy-dashboard/', app2_views.operator_energy_page, name='operator_energy_page'),
    path('api/site-summary/', views.get_user_site_summary, name='site-summary'),
    path("user-management/", views.user_management, name="user_management"),
    # path('debug-correct-sequences/', views.debug_show_correct_sequences, name='debug_correct_sequences'),
    
    path('mysql-query/', views.mysql_query_interface, name='mysql_query_interface'),
    path('api/execute-query/', views.execute_query, name='execute_query'),
    path('api/table-structure/', views.get_table_structure, name='table_structure'),
    path('debug/alarms/', views.alarm_debugger, name='alarm_debugger'),
    path('site-logs/',     app2_views.site_logs, name='site_logs'),      
    path('api/site-logs/', app2_views.site_logs_api,  name='site_logs_api'),  
    
    # path('alarm-logs/', views.alarm_logs, name='alarm_logs'),

    path('historical-alarms/', app2_views.historical_alarms, name='historical_alarms'),
    path('api/historical-alarms/', app2_views.historical_alarms_api, name='historical_alarms_api'),
    path('api/export-historical-alarms/', views.export_historical_alarms_excel, name='export_historical_alarms_excel'),
    path('export_site_logs_excel/', app2_views.export_site_logs_excel, name='export_site_logs_excel'),
    
    path('master_report/', app2_views.master_report, name='master_report'),
    path("api/rms/master-report/", app2_views.rms_master_report_api),

    
    path('site-variation-analysis/', app2_views.site_variation_analysis, name='site_variation_analysis'),
    path('api/site-variation-data/', app2_views.site_variation_data_api, name='site_variation_data_api'),
    path('detailed-event-timeline/', app2_views.detailed_event_timeline, name='detailed_event_timeline'),
    path('site_inc_import_excel_to_db/', app2_views.site_inc_import_excel_to_db, name='site_inc_import_excel_to_db'),

    path('api/site-type-distribution/', app2_views.site_type_distribution_api, name='site_type_distribution_api'),
    path('site-type-details/<str:site_type>/', app2_views.site_type_details, name='site_type_details'),
    path('api/sites-by-type/<str:site_type>/', app2_views.sites_by_type_api, name='sites_by_type_api'),
    path('api/dg-presence/', app2_views.dg_presence_api, name='dg_presence_api'),
    path('api/eb-presence/', app2_views.eb_presence_api, name='eb_presence_api'),
    # path('dcem/monthly-report/', views.dcem_monthly_report_data, name='dcem_monthly_report_data'),
    path('debug-imei-mismatch/', views.debug_imei_mismatch, name = 'debug_imei_mismatch'),

    path('api/verify-alarm-summary/', app2_views.verify_alarm_summary, name='verify_alarm_summary'),
    path('api/abcd', app2_views.alarm_summary_with_rows, name='alarm_summary_with_rows'),
    # path('battery_health_report_api',app3_views.battery_health_report_api,name='battery_health_report_api'),
    # path("battery-health-report/", app3_views.battery_health_report_api, name="battery_health_report"),
    
    path('battery_health_comprehensive_report',app3_views.battery_health_comprehensive_report,name="battery_health_comprehensive_report"),
    # path("battery_health_api",app3_views.battery_health_api,name="battery_health_api"),
    # path("battery_health_analytics",app3_views.battery_health_analytics,name='battery_health_analytics'),
    path('api/battery-health-analytics/', app3_views.battery_health_analytics_api, name='battery_health_analytics_api'),
    path('battery-health/export/', app3_views.battery_health_analytics_export_excel, name='battery_health_export'),
    
    
    path('api/battery-health-report/', app3_views.battery_health_report_api, name='battery_health_report_api'),
    path('amf_smps_report/', views.amf_smps_report, name='amf_smps_report'),
    path('export_amf_smps_excel/', views.export_amf_smps_excel, name='export_amf_smps_excel'),
    
      # MQTT Command Center Page
    path('mqtt_command_page/', app4_views.mqtt_command_page, name='mqtt_command_page'),
    
    # Command Operations
    path('send_device_command/', app4_views.send_device_command, name='send_device_command'),
    path('retry_command/', app4_views.retry_command, name='retry_command'),
    
    # Data Fetching
    path('get_device_settings/', app4_views.get_device_settings, name='get_device_settings'),
    path('get_device_status/', app4_views.get_device_status, name='get_device_status'),
    path('get_command_status/', app4_views.get_command_status, name='get_command_status'),
    path('get_all_mqtt_messages/', app4_views.get_all_mqtt_messages, name='get_all_mqtt_messages'),
    path('reports/amf-runhours/', app3_views.amf_runhours_report, name='amf_runhours_report'),
    
    path('dcem/comparison-report/', 
     app3_views.dcem_monthly_comparison_report, 
     name='dcem_comparison_report'),

    path('dcem/comparison-report/api/', 
         app3_views.dcem_comparison_api, 
         name='dcem_comparison_api'),
         
    path('api/uptime-sla/monthly-history/',   views.monthly_history_api,   name='monthly_history_api'),
    path('api/uptime-sla/quarterly-history/', views.quarterly_history_api, name='quarterly_history_api'),
    
    
    path('api/auth/login/',       views.LoginAPIView.as_view(),     name='api_login'),
    path('api/auth/verify-otp/',  views.VerifyOTPAPIView.as_view(), name='api_verify_otp'),
    path('api/auth/logout/',      views.LogoutAPIView.as_view(),    name='api_logout'),
    path('api/auth/me/',          views.MeAPIView.as_view(),        name='api_me'),
    path('api/telegram/webhook/', views.TelegramWebhookView.as_view(), name='telegram_webhook'),
    path('robotic-calls/export/', app3_views.export_robotic_calls_excel, name='export_robotic_calls'),
    path('api/filters/states/', views.get_state_for_filter_api, name='api_filter_states'),
    
    path('api/robotic-calls/export/',       app3_views.export_robotic_calls_excel, name='api_export_robotic_calls'),
    path('api/robotic-calls/export/debug/', app3_views.export_debug_view,          name='api_export_debug'),
   # API
    path('api/robotic-calls/', app3_views.get_robotic_call_data, name='api_robotic_calls'),
    
    # HTML page
    path('robotic-calls/', app3_views.robotic_calls_page, name='robotic_calls_page'),
    path('dashboard_snmp',app4_views.dashboard_snmp,name='dashboard_snmp'),
    path('parameters_snmp',app4_views.parameters_snmp,name='parameters_snmp'),
    path('live_dashboad',app4_views.live_dashboad,name='live_dashboad'),
    
    path('api/dashboard/', dashboard_api),
    
    path('api/historical-alarms-snmp/',views.get_historical_alarms_api,name='api/historical-alarms-snmp'),
    
    
    # path('snmp/', views.snmp_page, name='snmp_page'),
 
    # # REST API endpoints
    # path('snmp/api/get/', views.api_snmp_get, name='api_snmp_get'),
    # path('snmp/api/set/', views.api_snmp_set, name='api_snmp_set'),
    # path('api/sites/', views.api_sites, name='api_sites'),
    
    path('snmp/',                          views.snmp_page,             name='snmp_page'),

    # Site & parameter APIs
    path('api/sites/',                     views.api_sites,             name='api_sites'),
    path('snmp/api/device-parameters/',    views.api_device_parameters, name='api_device_parameters'),
    path('snmp/api/current-values/',       views.api_current_values,    name='api_current_values'),

    # SNMP operation APIs
    path('snmp/api/get/',                  views.api_snmp_get,          name='api_snmp_get'),
    path('snmp/api/set/',                  views.api_snmp_set,          name='api_snmp_set'),    
    
    # SNMP dropdown APIs
    path("api/solar-report/monthly/",  app3_views.SolarMonthlyReportAPIView.as_view()),
    path("api/solar-report/daily/",    app3_views.SolarDailyReportAPIView.as_view()),
    path("export_solar_report_excel/", app3_views.ExportSolarReportExcel.as_view()),
    path("solar-report/", app3_views.solar_report_page, name="solar_report_page"),
    
    
    path('dcem-daily',                     app3_views.dcem_daily,             name='dcem_daily'),
    path('api/dcem-daily-report/', app3_views.get_dcem_daily_report_api, name='dcem_daily_report_api'),
    path('api/export-dcem-daily-report/', app3_views.export_dcem_daily_report_api, name='export_dcem_daily_report_api'),
   
    path('message-report/', message_report, name='message_report'),
    path('api/message-report/', MessageReportAPIView.as_view(), name='message_report_api'),
    path('export-messages-csv/', ExportMessagesCSVView.as_view(), name='export_messages_csv'),

    path('download-oid/<str:model>/<str:filename>/', serve_oid_file, name='serve_oid_file'),
    path('api/support-details/', views.get_support_details_api, name='support_details_api'),
    
    path('api/user-management-input/', views.user_management_api, name='user_management_api'),
    path('api/user-management-upload/', views.user_management_upload_api, name='user_management_upload_api'),
    path("accounts/api/user-data/", views.UserDataAPIView.as_view(), name="user-data"),
    path("accounts/api/login/",     views.RedirectLoginView.as_view(), name="redirect-login"),
   
    # PCB Data (WiFi PCB Alarms, Temp/Humidity, Last Comm & PCB Parameters)
    path('pcb-data/', pcb_views.pcb_data_page, name='pcb_data'),
    path('api/pcb-data/', pcb_views.pcb_data_api, name='pcb_data_api'),
    path('api/pcb-data/logs/', pcb_views.pcb_logs_api, name='pcb_logs_api'),
    path('api/pcb-data/detail/<str:imei>/', pcb_views.pcb_device_detail_api, name='pcb_device_detail_api'),
    path('pcb-data/export/', pcb_views.export_pcb_data_excel, name='export_pcb_data_excel'),


]

