from django.core.management.base import BaseCommand
from django.utils import timezone
from datetime import timedelta

from RMS_app.models import (
    RmsSiteStatusDurations,
    RmsSiteStatusDurationsBack
)

class Command(BaseCommand):
    help = "Move site status durations older than 7 days to back table"

    def handle(self, *args, **kwargs):
        cutoff_date = timezone.now().date() - timedelta(days=7)

        old_records = RmsSiteStatusDurations.objects.filter(
            record_date__lt=cutoff_date
        )

        if not old_records.exists():
            self.stdout.write("No records to move.")
            return

        back_objects = [
            RmsSiteStatusDurationsBack(
                site_id=o.site_id,
                site_name=o.site_name,
                imei=o.imei,
                record_date=o.record_date,
                soeb_duration=o.soeb_duration,
                sodg_duration=o.sodg_duration,
                sobt_duration=o.sobt_duration,
                battery_sessions=o.battery_sessions,
                dg_sessions=o.dg_sessions,
                mains_sessions=o.mains_sessions,
                updated_at=o.updated_at,
            )
            for o in old_records
        ]

        RmsSiteStatusDurationsBack.objects.bulk_create(back_objects)
        count = old_records.count()
        old_records.delete()

        self.stdout.write(
            self.style.SUCCESS(f"✔ Archived {count} records successfully")
        )

