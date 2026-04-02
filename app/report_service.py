from datetime import date, timedelta

from app.excel_service import ExcelService
from app.models import WeeklySummary


class ReportService:
    def __init__(self) -> None:
        self.excel = ExcelService()

    def get_current_week_range(self) -> tuple[date, date]:
        today = date.today()
        monday = today - timedelta(days=today.weekday())
        saturday = monday + timedelta(days=5)
        return monday, saturday

    def build_weekly_summary(self) -> WeeklySummary:
        start_date, end_date = self.get_current_week_range()
        repair_rows = self.excel.get_repair_rows_between(start_date, end_date)
        usage_rows = self.excel.get_usage_rows_between(start_date, end_date)

        return WeeklySummary(
            start_date=start_date.strftime("%Y-%m-%d"),
            end_date=end_date.strftime("%Y-%m-%d"),
            total_repairs=len(repair_rows),
            total_repair_income=sum(row.total_charge for row in repair_rows),
            total_repair_profit=sum(row.profit for row in repair_rows),
            total_items_used=sum(row.qty for row in usage_rows),
            total_usage_profit=sum(row.profit for row in usage_rows),
        )