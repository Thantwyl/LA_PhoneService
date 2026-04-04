from datetime import date, timedelta
from openpyxl import Workbook, load_workbook
from pathlib import Path

from app.excel_service import ExcelService
from app.models import WeeklySummary
from app.config import DATA_DIR, MASTER_FILE


class ReportService:
    def __init__(self) -> None:
        self.excel = ExcelService()

    def get_current_week_range(self) -> tuple[date, date]:
        today = date.today()
        monday = today - timedelta(days=today.weekday())
        saturday = monday + timedelta(days=5)
        return monday, saturday

    def build_weekly_summary(self, start_date: date | None = None, end_date: date | None = None) -> WeeklySummary:
        """Build a summary for the provided date range. If no dates provided, use current week range."""
        if start_date is None or end_date is None:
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

    def generate_summary_excel(self, start_date: date, end_date: date, filename: str | None = None) -> Path:
        """Generate an Excel workbook with the weekly summary and detailed rows.

        Returns the Path to the saved file.
        """
        repair_rows = self.excel.get_repair_rows_between(start_date, end_date)
        usage_rows = self.excel.get_usage_rows_between(start_date, end_date)

        # write into master workbook as a new sheet
        DATA_DIR.mkdir(exist_ok=True)
        wb = None
        try:
            wb = load_workbook(MASTER_FILE)
        except Exception:
            # fallback to creating a new workbook
            wb = Workbook()

        sheet_name = f"WeeklyReport_{start_date.strftime('%Y%m%d')}_{end_date.strftime('%Y%m%d')}"
        # remove existing sheet with same name if present
        if sheet_name in wb.sheetnames:
            try:
                std = wb[sheet_name]
                wb.remove(std)
            except Exception:
                pass

        ws = wb.create_sheet(title=sheet_name)
        summary = self.build_weekly_summary(start_date, end_date)
        ws.append(["Report Start", summary.start_date])
        ws.append(["Report End", summary.end_date])
        ws.append([])
        ws.append(["Total Repairs", summary.total_repairs])
        ws.append(["Total Repair Income", summary.total_repair_income])
        ws.append(["Total Repair Profit", summary.total_repair_profit])
        ws.append(["Total Items Used", summary.total_items_used])
        ws.append(["Total Product Usage Profit", summary.total_usage_profit])
        # combined profit (repairs + product usage)
        combined = (summary.total_repair_profit or 0.0) + (summary.total_usage_profit or 0.0)
        ws.append(["Total Combined Profit", combined])

        # Repairs section
        ws.append([])
        ws.append(["--- Repairs ---"]) 
        ws.append(["Repair ID", "Date", "Customer", "Phone", "Type", "Reason", "Item", "Qty", "Item Cost", "Item Charge", "Service Fee", "Total Charge", "Profit"]) 
        for r in repair_rows:
            ws.append([r.repair_id, r.date, r.customer_name, r.phone_number, r.phone_type, r.repair_reason, r.item_used, r.qty_used, r.item_cost, r.item_charge, r.service_fee, r.total_charge, r.profit])

        # Usage section
        ws.append([])
        ws.append(["--- Usage ---"]) 
        ws.append(["Usage ID", "Date", "Type", "Item", "Qty", "Cost Price", "Charged Price", "Profit", "Reference ID"]) 
        for u in usage_rows:
            ws.append([u.usage_id, u.date, u.usage_type, u.item_name, u.qty, u.cost_price, u.charged_price, u.profit, u.reference_id])

        wb.save(MASTER_FILE)
        return Path(MASTER_FILE)