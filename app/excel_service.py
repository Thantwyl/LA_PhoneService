from __future__ import annotations
from datetime import datetime, date
from typing import Optional, List
from openpyxl import load_workbook, Workbook
from zipfile import BadZipFile

from app.config import DATA_DIR, STORE_FILE, REPAIR_FILE, USAGE_FILE, MASTER_FILE
from app.models import StoreItem, RepairRecord, ProductUsageRecord
from app.utils import today_str, generate_id


class ExcelService:
    def __init__(self) -> None:
        DATA_DIR.mkdir(exist_ok=True)
        self.master_file = MASTER_FILE
        self._ensure_master_file()

    def _ensure_master_file(self) -> None:
        """Ensure master workbook exists with required sheets.

        If legacy files exist, attempt to import their rows into the master
        and then remove the legacy files.
        """
        # Try to open existing master, otherwise create new
        if self.master_file.exists():
            try:
                wb = load_workbook(self.master_file)
            except Exception:
                try:
                    self.master_file.unlink()
                except Exception:
                    pass
                wb = Workbook()
        else:
            wb = Workbook()

        # Create StoreItems if missing
        if "StoreItems" not in wb.sheetnames:
            ws = wb.create_sheet("StoreItems")
            ws.append(["Item ID", "Item Name", "Cost Price", "Sell/Use Price", "Stock Qty"])
            # import from legacy products file if present
            try:
                if STORE_FILE.exists():
                    old = load_workbook(STORE_FILE)["StoreItems"]
                    for row in old.iter_rows(min_row=2, values_only=True):
                        if not row or not row[0]:
                            continue
                        ws.append(list(row))
                    try:
                        STORE_FILE.unlink()
                    except Exception:
                        pass
            except Exception:
                pass

        # Create RepairRecords if missing
        if "RepairRecords" not in wb.sheetnames:
            ws = wb.create_sheet("RepairRecords")
            ws.append([
                "Repair ID", "Date", "Customer Name", "Phone Number", "Phone Type",
                "Repair Reason", "Item Used", "Qty Used", "Item Cost", "Item Charge",
                "Service Fee", "Total Charge", "Profit"
            ])
            try:
                if REPAIR_FILE.exists():
                    old = load_workbook(REPAIR_FILE)["RepairRecords"]
                    for row in old.iter_rows(min_row=2, values_only=True):
                        if not row or not row[0]:
                            continue
                        ws.append(list(row))
                    try:
                        REPAIR_FILE.unlink()
                    except Exception:
                        pass
            except Exception:
                pass

        # Create ProductUsage if missing
        if "ProductUsage" not in wb.sheetnames:
            ws = wb.create_sheet("ProductUsage")
            ws.append([
                "Usage ID", "Date", "Type", "Item Name", "Qty",
                "Cost Price", "Charged Price", "Profit", "Reference ID"
            ])
            try:
                if USAGE_FILE.exists():
                    old = load_workbook(USAGE_FILE)["ProductUsage"]
                    for row in old.iter_rows(min_row=2, values_only=True):
                        if not row or not row[0]:
                            continue
                        ws.append(list(row))
                    try:
                        USAGE_FILE.unlink()
                    except Exception:
                        pass
            except Exception:
                pass

        # Create DailyProfit if missing
        if "DailyProfit" not in wb.sheetnames:
            dp = wb.create_sheet("DailyProfit")
            dp.append(["Date", "Total Product Profit"])

        # Remove default empty sheet if it's not one of our sheets
        try:
            default = wb.active
            if default.title not in ("StoreItems", "RepairRecords", "ProductUsage", "DailyProfit") and len(wb.sheetnames) > 1:
                wb.remove(default)
        except Exception:
            pass

        try:
            wb.save(self.master_file)
        except Exception:
            pass

    # --- Store items ---
    def get_all_items(self) -> List[StoreItem]:
        wb = load_workbook(self.master_file)
        ws = wb["StoreItems"]
        items: List[StoreItem] = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            items.append(StoreItem(item_id=str(row[0]), item_name=str(row[1]), cost_price=float(row[2]), sell_price=float(row[3]), stock_qty=int(row[4])))
        return items

    def find_item_by_name(self, item_name: str) -> Optional[StoreItem]:
        target = item_name.strip().lower()
        for item in self.get_all_items():
            if item.item_name.strip().lower() == target:
                return item
        return None

    def add_item(self, item_name: str, cost_price: float, sell_price: float, stock_qty: int) -> None:
        wb = load_workbook(self.master_file)
        ws = wb["StoreItems"]
        item_id = f"I{ws.max_row:03d}"
        ws.append([item_id, item_name, cost_price, sell_price, stock_qty])
        wb.save(self.master_file)

    def update_stock(self, item_name: str, quantity_used: int) -> bool:
        wb = load_workbook(self.master_file)
        ws = wb["StoreItems"]
        target = item_name.strip().lower()
        for row in ws.iter_rows(min_row=2):
            name_cell = row[1]
            stock_cell = row[4]
            if str(name_cell.value).strip().lower() == target:
                try:
                    current_stock = int(stock_cell.value)
                except Exception:
                    current_stock = 0
                if current_stock < quantity_used:
                    return False
                stock_cell.value = current_stock - quantity_used
                wb.save(self.master_file)
                return True
        return False

    def refill_item_by_id(self, item_id: str, added_qty: int) -> bool:
        wb = load_workbook(self.master_file)
        ws = wb["StoreItems"]
        target = item_id.strip()
        for row in ws.iter_rows(min_row=2):
            id_cell = row[0]
            stock_cell = row[4]
            if str(id_cell.value).strip() == target:
                try:
                    current_stock = int(stock_cell.value)
                except Exception:
                    current_stock = 0
                stock_cell.value = current_stock + int(added_qty)
                wb.save(self.master_file)
                return True
        return False

    def update_item_by_id(
        self,
        item_id: str,
        item_name: Optional[str] = None,
        cost_price: Optional[float] = None,
        sell_price: Optional[float] = None,
        stock_qty: Optional[int] = None,
        add_stock: Optional[int] = None,
    ) -> bool:
        wb = load_workbook(self.master_file)
        ws = wb["StoreItems"]
        target = item_id.strip()
        for row in ws.iter_rows(min_row=2):
            id_cell = row[0]
            name_cell = row[1]
            cost_cell = row[2]
            sell_cell = row[3]
            stock_cell = row[4]
            if str(id_cell.value).strip() == target:
                if item_name is not None:
                    name_cell.value = item_name
                if cost_price is not None:
                    try:
                        cost_cell.value = float(cost_price)
                    except Exception:
                        cost_cell.value = cost_price
                if sell_price is not None:
                    try:
                        sell_cell.value = float(sell_price)
                    except Exception:
                        sell_cell.value = sell_price
                if add_stock is not None:
                    try:
                        current = int(stock_cell.value)
                    except Exception:
                        current = 0
                    stock_cell.value = current + int(add_stock)
                elif stock_qty is not None:
                    try:
                        stock_cell.value = int(stock_qty)
                    except Exception:
                        stock_cell.value = stock_qty
                wb.save(self.master_file)
                return True
        return False

    def delete_item_by_id(self, item_id: str) -> bool:
        try:
            wb = load_workbook(self.master_file)
            ws = wb["StoreItems"]
            for idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
                id_cell = row[0]
                if str(id_cell.value).strip() == item_id.strip():
                    ws.delete_rows(idx, 1)
                    wb.save(self.master_file)
                    return True
        except Exception:
            return False
        return False

    # --- Repair / Usage helpers ---
    def _next_repair_id(self) -> str:
        wb = load_workbook(self.master_file)
        ws = wb["RepairRecords"]
        return generate_id("R", ws.max_row)

    def _next_usage_id(self) -> str:
        wb = load_workbook(self.master_file)
        ws = wb["ProductUsage"]
        return generate_id("U", ws.max_row)

    def add_product_usage(
        self,
        usage_type: str,
        item_name: str,
        qty: int,
        cost_price: float,
        charged_price: float,
        profit: float,
        reference_id: str,
    ) -> None:
        usage_id = self._next_usage_id()
        wb = load_workbook(self.master_file)
        ws = wb["ProductUsage"]
        ws.append([
            usage_id,
            today_str(),
            usage_type,
            item_name,
            qty,
            cost_price,
            charged_price,
            profit,
            reference_id,
        ])
        wb.save(self.master_file)
        try:
            self._update_daily_profit(today_str())
        except Exception:
            pass

    def add_repair_record(
        self,
        customer_name: str,
        phone_number: str,
        phone_type: str,
        repair_reason: str,
        items: list[tuple[str, int]],
        service_fee: float,
    ) -> tuple[bool, str]:
        # items: list of (item_name, qty)
        if not items:
            return False, "No items provided for repair"

        # validate all items exist and have sufficient stock
        resolved: list[tuple[StoreItem, int]] = []
        for name, qty in items:
            itm = self.find_item_by_name(name)
            if itm is None:
                return False, f"Item not found in stock: {name}"
            if itm.stock_qty < qty:
                return False, f"Not enough stock for item '{name}' (have {itm.stock_qty}, need {qty})"
            resolved.append((itm, qty))

        # generate repair id
        repair_id = self._next_repair_id()

        try:
            wb = load_workbook(self.master_file)
            ws_items = wb["StoreItems"]
            ws_repairs = wb["RepairRecords"]
            ws_usage = wb["ProductUsage"]

            # decrement stock in-sheet for each item
            for itm, qty in resolved:
                target = itm.item_name.strip().lower()
                for row in ws_items.iter_rows(min_row=2):
                    name_cell = row[1]
                    stock_cell = row[4]
                    if str(name_cell.value).strip().lower() == target:
                        try:
                            current = int(stock_cell.value)
                        except Exception:
                            current = 0
                        stock_cell.value = current - int(qty)
                        break

            # append a repair row per item (service fee will be recorded on a final summary row)
            usage_base = ws_usage.max_row
            total_item_cost = 0.0
            total_item_charge = 0.0
            total_qty = 0
            for idx, (itm, qty) in enumerate(resolved):
                item_cost_total = itm.cost_price * qty
                item_charge_total = itm.sell_price * qty
                total_item_cost += item_cost_total
                total_item_charge += item_charge_total
                total_qty += qty

                # include metadata only on the first item row; leave blank on subsequent rows
                if idx == 0:
                    row_meta = [repair_id, today_str(), customer_name, phone_number, phone_type, repair_reason]
                else:
                    row_meta = ["", "", "", "", "", ""]

                ws_repairs.append([
                    *row_meta,
                    itm.item_name,
                    qty,
                    item_cost_total,
                    item_charge_total,
                    0.0,  # service fee on per-item rows is 0
                    item_charge_total,  # total charge for this row (no service fee)
                    (item_charge_total - item_cost_total),
                ])

                # append product usage row (generate id relative to current ws state)
                usage_id = generate_id("U", usage_base + idx + 1)
                ws_usage.append([
                    usage_id,
                    today_str(),
                    "Repair",
                    itm.item_name,
                    qty,
                    itm.cost_price,
                    itm.sell_price,
                    item_charge_total - item_cost_total,
                    repair_id,
                ])

            # append final summary row with service fee and totals
            total_profit = (total_item_charge - total_item_cost) + service_fee
            # final summary row: keep metadata blank to avoid repetition, place totals and service fee
            ws_repairs.append([
                "",  # Repair ID left blank (already on first row)
                "",
                "",
                "",
                "",
                "",
                "TOTAL",
                total_qty,
                total_item_cost,
                total_item_charge,
                service_fee,
                (total_item_charge + service_fee),
                total_profit,
            ])

            wb.save(self.master_file)
            # update daily profit once
            try:
                self._update_daily_profit(today_str())
            except Exception:
                pass
        except Exception as e:
            return False, f"Failed to write repair records: {e}"

        return True, f"Repair saved (ID: {repair_id})"

    def append_items_to_repair(self, repair_id: str, items: list[tuple[str, int]], service_fee: float = 0.0) -> tuple[bool, str]:
        """Append item rows to an existing repair ID without creating a new repair id.

        Writes per-item rows with blank metadata (except item fields), appends ProductUsage
        rows, decrements stock, and updates daily profit. Does not modify existing rows.
        """
        if not repair_id or not items:
            return False, "Missing repair ID or items"

        # validate repair exists
        wb = load_workbook(self.master_file)
        ws_repairs = wb["RepairRecords"]
        found = False
        for row in ws_repairs.iter_rows(min_row=2, values_only=True):
            if row and row[0] is not None and str(row[0]).strip() == str(repair_id).strip():
                found = True
                break
        if not found:
            return False, f"Repair ID not found: {repair_id}"

        # validate items and resolve
        resolved: list[tuple[StoreItem, int]] = []
        for name, qty in items:
            itm = self.find_item_by_name(name)
            if itm is None:
                return False, f"Item not found: {name}"
            if itm.stock_qty < qty:
                return False, f"Not enough stock for {name} (have {itm.stock_qty}, need {qty})"
            resolved.append((itm, qty))

        try:
            ws_items = wb["StoreItems"]
            ws_usage = wb["ProductUsage"]

            # decrement stock
            for itm, qty in resolved:
                target = itm.item_name.strip().lower()
                for row in ws_items.iter_rows(min_row=2):
                    name_cell = row[1]
                    stock_cell = row[4]
                    if str(name_cell.value).strip().lower() == target:
                        try:
                            current = int(stock_cell.value)
                        except Exception:
                            current = 0
                        stock_cell.value = current - int(qty)
                        break

            usage_base = ws_usage.max_row
            total_item_cost = 0.0
            total_item_charge = 0.0
            total_qty = 0
            for idx, (itm, qty) in enumerate(resolved):
                item_cost_total = itm.cost_price * qty
                item_charge_total = itm.sell_price * qty
                total_item_cost += item_cost_total
                total_item_charge += item_charge_total
                total_qty += qty

                # append per-item row with blank metadata
                ws_repairs.append([
                    "", "", "", "", "", "",
                    itm.item_name,
                    qty,
                    item_cost_total,
                    item_charge_total,
                    0.0,
                    item_charge_total,
                    (item_charge_total - item_cost_total),
                ])

                usage_id = generate_id("U", usage_base + idx + 1)
                ws_usage.append([
                    usage_id,
                    today_str(),
                    "Repair",
                    itm.item_name,
                    qty,
                    itm.cost_price,
                    itm.sell_price,
                    item_charge_total - item_cost_total,
                    repair_id,
                ])

            # append a TOTAL summary row (metadata blank) with provided service_fee
            total_profit = (total_item_charge - total_item_cost) + service_fee
            ws_repairs.append([
                "", "", "", "", "", "",
                "TOTAL",
                total_qty,
                total_item_cost,
                total_item_charge,
                service_fee,
                (total_item_charge + service_fee),
                total_profit,
            ])

            wb.save(self.master_file)
            try:
                self._update_daily_profit(today_str())
            except Exception:
                pass
        except Exception as e:
            return False, f"Failed to append items: {e}"

        return True, f"Items appended to Repair ID: {repair_id}"

    def get_all_repairs(self) -> List[RepairRecord]:
        wb = load_workbook(self.master_file)
        ws = wb["RepairRecords"]
        repairs: List[RepairRecord] = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            # skip completely empty rows
            if not row or all(cell is None for cell in row):
                continue

            def sval(i):
                try:
                    return str(row[i]) if row[i] is not None else ""
                except Exception:
                    return ""

            def ival(i):
                try:
                    return int(row[i]) if row[i] is not None else 0
                except Exception:
                    try:
                        return int(float(row[i]))
                    except Exception:
                        return 0

            def fval(i):
                try:
                    return float(row[i]) if row[i] is not None else 0.0
                except Exception:
                    return 0.0

            repairs.append(RepairRecord(
                repair_id=sval(0),
                date=sval(1),
                customer_name=sval(2),
                phone_number=sval(3),
                phone_type=sval(4),
                repair_reason=sval(5),
                item_used=sval(6),
                qty_used=ival(7),
                item_cost=fval(8),
                item_charge=fval(9),
                service_fee=fval(10),
                total_charge=fval(11),
                profit=fval(12),
            ))
        return repairs

    def get_usage_rows_between(self, start_date: date, end_date: date) -> List[ProductUsageRecord]:
        wb = load_workbook(self.master_file)
        ws = wb["ProductUsage"]
        rows: List[ProductUsageRecord] = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            row_date = datetime.strptime(str(row[1]), "%Y-%m-%d").date()
            if start_date <= row_date <= end_date:
                rows.append(ProductUsageRecord(
                    usage_id=str(row[0]),
                    date=str(row[1]),
                    usage_type=str(row[2]),
                    item_name=str(row[3]),
                    qty=int(row[4]),
                    cost_price=float(row[5]),
                    charged_price=float(row[6]),
                    profit=float(row[7]),
                    reference_id=str(row[8]),
                ))
        return rows

    def get_today_usage_profit(self) -> float:
        today = today_str()
        total = 0.0
        try:
            wb = load_workbook(self.master_file)
            ws = wb["ProductUsage"]
        except Exception:
            return 0.0
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            row_date = str(row[1])
            try:
                profit = float(row[7]) if row[7] is not None else 0.0
            except Exception:
                profit = 0.0
            if row_date == today:
                total += profit
        return total

    def _update_daily_profit(self, date_str: str) -> None:
        try:
            wb = load_workbook(self.master_file)
            if "ProductUsage" not in wb.sheetnames:
                return
            ws = wb["ProductUsage"]
            total = 0.0
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                row_date = str(row[1])
                try:
                    profit = float(row[7]) if row[7] is not None else 0.0
                except Exception:
                    profit = 0.0
                if row_date == date_str:
                    total += profit

            if "DailyProfit" not in wb.sheetnames:
                dp = wb.create_sheet("DailyProfit")
                dp.append(["Date", "Total Product Profit"])
            else:
                dp = wb["DailyProfit"]

            found = False
            for r in dp.iter_rows(min_row=2):
                date_cell = r[0]
                total_cell = r[1]
                if str(date_cell.value) == date_str:
                    total_cell.value = total
                    found = True
                    break
            if not found:
                dp.append([date_str, total])
            wb.save(self.master_file)
        except Exception:
            return

    def get_daily_profit(self, date_str: str) -> float:
        try:
            wb = load_workbook(self.master_file)
            if "DailyProfit" not in wb.sheetnames:
                return 0.0
            dp = wb["DailyProfit"]
            for row in dp.iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                if str(row[0]) == date_str:
                    try:
                        return float(row[1]) if row[1] is not None else 0.0
                    except Exception:
                        return 0.0
        except Exception:
            return 0.0
        return 0.0

    def get_repair_rows_between(self, start_date: date, end_date: date) -> List[RepairRecord]:
        results: List[RepairRecord] = []
        for repair in self.get_all_repairs():
            # skip rows that do not contain a repair date (e.g. continuation/item rows)
            if not repair.date:
                continue
            try:
                repair_date = datetime.strptime(repair.date, "%Y-%m-%d").date()
            except Exception:
                # ignore rows with malformed dates
                continue
            if start_date <= repair_date <= end_date:
                results.append(repair)
        return results
