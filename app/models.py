from dataclasses import dataclass

@dataclass
class StoreItem:
    item_id: str
    item_name: str
    cost_price: float
    sell_price: float
    stock_qty: int

    @property
    def availability(self) -> str:
        return "Available" if self.stock_qty > 0 else "Not Available"


@dataclass
class RepairRecord:
    repair_id: str
    date: str
    customer_name: str
    phone_number: str
    phone_type: str
    repair_reason: str
    item_used: str
    qty_used: int
    item_cost: float
    item_charge: float
    service_fee: float
    total_charge: float
    profit: float


@dataclass
class ProductUsageRecord:
    usage_id: str
    date: str
    usage_type: str
    item_name: str
    qty: int
    cost_price: float
    charged_price: float
    profit: float
    reference_id: str


@dataclass
class WeeklySummary:
    start_date: str
    end_date: str
    total_repairs: int
    total_repair_income: float
    total_repair_profit: float
    total_items_used: int
    total_usage_profit: float