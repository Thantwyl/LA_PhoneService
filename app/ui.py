from __future__ import annotations

import tkinter as tk
from tkinter import ttk, messagebox

from app.config import (
    BG_COLOR,
    CARD_COLOR,
    TEXT_COLOR,
    ACCENT_YELLOW,
    ACCENT_YELLOW_DARK,
    BORDER_COLOR,
    TREE_BG,
    TREE_FIELD_BG,
)
from app.excel_service import ExcelService
from app.report_service import ReportService
from datetime import datetime
from tkinter.filedialog import asksaveasfilename

class PhoneStoreApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        # set window icon (works when running from source and when bundled)
        try:
            import sys
            from pathlib import Path
            if getattr(sys, "frozen", False):
                base_path = Path(sys._MEIPASS)
            else:
                base_path = Path(__file__).resolve().parent.parent
            icon_path = base_path / "assets" / "LA.ico"
            if icon_path.exists():
                try:
                    self.root.iconbitmap(str(icon_path))
                except Exception:
                    try:
                        self.root.iconphoto(False, tk.PhotoImage(file=str(icon_path)))
                    except Exception:
                        pass
        except Exception:
            pass
        self.root.title("LA Service")
        self.root.geometry("1100x700")
        self.root.configure(bg=BG_COLOR)

        self.excel = ExcelService()
        self.report_service = ReportService()

        self.setup_style()
        self.create_widgets()
        self.load_stock_table()
        self.load_repairs_table()
        self.refresh_today_profit()

    def setup_style(self) -> None:
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TNotebook", background=BG_COLOR, borderwidth=0)
        style.configure("TNotebook.Tab", background=CARD_COLOR, foreground=TEXT_COLOR, padding=(14, 8), font=("Arial", 10, "bold"))
        style.map("TNotebook.Tab", background=[("selected", ACCENT_YELLOW)], foreground=[("selected", "#000000")])
        style.configure("TFrame", background=BG_COLOR)
        style.configure("Card.TFrame", background=CARD_COLOR)
        style.configure("TLabel", background=BG_COLOR, foreground=TEXT_COLOR, font=("Arial", 10))
        style.configure("Title.TLabel", background=BG_COLOR, foreground=ACCENT_YELLOW, font=("Arial", 12, "bold"))
        style.configure("Value.TLabel", background=BG_COLOR, foreground=TEXT_COLOR, font=("Arial", 11, "bold"))
        style.configure("TButton", background=ACCENT_YELLOW, foreground="#000000", bordercolor=ACCENT_YELLOW, padding=8, font=("Arial", 10, "bold"))
        style.map("TButton", background=[("active", ACCENT_YELLOW_DARK)], foreground=[("active", "#000000")])
        style.configure("TEntry", fieldbackground=TREE_FIELD_BG, foreground=TEXT_COLOR, bordercolor=BORDER_COLOR, padding=6)
        style.configure("Treeview", background=TREE_BG, fieldbackground=TREE_BG, foreground=TEXT_COLOR, rowheight=28, bordercolor=BORDER_COLOR, font=("Arial", 10))
        style.configure("Treeview.Heading", background=ACCENT_YELLOW, foreground="#000000", font=("Arial", 10, "bold"), relief="flat")
        style.map("Treeview", background=[("selected", ACCENT_YELLOW)], foreground=[("selected", "#000000")])
        style.map("Treeview.Heading", background=[("active", ACCENT_YELLOW_DARK)])

    def create_widgets(self) -> None:
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill="both", expand=True, padx=10, pady=10)

        self.stock_tab = ttk.Frame(notebook)
        self.repair_tab = ttk.Frame(notebook)
        self.report_tab = ttk.Frame(notebook)

        notebook.add(self.stock_tab, text="Stock Items")
        notebook.add(self.repair_tab, text="Repair Records")
        notebook.add(self.report_tab, text="Weekly Report")

        self.build_stock_tab()
        self.build_repair_tab()
        self.build_report_tab()

    def build_stock_tab(self) -> None:
        top_frame = ttk.Frame(self.stock_tab, style="Card.TFrame", padding=10)
        top_frame.pack(fill="x", padx=10, pady=(10, 0))

        ttk.Label(top_frame, text="Item ID:").grid(row=1, column=0, padx=5, pady=5, sticky="w")
        self.item_id_entry = ttk.Entry(top_frame, width=20)
        self.item_id_entry.grid(row=1, column=1, padx=5, pady=5)

        # single unified update button will handle both refill (quantity) and price updates
        ttk.Label(top_frame, text="New Cost Price:").grid(row=1, column=2, padx=5, pady=5, sticky="w")
        self.new_cost_price_entry = ttk.Entry(top_frame, width=15)
        self.new_cost_price_entry.grid(row=1, column=3, padx=5, pady=5)

        ttk.Label(top_frame, text="New Sell Price:").grid(row=1, column=4, padx=5, pady=5, sticky="w")
        self.new_sell_price_entry = ttk.Entry(top_frame, width=15)
        self.new_sell_price_entry.grid(row=1, column=5, padx=5, pady=5)

        ttk.Label(top_frame, text="Refill Qty:").grid(row=1, column=6, padx=5, pady=5, sticky="w")
        self.refill_qty_entry = ttk.Entry(top_frame, width=10)
        self.refill_qty_entry.grid(row=1, column=7, padx=5, pady=5)

        ttk.Button(top_frame, text="Update Item", command=self.update_item_by_id, width=15).grid(row=1, column=8, padx=10, pady=5)

        ttk.Label(top_frame, text="Item Name:").grid(row=0, column=0, padx=5, pady=5, sticky="w")
        self.item_name_entry = ttk.Entry(top_frame, width=25)
        self.item_name_entry.grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(top_frame, text="Cost Price:").grid(row=0, column=2, padx=5, pady=5, sticky="w")
        self.cost_price_entry = ttk.Entry(top_frame, width=15)
        self.cost_price_entry.grid(row=0, column=3, padx=5, pady=5)

        ttk.Label(top_frame, text="Sell/Use Price:").grid(row=0, column=4, padx=5, pady=5, sticky="w")
        self.sell_price_entry = ttk.Entry(top_frame, width=15)
        self.sell_price_entry.grid(row=0, column=5, padx=5, pady=5)

        ttk.Label(top_frame, text="Stock Qty:").grid(row=0, column=6, padx=5, pady=5, sticky="w")
        self.stock_qty_entry = ttk.Entry(top_frame, width=10)
        self.stock_qty_entry.grid(row=0, column=7, padx=5, pady=5)

        ttk.Button(top_frame, text="Add Item", command=self.add_item, width=15).grid(row=0, column=8, padx=10, pady=5)
        ttk.Button(top_frame, text="Refresh Stock", command=self.load_stock_table, width=15).grid(row=0, column=9, padx=10, pady=5)
        ttk.Button(top_frame, text="Delete Item", command=self.delete_selected_item, width=15).grid(row=1, column=9, padx=10, pady=5)

        table_frame = ttk.Frame(self.stock_tab, style="Card.TFrame", padding=10)
        table_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        columns = ("item_id", "item_name", "cost_price", "sell_price", "stock_qty", "availability")
        self.stock_tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=20)
        self.stock_tree.heading("item_id", text="Item ID")
        self.stock_tree.heading("item_name", text="Item Name")
        self.stock_tree.heading("cost_price", text="Cost Price")
        self.stock_tree.heading("sell_price", text="Sell/Use Price")
        self.stock_tree.heading("stock_qty", text="Stock Qty")
        self.stock_tree.heading("availability", text="Availability")
        for col in columns:
            self.stock_tree.column(col, width=150, anchor="center")
        self.stock_tree.pack(fill="both", expand=True)

    def build_repair_tab(self) -> None:
        form_frame = ttk.Frame(self.repair_tab, style="Card.TFrame", padding=12)
        form_frame.pack(fill="x", padx=10, pady=10)

        ttk.Label(form_frame, text="Add Repair Record", style="Title.TLabel").grid(row=0, column=0, columnspan=4, padx=5, pady=(0, 12), sticky="w")

        ttk.Label(form_frame, text="Customer Name:").grid(row=1, column=0, padx=5, pady=5, sticky="w")
        self.customer_name_entry = ttk.Entry(form_frame, width=25)
        self.customer_name_entry.grid(row=1, column=1, padx=5, pady=5)

        ttk.Label(form_frame, text="Phone Number:").grid(row=1, column=2, padx=5, pady=5, sticky="w")
        self.phone_number_entry = ttk.Entry(form_frame, width=25)
        self.phone_number_entry.grid(row=1, column=3, padx=5, pady=5)

        ttk.Label(form_frame, text="Phone Type:").grid(row=2, column=0, padx=5, pady=5, sticky="w")
        self.phone_type_entry = ttk.Entry(form_frame, width=25)
        self.phone_type_entry.grid(row=2, column=1, padx=5, pady=5)

        ttk.Label(form_frame, text="Repair Reason:").grid(row=2, column=2, padx=5, pady=5, sticky="w")
        self.repair_reason_entry = ttk.Entry(form_frame, width=25)
        self.repair_reason_entry.grid(row=2, column=3, padx=5, pady=5)

        # Multi-item inputs (Item1..Item5 + Qty1..Qty5). Item1 required.
        self.item_entries = []
        self.qty_entries = []
        for i in range(5):
            r = 3 + i
            ttk.Label(form_frame, text=f"Item {i+1}:").grid(row=r, column=0, padx=5, pady=5, sticky="w")
            item_e = ttk.Entry(form_frame, width=25)
            item_e.grid(row=r, column=1, padx=5, pady=5)
            ttk.Label(form_frame, text=f"Qty {i+1}:").grid(row=r, column=2, padx=5, pady=5, sticky="w")
            qty_e = ttk.Entry(form_frame, width=10)
            qty_e.grid(row=r, column=3, padx=5, pady=5)
            if i > 0:
                item_e.config(state="disabled")
                qty_e.config(state="disabled")
            self.item_entries.append(item_e)
            self.qty_entries.append(qty_e)

        # Add Item reveals next pair (up to 5)
        ttk.Button(form_frame, text="+ Add Item", command=self.reveal_next_item, width=15).grid(row=8, column=3, padx=8, pady=5)

        ttk.Label(form_frame, text="Service Fee:").grid(row=10, column=0, padx=5, pady=5, sticky="w")
        self.service_fee_entry = ttk.Entry(form_frame, width=25)
        self.service_fee_entry.grid(row=10, column=1, padx=5, pady=5)

        # (Append-to-existing-ID UI removed: saving will always create one Repair ID per save)

        ttk.Button(form_frame, text="Check Availability", command=self.check_item_availability, width=18).grid(row=8, column=1, padx=8, pady=5)
        ttk.Button(form_frame, text="Save Repair", command=self.save_repair, width=15).grid(row=10, column=3, padx=8, pady=5)

        self.availability_label = ttk.Label(form_frame, text="Availability: -", style="Value.TLabel")
        self.availability_label.grid(row=9, column=0, columnspan=4, sticky="w", padx=5, pady=10)

        repair_table_frame = ttk.Frame(self.repair_tab, style="Card.TFrame", padding=10)
        repair_table_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        repair_columns = ("repair_id", "date", "customer_name", "phone_number", "phone_type", "repair_reason", "item_used", "qty_used", "service_fee", "total_charge")
        self.repair_tree = ttk.Treeview(repair_table_frame, columns=repair_columns, show="headings", height=18)
        for col, title in [("repair_id", "Repair ID"), ("date", "Date"), ("customer_name", "Customer Name"), ("phone_number", "Phone Number"), ("phone_type", "Phone Type"), ("repair_reason", "Repair Reason"), ("item_used", "Item Used"), ("qty_used", "Qty"), ("service_fee", "Service Fee"), ("total_charge", "Total Charge")]:
            self.repair_tree.heading(col, text=title)
            self.repair_tree.column(col, width=120, anchor="center")
        self.repair_tree.pack(fill="both", expand=True)

    def build_report_tab(self) -> None:
        frame = ttk.Frame(self.report_tab, style="Card.TFrame", padding=20)
        frame.pack(fill="both", expand=True, padx=10, pady=10)
        # date inputs for range
        dates_frame = ttk.Frame(frame)
        dates_frame.pack(pady=6)
        ttk.Label(dates_frame, text="Start Date (YYYY-MM-DD):").grid(row=0, column=0, padx=4)
        self.report_start_entry = ttk.Entry(dates_frame, width=25)
        self.report_start_entry.grid(row=0, column=1, padx=4)
        ttk.Label(dates_frame, text="End Date (YYYY-MM-DD):").grid(row=0, column=2, padx=4)
        self.report_end_entry = ttk.Entry(dates_frame, width=25)
        self.report_end_entry.grid(row=0, column=3, padx=4)
        ttk.Button(dates_frame, text="Generate Weekly Summary", command=self.generate_weekly_report).grid(row=0, column=4, padx=8)
        self.report_text = tk.Text(frame, width=80, height=25, font=("Consolas", 11), bg=TREE_BG, fg=TEXT_COLOR, insertbackground=TEXT_COLOR, relief="flat", bd=1, highlightthickness=1, highlightbackground=BORDER_COLOR)
        self.report_text.pack(fill="both", expand=True)

    def load_stock_table(self) -> None:
        for row in self.stock_tree.get_children():
            self.stock_tree.delete(row)
        # sort items by stock quantity ascending (0,1,2,...)
        items = sorted(self.excel.get_all_items(), key=lambda it: int(it.stock_qty))
        for item in items:
            self.stock_tree.insert("", "end", values=(item.item_id, item.item_name, item.cost_price, item.sell_price, item.stock_qty, item.availability))

    def load_repairs_table(self) -> None:
        for row in self.repair_tree.get_children():
            self.repair_tree.delete(row)
        for repair in self.excel.get_all_repairs():
            self.repair_tree.insert("", "end", values=(repair.repair_id, repair.date, repair.customer_name, repair.phone_number, repair.phone_type, repair.repair_reason, repair.item_used, repair.qty_used, repair.service_fee, repair.total_charge))

    def add_item(self) -> None:
        item_name = self.item_name_entry.get().strip()
        cost_price = self.cost_price_entry.get().strip()
        sell_price = self.sell_price_entry.get().strip()
        stock_qty = self.stock_qty_entry.get().strip()

        if not item_name or not cost_price or not sell_price or not stock_qty:
            messagebox.showerror("Error", "Please fill all item fields.")
            return

        try:
            self.excel.add_item(item_name, float(cost_price), float(sell_price), int(stock_qty))
        except ValueError:
            messagebox.showerror("Error", "Cost, sell price, and stock must be valid numbers.")
            return

        messagebox.showinfo("Success", "Item added successfully.")
        self.item_name_entry.delete(0, tk.END)
        self.cost_price_entry.delete(0, tk.END)
        self.sell_price_entry.delete(0, tk.END)
        self.stock_qty_entry.delete(0, tk.END)
        self.load_stock_table()

    # unified update handler handles optional price changes and optional refill (add stock)

    def update_item_by_id(self) -> None:
        item_id = self.item_id_entry.get().strip()
        cost_text = self.new_cost_price_entry.get().strip()
        sell_text = self.new_sell_price_entry.get().strip()
        if not item_id:
            messagebox.showerror("Error", "Please enter Item ID to update.")
            return

        cost_val = None
        sell_val = None
        if cost_text:
            try:
                cost_val = float(cost_text)
            except ValueError:
                messagebox.showerror("Error", "New cost price must be a number.")
                return
        if sell_text:
            try:
                sell_val = float(sell_text)
            except ValueError:
                messagebox.showerror("Error", "New sell price must be a number.")
                return

        # read optional refill quantity (additive)
        add_stock = None
        refill_text = self.refill_qty_entry.get().strip()
        if refill_text:
            try:
                add_stock = int(refill_text)
            except ValueError:
                messagebox.showerror("Error", "Refill quantity must be a whole number.")
                return

        updated = self.excel.update_item_by_id(item_id, cost_price=cost_val, sell_price=sell_val, add_stock=add_stock)
        if updated:
            messagebox.showinfo("Success", f"Item {item_id} updated.")
            self.item_id_entry.delete(0, tk.END)
            self.new_cost_price_entry.delete(0, tk.END)
            self.new_sell_price_entry.delete(0, tk.END)
            self.refill_qty_entry.delete(0, tk.END)
            self.load_stock_table()
        else:
            messagebox.showerror("Error", "Item ID not found.")

    def reveal_next_item(self) -> None:
        # enable the next disabled item/qty pair
        for item_e, qty_e in zip(self.item_entries, self.qty_entries):
            if str(item_e.cget('state')) == 'disabled' or str(qty_e.cget('state')) == 'disabled':
                try:
                    item_e.config(state='normal')
                    qty_e.config(state='normal')
                except Exception:
                    pass
                break

    def check_item_availability(self) -> None:
        # validate all entered item/qty pairs and compute totals
        entries = []
        for item_e, qty_e in zip(self.item_entries, self.qty_entries):
            name = item_e.get().strip()
            qty_text = qty_e.get().strip()
            if not name:
                continue
            if not qty_text:
                messagebox.showerror("Error", f"Please enter quantity for item '{name}'.")
                return
            try:
                q = int(qty_text)
            except ValueError:
                messagebox.showerror("Error", "Quantity must be a whole number.")
                return
            if q <= 0:
                messagebox.showerror("Error", "Quantity must be greater than 0.")
                return
            entries.append((name, q))

        if not entries:
            messagebox.showerror("Error", "Please enter at least one item to check.")
            return

        missing = []
        insufficient = []
        total_charge = 0.0
        total_items = 0
        for name, q in entries:
            item = self.excel.find_item_by_name(name)
            if item is None:
                missing.append(name)
                continue
            total_items += q
            total_charge += (item.sell_price * q)
            if item.stock_qty == 0:
                insufficient.append(f"{name} (0 available)")
            elif item.stock_qty < q:
                insufficient.append(f"{name} ({item.stock_qty} available, need {q})")

        if missing:
            self.availability_label.config(text=f"Missing: {', '.join(missing)}")
            return
        if insufficient:
            self.availability_label.config(text=f"Not enough stock: {', '.join(insufficient)}")
            return

        # include service fee if provided
        service_text = self.service_fee_entry.get().strip() if hasattr(self, "service_fee_entry") else ""
        try:
            service_val = float(service_text) if service_text else 0.0
        except Exception:
            service_val = 0.0
        total_with_service = total_charge + service_val
        self.availability_label.config(text=f"All available | Items: {total_items} | Total: {total_with_service:.2f} (incl. service {service_val:.2f})")

    def delete_selected_item(self) -> None:
        # prefer explicit Item ID typed by user; fall back to selected row
        typed_id = self.item_id_entry.get().strip() if hasattr(self, "item_id_entry") else ""
        item_id = ""
        if typed_id:
            item_id = typed_id
        else:
            sel = self.stock_tree.selection()
            if not sel:
                messagebox.showerror("Error", "Please enter Item ID or select an item row to delete.")
                return
            try:
                item_values = self.stock_tree.item(sel[0]).get("values", [])
                item_id = str(item_values[0]) if item_values else ""
            except Exception:
                item_id = ""
            if not item_id:
                messagebox.showerror("Error", "Selected row has no Item ID.")
                return

        confirm = messagebox.askyesno("Confirm Delete", f"Delete item {item_id}? This cannot be undone.")
        if not confirm:
            return
        try:
            deleted = self.excel.delete_item_by_id(item_id)
        except Exception:
            deleted = False
        if deleted:
            messagebox.showinfo("Success", f"Item {item_id} deleted.")
            # clear typed ID if used
            try:
                self.item_id_entry.delete(0, tk.END)
            except Exception:
                pass
            self.load_stock_table()
        else:
            messagebox.showerror("Error", "Failed to delete item (not found).")

    # (Legacy single-item availability check removed.)

    def save_repair(self) -> None:
        customer_name = self.customer_name_entry.get().strip()
        phone_number = self.phone_number_entry.get().strip()
        phone_type = self.phone_type_entry.get().strip()
        repair_reason = self.repair_reason_entry.get().strip()
        # collect items from item_entries / qty_entries (at least one required)
        items: list[tuple[str, int]] = []
        for item_e, qty_e in zip(self.item_entries, self.qty_entries):
            name = item_e.get().strip()
            qty_text = qty_e.get().strip()
            if name:
                if not qty_text:
                    messagebox.showerror("Error", f"Please enter quantity for item '{name}'.")
                    return
                try:
                    q = int(qty_text)
                except ValueError:
                    messagebox.showerror("Error", "Quantity must be an integer.")
                    return
                if q <= 0:
                    messagebox.showerror("Error", "Quantity must be greater than 0.")
                    return
                items.append((name, q))
        if not items:
            messagebox.showerror("Error", "Please enter at least one item for the repair.")
            return

        service_fee = self.service_fee_entry.get().strip()
        try:
            service_fee_value = float(service_fee) if service_fee else 0.0
        except ValueError:
            messagebox.showerror("Error", "Service fee must be a number.")
            return

        success, message = self.excel.add_repair_record(customer_name, phone_number, phone_type, repair_reason, items, service_fee_value)
        if success:
            messagebox.showinfo("Success", message)
            self.clear_repair_form()
            self.load_stock_table()
            self.load_repairs_table()
            self.refresh_today_profit()
            self.availability_label.config(text="Availability: -")
        else:
            messagebox.showerror("Error", message)

    def clear_repair_form(self) -> None:
        self.customer_name_entry.delete(0, tk.END)
        self.phone_number_entry.delete(0, tk.END)
        self.phone_type_entry.delete(0, tk.END)
        self.repair_reason_entry.delete(0, tk.END)
        # clear multi-item entries and disable ones beyond first
        for i, (item_e, qty_e) in enumerate(zip(self.item_entries, self.qty_entries)):
            try:
                item_e.delete(0, tk.END)
                qty_e.delete(0, tk.END)
            except Exception:
                pass
            if i > 0:
                try:
                    item_e.config(state="disabled")
                    qty_e.config(state="disabled")
                except Exception:
                    pass
        self.service_fee_entry.delete(0, tk.END)

    def refresh_today_profit(self) -> None:
        # update label only if present (label removed from repair UI but data still stored)
        if hasattr(self, "today_profit_label") and self.today_profit_label is not None:
            try:
                self.today_profit_label.config(text=f"Today Product Usage Profit: {self.excel.get_today_usage_profit():.2f}")
            except Exception:
                pass

    def generate_weekly_report(self) -> None:   
        # parse optional date inputs
        start_text = self.report_start_entry.get().strip() if hasattr(self, 'report_start_entry') else ""
        end_text = self.report_end_entry.get().strip() if hasattr(self, 'report_end_entry') else ""
        start_date = None
        end_date = None
        try:
            if start_text:
                start_date = datetime.strptime(start_text, "%Y-%m-%d").date()
            if end_text:
                end_date = datetime.strptime(end_text, "%Y-%m-%d").date()
        except Exception:
            messagebox.showerror("Error", "Start/End date must be in YYYY-MM-DD format.")
            return

        summary = self.report_service.build_weekly_summary(start_date, end_date)
        self.report_text.delete("1.0", tk.END)
        self.report_text.insert(tk.END, "WEEKLY SUMMARY REPORT\n")
        self.report_text.insert(tk.END, "=" * 40 + "\n")
        self.report_text.insert(tk.END, f"Week Start: {summary.start_date}\n")
        self.report_text.insert(tk.END, f"Week End:   {summary.end_date}\n\n")
        self.report_text.insert(tk.END, f"Total Repairs: {summary.total_repairs}\n")
        self.report_text.insert(tk.END, f"Total Items Used: {summary.total_items_used}\n")
        # detailed profit values (including combined) are saved to the master Excel file only
        # try to export an Excel file with details
        try:
            # if user wants to choose filename, prompt; otherwise save to data dir
            out_path = self.report_service.generate_summary_excel(start_date or datetime.strptime(summary.start_date, "%Y-%m-%d").date(), end_date or datetime.strptime(summary.end_date, "%Y-%m-%d").date())
            messagebox.showinfo("Report Saved", f"Excel report saved: {out_path}")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to save excel report: {e}")

def run_app() -> None:
    root = tk.Tk()
    PhoneStoreApp(root)
    try:
        root.mainloop()
    except KeyboardInterrupt:
        root.destroy()