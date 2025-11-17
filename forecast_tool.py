"""
PAC Forecast Tool
A simple tool to generate forecasts for your area of responsibility
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
from datetime import datetime, timedelta
import json
import os


class ForecastTool:
    def __init__(self, root):
        self.root = root
        self.root.title("PAC Forecast Tool")
        self.root.geometry("900x700")
        
        # Data storage
        self.forecast_data = {}
        self.current_period = datetime.now().strftime("%Y-%m")
        
        self.create_widgets()
        
    def create_widgets(self):
        # Header
        header_frame = ttk.Frame(self.root, padding="10")
        header_frame.pack(fill=tk.X)
        
        ttk.Label(header_frame, text="PAC Forecast Generator", 
                 font=("Arial", 16, "bold")).pack()
        
        # Period selection
        period_frame = ttk.Frame(self.root, padding="10")
        period_frame.pack(fill=tk.X)
        
        ttk.Label(period_frame, text="Forecast Period:").pack(side=tk.LEFT, padx=5)
        self.period_var = tk.StringVar(value=self.current_period)
        period_entry = ttk.Entry(period_frame, textvariable=self.period_var, width=15)
        period_entry.pack(side=tk.LEFT, padx=5)
        ttk.Label(period_frame, text="(YYYY-MM)").pack(side=tk.LEFT, padx=5)
        
        # Area of responsibility
        area_frame = ttk.Frame(self.root, padding="10")
        area_frame.pack(fill=tk.X)
        
        ttk.Label(area_frame, text="Area of Responsibility:").pack(side=tk.LEFT, padx=5)
        self.area_var = tk.StringVar()
        area_entry = ttk.Entry(area_frame, textvariable=self.area_var, width=40)
        area_entry.pack(side=tk.LEFT, padx=5)
        
        # Forecast items frame
        items_frame = ttk.LabelFrame(self.root, text="Forecast Items", padding="10")
        items_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        # Treeview for forecast items
        columns = ("Category", "Item", "Amount", "Notes")
        self.tree = ttk.Treeview(items_frame, columns=columns, show="headings", height=15)
        
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=150)
        
        scrollbar = ttk.Scrollbar(items_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Input frame
        input_frame = ttk.LabelFrame(self.root, text="Add/Edit Item", padding="10")
        input_frame.pack(fill=tk.X, padx=10, pady=5)
        
        # Category
        cat_frame = ttk.Frame(input_frame)
        cat_frame.pack(fill=tk.X, pady=2)
        ttk.Label(cat_frame, text="Category:").pack(side=tk.LEFT, padx=5)
        self.category_var = tk.StringVar()
        category_combo = ttk.Combobox(cat_frame, textvariable=self.category_var, 
                                      values=["Revenue", "Expenses", "Headcount", "Other"], 
                                      width=20, state="readonly")
        category_combo.pack(side=tk.LEFT, padx=5)
        category_combo.set("Revenue")
        
        # Item name
        item_frame = ttk.Frame(input_frame)
        item_frame.pack(fill=tk.X, pady=2)
        ttk.Label(item_frame, text="Item Name:").pack(side=tk.LEFT, padx=5)
        self.item_var = tk.StringVar()
        ttk.Entry(item_frame, textvariable=self.item_var, width=30).pack(side=tk.LEFT, padx=5)
        
        # Amount
        amount_frame = ttk.Frame(input_frame)
        amount_frame.pack(fill=tk.X, pady=2)
        ttk.Label(amount_frame, text="Amount:").pack(side=tk.LEFT, padx=5)
        self.amount_var = tk.StringVar()
        ttk.Entry(amount_frame, textvariable=self.amount_var, width=20).pack(side=tk.LEFT, padx=5)
        
        # Notes
        notes_frame = ttk.Frame(input_frame)
        notes_frame.pack(fill=tk.X, pady=2)
        ttk.Label(notes_frame, text="Notes:").pack(side=tk.LEFT, padx=5)
        self.notes_var = tk.StringVar()
        ttk.Entry(notes_frame, textvariable=self.notes_var, width=40).pack(side=tk.LEFT, padx=5)
        
        # Buttons
        button_frame = ttk.Frame(input_frame)
        button_frame.pack(fill=tk.X, pady=5)
        
        ttk.Button(button_frame, text="Add Item", command=self.add_item).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Update Item", command=self.update_item).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Delete Item", command=self.delete_item).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Clear Form", command=self.clear_form).pack(side=tk.LEFT, padx=5)
        
        # Summary frame
        summary_frame = ttk.LabelFrame(self.root, text="Summary", padding="10")
        summary_frame.pack(fill=tk.X, padx=10, pady=5)
        
        self.summary_label = ttk.Label(summary_frame, text="Total: $0.00", font=("Arial", 12, "bold"))
        self.summary_label.pack()
        
        # Action buttons
        action_frame = ttk.Frame(self.root, padding="10")
        action_frame.pack(fill=tk.X)
        
        ttk.Button(action_frame, text="Generate Forecast", command=self.generate_forecast).pack(side=tk.LEFT, padx=5)
        ttk.Button(action_frame, text="Export to Excel", command=self.export_to_excel).pack(side=tk.LEFT, padx=5)
        ttk.Button(action_frame, text="Load Forecast", command=self.load_forecast).pack(side=tk.LEFT, padx=5)
        ttk.Button(action_frame, text="Save Forecast", command=self.save_forecast).pack(side=tk.LEFT, padx=5)
        
        # Bind selection
        self.tree.bind("<<TreeviewSelect>>", self.on_select)
        
    def add_item(self):
        category = self.category_var.get()
        item = self.item_var.get()
        amount = self.amount_var.get()
        notes = self.notes_var.get()
        
        if not item or not amount:
            messagebox.showwarning("Warning", "Please fill in Item Name and Amount")
            return
        
        try:
            amount_float = float(amount)
            formatted_amount = f"${amount_float:,.2f}"
        except ValueError:
            messagebox.showerror("Error", "Amount must be a valid number")
            return
        
        self.tree.insert("", tk.END, values=(category, item, formatted_amount, notes))
        self.clear_form()
        self.update_summary()
        
    def update_item(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Warning", "Please select an item to update")
            return
        
        category = self.category_var.get()
        item = self.item_var.get()
        amount = self.amount_var.get()
        notes = self.notes_var.get()
        
        if not item or not amount:
            messagebox.showwarning("Warning", "Please fill in Item Name and Amount")
            return
        
        try:
            amount_float = float(amount)
            formatted_amount = f"${amount_float:,.2f}"
        except ValueError:
            messagebox.showerror("Error", "Amount must be a valid number")
            return
        
        self.tree.item(selected[0], values=(category, item, formatted_amount, notes))
        self.clear_form()
        self.update_summary()
        
    def delete_item(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Warning", "Please select an item to delete")
            return
        
        self.tree.delete(selected[0])
        self.clear_form()
        self.update_summary()
        
    def clear_form(self):
        self.category_var.set("Revenue")
        self.item_var.set("")
        self.amount_var.set("")
        self.notes_var.set("")
        self.tree.selection_remove(self.tree.selection())
        
    def on_select(self, event):
        selected = self.tree.selection()
        if selected:
            values = self.tree.item(selected[0])["values"]
            if values:
                self.category_var.set(values[0])
                self.item_var.set(values[1])
                # Remove $ and commas from amount
                amount_str = values[2].replace("$", "").replace(",", "")
                self.amount_var.set(amount_str)
                self.notes_var.set(values[3] if len(values) > 3 else "")
    
    def update_summary(self):
        total = 0.0
        for item in self.tree.get_children():
            values = self.tree.item(item)["values"]
            if len(values) > 2:
                amount_str = values[2].replace("$", "").replace(",", "")
                try:
                    total += float(amount_str)
                except ValueError:
                    pass
        
        self.summary_label.config(text=f"Total: ${total:,.2f}")
    
    def generate_forecast(self):
        if not self.area_var.get():
            messagebox.showwarning("Warning", "Please enter your Area of Responsibility")
            return
        
        items = []
        for item in self.tree.get_children():
            values = self.tree.item(item)["values"]
            if values:
                amount_str = values[2].replace("$", "").replace(",", "")
                items.append({
                    "category": values[0],
                    "item": values[1],
                    "amount": float(amount_str),
                    "notes": values[3] if len(values) > 3 else ""
                })
        
        if not items:
            messagebox.showwarning("Warning", "Please add at least one forecast item")
            return
        
        # Create summary window
        summary_window = tk.Toplevel(self.root)
        summary_window.title("Forecast Summary")
        summary_window.geometry("600x500")
        
        # Header
        header_text = f"PAC Forecast Summary\nPeriod: {self.period_var.get()}\nArea: {self.area_var.get()}"
        ttk.Label(summary_window, text=header_text, font=("Arial", 12, "bold"), 
                 justify=tk.CENTER).pack(pady=10)
        
        # Summary by category
        category_totals = {}
        for item in items:
            cat = item["category"]
            category_totals[cat] = category_totals.get(cat, 0) + item["amount"]
        
        summary_text = "\n\nSummary by Category:\n" + "="*50 + "\n"
        grand_total = 0
        for cat, total in sorted(category_totals.items()):
            summary_text += f"{cat}: ${total:,.2f}\n"
            grand_total += total
        summary_text += "="*50 + f"\nGrand Total: ${grand_total:,.2f}"
        
        ttk.Label(summary_window, text=summary_text, font=("Arial", 10), 
                 justify=tk.LEFT).pack(pady=10, padx=20, anchor=tk.W)
        
        # Detailed items
        details_text = "\nDetailed Items:\n" + "="*50 + "\n"
        for item in items:
            details_text += f"{item['category']} - {item['item']}: ${item['amount']:,.2f}"
            if item['notes']:
                details_text += f" ({item['notes']})"
            details_text += "\n"
        
        text_widget = tk.Text(summary_window, wrap=tk.WORD, height=15)
        text_widget.insert("1.0", details_text)
        text_widget.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        text_widget.config(state=tk.DISABLED)
        
    def export_to_excel(self):
        if not self.area_var.get():
            messagebox.showwarning("Warning", "Please enter your Area of Responsibility")
            return
        
        items = []
        for item in self.tree.get_children():
            values = self.tree.item(item)["values"]
            if values:
                amount_str = values[2].replace("$", "").replace(",", "")
                items.append({
                    "Period": self.period_var.get(),
                    "Area of Responsibility": self.area_var.get(),
                    "Category": values[0],
                    "Item": values[1],
                    "Amount": float(amount_str),
                    "Notes": values[3] if len(values) > 3 else ""
                })
        
        if not items:
            messagebox.showwarning("Warning", "Please add at least one forecast item")
            return
        
        filename = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialname=f"PAC_Forecast_{self.period_var.get()}.xlsx"
        )
        
        if filename:
            try:
                df = pd.DataFrame(items)
                
                # Create Excel writer with formatting
                with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                    df.to_excel(writer, sheet_name='Forecast', index=False)
                    
                    # Get the workbook and worksheet
                    workbook = writer.book
                    worksheet = writer.sheets['Forecast']
                    
                    # Format the amount column
                    from openpyxl.styles import Font, Alignment, PatternFill
                    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                    header_font = Font(bold=True, color="FFFFFF")
                    
                    for cell in worksheet[1]:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    
                    # Format amount column as currency
                    from openpyxl.styles import NamedStyle
                    currency_style = NamedStyle(name="currency", number_format='"$"#,##0.00')
                    
                    amount_col = None
                    for idx, col in enumerate(df.columns, start=1):
                        if col == "Amount":
                            amount_col = idx
                            break
                    
                    if amount_col:
                        for row in range(2, len(df) + 2):
                            cell = worksheet.cell(row=row, column=amount_col)
                            cell.style = currency_style
                    
                    # Auto-adjust column widths
                    for column in worksheet.columns:
                        max_length = 0
                        column_letter = column[0].column_letter
                        for cell in column:
                            try:
                                if len(str(cell.value)) > max_length:
                                    max_length = len(str(cell.value))
                            except:
                                pass
                        adjusted_width = min(max_length + 2, 50)
                        worksheet.column_dimensions[column_letter].width = adjusted_width
                
                messagebox.showinfo("Success", f"Forecast exported to {filename}")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to export: {str(e)}")
    
    def save_forecast(self):
        if not self.area_var.get():
            messagebox.showwarning("Warning", "Please enter your Area of Responsibility")
            return
        
        items = []
        for item in self.tree.get_children():
            values = self.tree.item(item)["values"]
            if values:
                amount_str = values[2].replace("$", "").replace(",", "")
                items.append({
                    "category": values[0],
                    "item": values[1],
                    "amount": float(amount_str),
                    "notes": values[3] if len(values) > 3 else ""
                })
        
        forecast_data = {
            "period": self.period_var.get(),
            "area": self.area_var.get(),
            "items": items
        }
        
        filename = filedialog.asksaveasfilename(
            defaultextension=".json",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")],
            initialname=f"PAC_Forecast_{self.period_var.get()}.json"
        )
        
        if filename:
            try:
                with open(filename, 'w') as f:
                    json.dump(forecast_data, f, indent=2)
                messagebox.showinfo("Success", f"Forecast saved to {filename}")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to save: {str(e)}")
    
    def load_forecast(self):
        filename = filedialog.askopenfilename(
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")]
        )
        
        if filename:
            try:
                with open(filename, 'r') as f:
                    forecast_data = json.load(f)
                
                # Clear existing items
                for item in self.tree.get_children():
                    self.tree.delete(item)
                
                # Load data
                self.period_var.set(forecast_data.get("period", self.current_period))
                self.area_var.set(forecast_data.get("area", ""))
                
                for item_data in forecast_data.get("items", []):
                    formatted_amount = f"${item_data['amount']:,.2f}"
                    self.tree.insert("", tk.END, values=(
                        item_data.get("category", ""),
                        item_data.get("item", ""),
                        formatted_amount,
                        item_data.get("notes", "")
                    ))
                
                self.update_summary()
                messagebox.showinfo("Success", f"Forecast loaded from {filename}")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load: {str(e)}")


def main():
    root = tk.Tk()
    app = ForecastTool(root)
    root.mainloop()


if __name__ == "__main__":
    main()

