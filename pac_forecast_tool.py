"""
PAC Forecast Tool - Enhanced Version
Matches the structure of Automotive PD_SE_MFG_Budget template
Supports monthly breakdowns and Excel import/export
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
from datetime import datetime, timedelta
import json
import os
from calendar import monthrange


class PACForecastTool:
    def __init__(self, root):
        self.root = root
        self.root.title("PAC Forecast Tool")
        self.root.geometry("1200x800")
        
        # Data storage
        self.forecast_data = {}
        self.current_year = datetime.now().year
        self.months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 
                      'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
        
        # Categories matching Excel structure
        self.categories = {
            'Turnover': ['Sales', 'Internal Sales', 'WIP & Other Income'],
            'Direct Costs': ['PAC Direct Cost', 'Sub-Contractor Costs', 'Materials', 
                           'Expenses', 'Existing PAC Team', 'Business Unit Direct OH'],
            'Overheads': ['Personnel Costs', 'Administration Costs', 'Establishment Costs',
                         'Financial Costs', 'Motor Travel and Entertaining']
        }
        
        self.create_widgets()
        
    def create_widgets(self):
        # Create notebook for tabs
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Budget Overview Tab
        self.overview_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.overview_frame, text="Budget Overview")
        self.create_overview_tab()
        
        # Project Detail Tab
        self.detail_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.detail_frame, text="Project Detail")
        self.create_detail_tab()
        
        # Action buttons (outside notebook)
        action_frame = ttk.Frame(self.root)
        action_frame.pack(fill=tk.X, padx=5, pady=5)
        
        ttk.Button(action_frame, text="Import from Excel", command=self.import_excel).pack(side=tk.LEFT, padx=5)
        ttk.Button(action_frame, text="Export to Excel", command=self.export_to_excel).pack(side=tk.LEFT, padx=5)
        ttk.Button(action_frame, text="Save Forecast", command=self.save_forecast).pack(side=tk.LEFT, padx=5)
        ttk.Button(action_frame, text="Load Forecast", command=self.load_forecast).pack(side=tk.LEFT, padx=5)
        ttk.Button(action_frame, text="Generate Summary", command=self.generate_summary).pack(side=tk.LEFT, padx=5)
        
    def create_overview_tab(self):
        # Header
        header_frame = ttk.Frame(self.overview_frame, padding="10")
        header_frame.pack(fill=tk.X)
        
        ttk.Label(header_frame, text="PAC Budget Overview", 
                 font=("Arial", 14, "bold")).pack()
        
        # Period selection
        period_frame = ttk.Frame(self.overview_frame, padding="5")
        period_frame.pack(fill=tk.X)
        
        ttk.Label(period_frame, text="Year:").pack(side=tk.LEFT, padx=5)
        self.year_var = tk.StringVar(value=str(self.current_year))
        year_spin = ttk.Spinbox(period_frame, from_=2020, to=2030, textvariable=self.year_var, width=10)
        year_spin.pack(side=tk.LEFT, padx=5)
        
        ttk.Label(period_frame, text="Area of Responsibility:").pack(side=tk.LEFT, padx=10)
        self.area_var = tk.StringVar(value="Product Development / Software Engineering / Manufacturing")
        area_entry = ttk.Entry(period_frame, textvariable=self.area_var, width=50)
        area_entry.pack(side=tk.LEFT, padx=5)
        
        # Create treeview with months
        tree_frame = ttk.Frame(self.overview_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        columns = ["Category", "Item"] + self.months + ["Total"]
        self.overview_tree = ttk.Treeview(tree_frame, columns=columns, show="tree headings", height=20)
        
        # Configure columns
        self.overview_tree.heading("#0", text="")
        self.overview_tree.column("#0", width=0, stretch=False)
        
        for col in columns:
            self.overview_tree.heading(col, text=col)
            if col in ["Category", "Item"]:
                self.overview_tree.column(col, width=200)
            else:
                self.overview_tree.column(col, width=80, anchor=tk.E)
        
        scrollbar_v = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.overview_tree.yview)
        scrollbar_h = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.overview_tree.xview)
        self.overview_tree.configure(yscrollcommand=scrollbar_v.set, xscrollcommand=scrollbar_h.set)
        
        self.overview_tree.grid(row=0, column=0, sticky="nsew")
        scrollbar_v.grid(row=0, column=1, sticky="ns")
        scrollbar_h.grid(row=1, column=0, sticky="ew")
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)
        
        # Populate initial structure
        self.populate_overview_structure()
        
        # Input frame for editing
        input_frame = ttk.LabelFrame(self.overview_frame, text="Edit Item", padding="10")
        input_frame.pack(fill=tk.X, padx=10, pady=5)
        
        edit_frame = ttk.Frame(input_frame)
        edit_frame.pack(fill=tk.X)
        
        ttk.Label(edit_frame, text="Category:").pack(side=tk.LEFT, padx=5)
        self.edit_category_var = tk.StringVar()
        category_combo = ttk.Combobox(edit_frame, textvariable=self.edit_category_var,
                                     values=list(self.categories.keys()), width=20, state="readonly")
        category_combo.pack(side=tk.LEFT, padx=5)
        
        ttk.Label(edit_frame, text="Item:").pack(side=tk.LEFT, padx=5)
        self.edit_item_var = tk.StringVar()
        item_combo = ttk.Combobox(edit_frame, textvariable=self.edit_item_var, width=25)
        item_combo.pack(side=tk.LEFT, padx=5)
        
        ttk.Label(edit_frame, text="Month:").pack(side=tk.LEFT, padx=5)
        self.edit_month_var = tk.StringVar()
        month_combo = ttk.Combobox(edit_frame, textvariable=self.edit_month_var,
                                   values=self.months, width=10, state="readonly")
        month_combo.pack(side=tk.LEFT, padx=5)
        
        ttk.Label(edit_frame, text="Amount:").pack(side=tk.LEFT, padx=5)
        self.edit_amount_var = tk.StringVar()
        ttk.Entry(edit_frame, textvariable=self.edit_amount_var, width=15).pack(side=tk.LEFT, padx=5)
        
        ttk.Button(edit_frame, text="Update", command=self.update_overview_item).pack(side=tk.LEFT, padx=10)
        ttk.Button(edit_frame, text="Clear Selection", command=self.clear_overview_selection).pack(side=tk.LEFT, padx=5)
        
        # Bind selection
        self.overview_tree.bind("<<TreeviewSelect>>", self.on_overview_select)
        
        # Update item combo when category changes
        category_combo.bind("<<ComboboxSelected>>", self.update_item_combo)
        
    def create_detail_tab(self):
        # Header
        header_frame = ttk.Frame(self.detail_frame, padding="10")
        header_frame.pack(fill=tk.X)
        
        ttk.Label(header_frame, text="Project Turnover Detail", 
                 font=("Arial", 14, "bold")).pack()
        
        # Project input
        project_frame = ttk.Frame(self.detail_frame, padding="5")
        project_frame.pack(fill=tk.X)
        
        ttk.Label(project_frame, text="Project/Cost Centre:").pack(side=tk.LEFT, padx=5)
        self.project_var = tk.StringVar()
        ttk.Entry(project_frame, textvariable=self.project_var, width=30).pack(side=tk.LEFT, padx=5)
        
        ttk.Label(project_frame, text="Total Revenue:").pack(side=tk.LEFT, padx=10)
        self.project_total_var = tk.StringVar()
        ttk.Entry(project_frame, textvariable=self.project_total_var, width=15).pack(side=tk.LEFT, padx=5)
        
        ttk.Button(project_frame, text="Add Project", command=self.add_project).pack(side=tk.LEFT, padx=10)
        
        # Treeview for project details
        tree_frame = ttk.Frame(self.detail_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        columns = ["Project", "Cost Type", "%"] + self.months + ["Total"]
        self.detail_tree = ttk.Treeview(tree_frame, columns=columns, show="tree headings", height=20)
        
        for col in columns:
            self.detail_tree.heading(col, text=col)
            if col == "Project":
                self.detail_tree.column(col, width=150)
            elif col == "Cost Type":
                self.detail_tree.column(col, width=200)
            elif col == "%":
                self.detail_tree.column(col, width=60)
            else:
                self.detail_tree.column(col, width=80, anchor=tk.E)
        
        scrollbar_v = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.detail_tree.yview)
        scrollbar_h = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.detail_tree.xview)
        self.detail_tree.configure(yscrollcommand=scrollbar_v.set, xscrollcommand=scrollbar_h.set)
        
        self.detail_tree.grid(row=0, column=0, sticky="nsew")
        scrollbar_v.grid(row=0, column=1, sticky="ns")
        scrollbar_h.grid(row=1, column=0, sticky="ew")
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)
        
        # Project cost input
        cost_frame = ttk.LabelFrame(self.detail_frame, text="Add Cost Item", padding="10")
        cost_frame.pack(fill=tk.X, padx=10, pady=5)
        
        cost_input_frame = ttk.Frame(cost_frame)
        cost_input_frame.pack(fill=tk.X)
        
        ttk.Label(cost_input_frame, text="Cost Type:").pack(side=tk.LEFT, padx=5)
        self.cost_type_var = tk.StringVar()
        cost_combo = ttk.Combobox(cost_input_frame, textvariable=self.cost_type_var,
                                 values=['PAC Direct Cost', 'Sub-Contractor Costs', 'Materials', 
                                        'Expenses', 'Existing PAC Team', 'Business Unit Direct OH'],
                                 width=25, state="readonly")
        cost_combo.pack(side=tk.LEFT, padx=5)
        
        ttk.Label(cost_input_frame, text="Percentage:").pack(side=tk.LEFT, padx=5)
        self.cost_pct_var = tk.StringVar()
        ttk.Entry(cost_input_frame, textvariable=self.cost_pct_var, width=10).pack(side=tk.LEFT, padx=5)
        
        ttk.Label(cost_input_frame, text="Total Amount:").pack(side=tk.LEFT, padx=5)
        self.cost_total_var = tk.StringVar()
        ttk.Entry(cost_input_frame, textvariable=self.cost_total_var, width=15).pack(side=tk.LEFT, padx=5)
        
        ttk.Button(cost_input_frame, text="Add Cost", command=self.add_project_cost).pack(side=tk.LEFT, padx=10)
        
    def populate_overview_structure(self):
        """Populate the overview tree with category structure"""
        self.overview_tree.delete(*self.overview_tree.get_children())
        
        # Add categories and items
        for category, items in self.categories.items():
            cat_id = self.overview_tree.insert("", tk.END, text=category, 
                                              values=[category, ""] + [0]*12 + [0], 
                                              tags=("category",))
            
            for item in items:
                self.overview_tree.insert(cat_id, tk.END, text=item,
                                        values=[category, item] + [0]*12 + [0],
                                        tags=("item",))
        
        # Configure tags
        self.overview_tree.tag_configure("category", font=("Arial", 10, "bold"))
        
    def update_item_combo(self, event=None):
        """Update item combo when category changes"""
        category = self.edit_category_var.get()
        if category in self.categories:
            self.edit_item_var.set("")
            # Get current combobox widget
            for widget in self.overview_frame.winfo_children():
                if isinstance(widget, ttk.Frame):
                    for child in widget.winfo_children():
                        if isinstance(child, ttk.Combobox) and child.cget("textvariable") == str(self.edit_item_var):
                            child['values'] = self.categories[category]
                            break
    
    def on_overview_select(self, event):
        """Handle selection in overview tree"""
        selected = self.overview_tree.selection()
        if selected:
            values = self.overview_tree.item(selected[0])["values"]
            if len(values) > 2:
                self.edit_category_var.set(values[0])
                self.edit_item_var.set(values[1])
    
    def update_overview_item(self):
        """Update an item in the overview tree"""
        selected = self.overview_tree.selection()
        if not selected:
            messagebox.showwarning("Warning", "Please select an item to update")
            return
        
        category = self.edit_category_var.get()
        item = self.edit_item_var.get()
        month = self.edit_month_var.get()
        amount_str = self.edit_amount_var.get()
        
        if not category or not item or not month:
            messagebox.showwarning("Warning", "Please select Category, Item, and Month")
            return
        
        try:
            amount = float(amount_str) if amount_str else 0.0
        except ValueError:
            messagebox.showerror("Error", "Amount must be a valid number")
            return
        
        # Find month index
        month_idx = self.months.index(month) + 2  # +2 for Category and Item columns
        
        # Update the selected item
        values = list(self.overview_tree.item(selected[0])["values"])
        values[month_idx] = amount
        
        # Recalculate total
        total = sum(float(x) if isinstance(x, (int, float)) else 0 for x in values[2:14])
        values[-1] = total
        
        self.overview_tree.item(selected[0], values=values)
        self.clear_overview_selection()
    
    def clear_overview_selection(self):
        """Clear selection and form"""
        self.overview_tree.selection_remove(self.overview_tree.selection())
        self.edit_category_var.set("")
        self.edit_item_var.set("")
        self.edit_month_var.set("")
        self.edit_amount_var.set("")
    
    def add_project(self):
        """Add a new project to detail view"""
        project = self.project_var.get()
        total_str = self.project_total_var.get()
        
        if not project:
            messagebox.showwarning("Warning", "Please enter a project name")
            return
        
        try:
            total = float(total_str) if total_str else 0.0
        except ValueError:
            messagebox.showerror("Error", "Total Revenue must be a valid number")
            return
        
        # Check if project already exists
        for item in self.detail_tree.get_children():
            if self.detail_tree.item(item)["text"] == project:
                messagebox.showwarning("Warning", "Project already exists")
                return
        
        # Add project header
        project_id = self.detail_tree.insert("", tk.END, text=project,
                                            values=[project, "", ""] + [0]*12 + [total],
                                            tags=("project",))
        
        # Add default cost items
        default_costs = [
            ("PAC Direct Cost", 0.63),
            ("Sub-Contractor Costs", 0.0),
            ("Materials", 0.0),
            ("Expenses", 0.06),
            ("Existing PAC Team", 0.0),
            ("Business Unit Direct OH", 0.07)
        ]
        
        for cost_type, pct in default_costs:
            cost_total = total * pct
            monthly = cost_total / 12 if cost_total > 0 else 0
            values = [project, cost_type, f"{pct:.2f}"] + [monthly]*12 + [cost_total]
            self.detail_tree.insert(project_id, tk.END, text="",
                                   values=values, tags=("cost",))
        
        # Add revenue row
        monthly_rev = total / 12
        self.detail_tree.insert(project_id, tk.END, text="",
                               values=[project, "Total Revenue", "1.00"] + [monthly_rev]*12 + [total],
                               tags=("revenue",))
        
        self.project_var.set("")
        self.project_total_var.set("")
        
        # Configure tags
        self.detail_tree.tag_configure("project", font=("Arial", 10, "bold"))
        self.detail_tree.tag_configure("revenue", foreground="blue")
    
    def add_project_cost(self):
        """Add a cost item to selected project"""
        selected = self.detail_tree.selection()
        if not selected:
            messagebox.showwarning("Warning", "Please select a project")
            return
        
        # Find project parent
        item = selected[0]
        parent = self.detail_tree.parent(item)
        if parent:
            item = parent
        
        project_values = self.detail_tree.item(item)["values"]
        project = project_values[0] if project_values else self.detail_tree.item(item)["text"]
        
        cost_type = self.cost_type_var.get()
        pct_str = self.cost_pct_var.get()
        total_str = self.cost_total_var.get()
        
        if not cost_type:
            messagebox.showwarning("Warning", "Please select a cost type")
            return
        
        try:
            if total_str:
                total = float(total_str)
                # Get project total revenue
                for child in self.detail_tree.get_children(item):
                    child_values = self.detail_tree.item(child)["values"]
                    if len(child_values) > 1 and child_values[1] == "Total Revenue":
                        project_total = float(child_values[-1])
                        pct = total / project_total if project_total > 0 else 0
                        break
                else:
                    pct = 0
            elif pct_str:
                pct = float(pct_str)
                # Get project total revenue
                for child in self.detail_tree.get_children(item):
                    child_values = self.detail_tree.item(child)["values"]
                    if len(child_values) > 1 and child_values[1] == "Total Revenue":
                        project_total = float(child_values[-1])
                        total = project_total * pct
                        break
                else:
                    total = 0
            else:
                messagebox.showwarning("Warning", "Please enter either percentage or total amount")
                return
        except ValueError:
            messagebox.showerror("Error", "Please enter valid numbers")
            return
        
        monthly = total / 12
        values = [project, cost_type, f"{pct:.2f}"] + [monthly]*12 + [total]
        self.detail_tree.insert(item, tk.END, text="", values=values, tags=("cost",))
        
        self.cost_type_var.set("")
        self.cost_pct_var.set("")
        self.cost_total_var.set("")
    
    def import_excel(self):
        """Import data from Excel template"""
        filename = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
            title="Select Excel file to import"
        )
        
        if not filename:
            return
        
        try:
            # Read Budget Overview sheet
            df_overview = pd.read_excel(filename, sheet_name='Budget Overview', header=None)
            
            # Find header row (row with "Turnover")
            header_row = None
            for i in range(min(20, len(df_overview))):
                row_values = [str(x).lower() if pd.notna(x) else "" for x in df_overview.iloc[i]]
                if "turnover" in " ".join(row_values).lower():
                    header_row = i
                    break
            
            if header_row is None:
                messagebox.showerror("Error", "Could not find header row in Excel file")
                return
            
            # Read with proper header
            df_overview = pd.read_excel(filename, sheet_name='Budget Overview', header=header_row)
            
            messagebox.showinfo("Success", f"Imported data from {os.path.basename(filename)}\n\n"
                                         "Note: Manual review and entry may be needed for complex structures.")
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to import Excel file:\n{str(e)}")
    
    def export_to_excel(self):
        """Export forecast to Excel matching template format"""
        filename = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialname=f"PAC_Forecast_{self.year_var.get()}.xlsx"
        )
        
        if not filename:
            return
        
        try:
            year = int(self.year_var.get())
            area = self.area_var.get()
            
            # Create Excel writer
            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                # Create Cover sheet
                cover_data = {
                    'A1': ['Confidential - Not To Be Copied'],
                    'A6': ['- Safety', '- Sustainability'],
                    'A7': ['- Service', '- Excellence'],
                    'A8': ['- Efficiency', '- Teamwork'],
                    'A10': [datetime.now().strftime('%Y-%m-%d')],
                    'A11': [f'{area}\nPrepared by [Your Name]']
                }
                cover_df = pd.DataFrame()
                writer.book.create_sheet('Cover')
                writer.sheets['Cover'] = writer.book['Cover']
                
                # Create Budget Overview sheet
                overview_data = []
                
                # Header
                overview_data.append([None, f'Profit Centre - {area}', None, None] + 
                                   [None] * 13)
                overview_data.append([None, f'Budget Overview {year}', None, None] + 
                                   [None] * 13)
                overview_data.append([None] * 17)
                
                # Month headers
                month_dates = []
                for month in range(1, 13):
                    _, last_day = monthrange(year, month)
                    month_dates.append(datetime(year, month, last_day).strftime('%Y-%m-%d'))
                
                overview_data.append([None, 'Turnover', None, 'Total'] + month_dates)
                overview_data.append([None] * 17)
                
                # Process overview tree data
                for cat_id in self.overview_tree.get_children():
                    cat_text = self.overview_tree.item(cat_id)["text"]
                    cat_values = self.overview_tree.item(cat_id)["values"]
                    
                    # Add category row
                    overview_data.append([None, cat_text, None, None] + [None] * 13)
                    
                    # Add items under category
                    for item_id in self.overview_tree.get_children(cat_id):
                        item_values = self.overview_tree.item(item_id)["values"]
                        if len(item_values) >= 15:
                            row = [None, item_values[1], None, item_values[-1]] + list(item_values[2:14])
                            overview_data.append(row)
                    
                    overview_data.append([None] * 17)  # Empty row
                
                overview_df = pd.DataFrame(overview_data)
                overview_df.to_excel(writer, sheet_name='Budget Overview', index=False, header=False)
                
                # Create Turnover Detail sheet
                detail_data = []
                detail_data.append([None, f'Profit Centre - {area}', None, None] + [None] * 13)
                detail_data.append([None, f'Turnover Detail Analysis {year}', None, None] + [None] * 13)
                detail_data.append([None] * 17)
                detail_data.append([None] * 17)
                detail_data.append([None, 'PROJECT COST CENTRE', None, 'Totals', None] + month_dates)
                
                # Process detail tree data
                for project_id in self.detail_tree.get_children():
                    project_text = self.detail_tree.item(project_id)["text"]
                    project_values = self.detail_tree.item(project_id)["values"]
                    
                    if project_values and len(project_values) >= 15:
                        # Project header
                        detail_data.append([None, project_text, None, project_values[-1], None] + 
                                         [None] * 12)
                        
                        # Project items
                        for item_id in self.detail_tree.get_children(project_id):
                            item_values = self.detail_tree.item(item_id)["values"]
                            if len(item_values) >= 15:
                                row = [None, item_values[1], item_values[2], item_values[-1], None] + list(item_values[3:15])
                                detail_data.append(row)
                        
                        detail_data.append([None] * 17)  # Empty row
                
                detail_df = pd.DataFrame(detail_data)
                detail_df.to_excel(writer, sheet_name='Turnover Detail', index=False, header=False)
            
            messagebox.showinfo("Success", f"Forecast exported to {filename}")
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to export:\n{str(e)}")
            import traceback
            traceback.print_exc()
    
    def save_forecast(self):
        """Save forecast to JSON"""
        filename = filedialog.asksaveasfilename(
            defaultextension=".json",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")],
            initialname=f"PAC_Forecast_{self.year_var.get()}.json"
        )
        
        if not filename:
            return
        
        try:
            # Collect overview data
            overview_data = {}
            for cat_id in self.overview_tree.get_children():
                cat_text = self.overview_tree.item(cat_id)["text"]
                overview_data[cat_text] = {}
                for item_id in self.overview_tree.get_children(cat_id):
                    item_values = self.overview_tree.item(item_id)["values"]
                    if len(item_values) >= 15:
                        overview_data[cat_text][item_values[1]] = {
                            'months': list(item_values[2:14]),
                            'total': item_values[-1]
                        }
            
            # Collect detail data
            detail_data = {}
            for project_id in self.detail_tree.get_children():
                project_text = self.detail_tree.item(project_id)["text"]
                project_values = self.detail_tree.item(project_id)["values"]
                detail_data[project_text] = {
                    'total': project_values[-1] if project_values else 0,
                    'items': []
                }
                for item_id in self.detail_tree.get_children(project_id):
                    item_values = self.detail_tree.item(item_id)["values"]
                    if len(item_values) >= 15:
                        detail_data[project_text]['items'].append({
                            'cost_type': item_values[1],
                            'percentage': item_values[2],
                            'months': list(item_values[3:15]),
                            'total': item_values[-1]
                        })
            
            forecast_data = {
                'year': self.year_var.get(),
                'area': self.area_var.get(),
                'overview': overview_data,
                'detail': detail_data
            }
            
            with open(filename, 'w') as f:
                json.dump(forecast_data, f, indent=2)
            
            messagebox.showinfo("Success", f"Forecast saved to {filename}")
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save:\n{str(e)}")
    
    def load_forecast(self):
        """Load forecast from JSON"""
        filename = filedialog.askopenfilename(
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")]
        )
        
        if not filename:
            return
        
        try:
            with open(filename, 'r') as f:
                forecast_data = json.load(f)
            
            # Load basic info
            self.year_var.set(forecast_data.get('year', str(self.current_year)))
            self.area_var.set(forecast_data.get('area', ''))
            
            # Clear trees
            self.overview_tree.delete(*self.overview_tree.get_children())
            self.detail_tree.delete(*self.detail_tree.get_children())
            
            # Reload overview
            self.populate_overview_structure()
            overview_data = forecast_data.get('overview', {})
            for cat_id in self.overview_tree.get_children():
                cat_text = self.overview_tree.item(cat_id)["text"]
                if cat_text in overview_data:
                    for item_id in self.overview_tree.get_children(cat_id):
                        item_values = list(self.overview_tree.item(item_id)["values"])
                        item_name = item_values[1]
                        if item_name in overview_data[cat_text]:
                            item_data = overview_data[cat_text][item_name]
                            new_values = [item_values[0], item_values[1]] + item_data['months'] + [item_data['total']]
                            self.overview_tree.item(item_id, values=new_values)
            
            # Reload detail
            detail_data = forecast_data.get('detail', {})
            for project_name, project_info in detail_data.items():
                project_id = self.detail_tree.insert("", tk.END, text=project_name,
                                                    values=[project_name, "", ""] + [0]*12 + [project_info['total']],
                                                    tags=("project",))
                for item in project_info.get('items', []):
                    values = [project_name, item['cost_type'], item['percentage']] + item['months'] + [item['total']]
                    self.detail_tree.insert(project_id, tk.END, text="", values=values)
            
            messagebox.showinfo("Success", f"Forecast loaded from {filename}")
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load:\n{str(e)}")
    
    def generate_summary(self):
        """Generate forecast summary"""
        # Calculate totals
        turnover_total = 0
        direct_costs_total = 0
        overheads_total = 0
        
        for cat_id in self.overview_tree.get_children():
            cat_text = self.overview_tree.item(cat_id)["text"]
            for item_id in self.overview_tree.get_children(cat_id):
                item_values = self.overview_tree.item(item_id)["values"]
                if len(item_values) >= 15:
                    total = float(item_values[-1]) if item_values[-1] else 0
                    if cat_text == "Turnover":
                        turnover_total += total
                    elif cat_text == "Direct Costs":
                        direct_costs_total += total
                    elif cat_text == "Overheads":
                        overheads_total += total
        
        net_margin = turnover_total - direct_costs_total
        operating_profit = net_margin - overheads_total
        
        # Create summary window
        summary_window = tk.Toplevel(self.root)
        summary_window.title("Forecast Summary")
        summary_window.geometry("500x400")
        
        summary_text = f"""
PAC Forecast Summary - {self.year_var.get()}
Area: {self.area_var.get()}

{'='*50}
TURNOVER
{'='*50}
Total Turnover: ${turnover_total:,.2f}

{'='*50}
DIRECT COSTS
{'='*50}
Total Direct Costs: ${direct_costs_total:,.2f}

{'='*50}
MARGINS
{'='*50}
Net Margin: ${net_margin:,.2f}
Net Margin %: {(net_margin/turnover_total*100) if turnover_total > 0 else 0:.2f}%

{'='*50}
OVERHEADS
{'='*50}
Total Overheads: ${overheads_total:,.2f}

{'='*50}
OPERATING PROFIT
{'='*50}
Operating Profit/(Loss): ${operating_profit:,.2f}
Operating Profit %: {(operating_profit/turnover_total*100) if turnover_total > 0 else 0:.2f}%
"""
        
        text_widget = tk.Text(summary_window, wrap=tk.WORD, font=("Courier", 10))
        text_widget.insert("1.0", summary_text)
        text_widget.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        text_widget.config(state=tk.DISABLED)


def main():
    root = tk.Tk()
    app = PACForecastTool(root)
    root.mainloop()


if __name__ == "__main__":
    main()

