"""
GUI INTERFACE FOR HS CODE SYSTEM
==================================
Desktop application using Tkinter
Run this after the main system is set up
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
from datetime import datetime

# Import from the main system
# from complete_hs_system import HSCodeDatabase, ReportGenerator


class HSCodeGUI:
    """
    Desktop GUI application for HS Code management
    Excel equivalent: User-friendly forms and interfaces
    """
    
    def __init__(self, root):
        self.root = root
        self.root.title("HS Code Analysis System")
        self.root.geometry("1200x800")
        
        # Initialize database (uncomment when running with main system)
        # self.db = HSCodeDatabase()
        # self.reporter = ReportGenerator(self.db)
        
        self.setup_ui()
    
    def setup_ui(self):
        """Create the main user interface"""
        
        # Create notebook (tabs)
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Tab 1: Search
        self.search_tab = ttk.Frame(notebook)
        notebook.add(self.search_tab, text="Search HS Codes")
        self.create_search_tab()
        
        # Tab 2: Duty Calculator
        self.calc_tab = ttk.Frame(notebook)
        notebook.add(self.calc_tab, text="Duty Calculator")
        self.create_calculator_tab()
        
        # Tab 3: Declarations
        self.decl_tab = ttk.Frame(notebook)
        notebook.add(self.decl_tab, text="Declarations")
        self.create_declarations_tab()
        
        # Tab 4: Reports
        self.report_tab = ttk.Frame(notebook)
        notebook.add(self.report_tab, text="Reports")
        self.create_reports_tab()
        
        # Tab 5: Dashboard
        self.dash_tab = ttk.Frame(notebook)
        notebook.add(self.dash_tab, text="Dashboard")
        self.create_dashboard_tab()
    
    def create_search_tab(self):
        """Search HS codes tab"""
        
        # Search frame
        search_frame = ttk.LabelFrame(self.search_tab, text="Search HS Codes", padding=10)
        search_frame.pack(fill='x', padx=10, pady=10)
        
        ttk.Label(search_frame, text="Search Term:").grid(row=0, column=0, sticky='w', padx=5, pady=5)
        self.search_entry = ttk.Entry(search_frame, width=50)
        self.search_entry.grid(row=0, column=1, padx=5, pady=5)
        
        self.fuzzy_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(search_frame, text="Fuzzy Matching", variable=self.fuzzy_var).grid(
            row=0, column=2, padx=5, pady=5
        )
        
        ttk.Button(search_frame, text="Search", command=self.perform_search).grid(
            row=0, column=3, padx=5, pady=5
        )
        
        # Results frame
        results_frame = ttk.LabelFrame(self.search_tab, text="Results", padding=10)
        results_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Create treeview for results
        columns = ('hs_code', 'description', 'chapter', 'duty_rate')
        self.search_tree = ttk.Treeview(results_frame, columns=columns, show='headings', height=15)
        
        self.search_tree.heading('hs_code', text='HS Code')
        self.search_tree.heading('description', text='Description')
        self.search_tree.heading('chapter', text='Chapter')
        self.search_tree.heading('duty_rate', text='Duty Rate')
        
        self.search_tree.column('hs_code', width=100)
        self.search_tree.column('description', width=500)
        self.search_tree.column('chapter', width=200)
        self.search_tree.column('duty_rate', width=100)
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(results_frame, orient='vertical', command=self.search_tree.yview)
        self.search_tree.configure(yscrollcommand=scrollbar.set)
        
        self.search_tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        
        # Bind double-click to view details
        self.search_tree.bind('<Double-1>', self.view_code_details)
    
    def create_calculator_tab(self):
        """Duty calculator tab"""
        
        calc_frame = ttk.LabelFrame(self.calc_tab, text="Duty Calculator", padding=20)
        calc_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Input fields
        ttk.Label(calc_frame, text="HS Code:", font=('Arial', 10)).grid(
            row=0, column=0, sticky='w', padx=5, pady=10
        )
        self.calc_hs_entry = ttk.Entry(calc_frame, width=30, font=('Arial', 10))
        self.calc_hs_entry.grid(row=0, column=1, padx=5, pady=10)
        
        ttk.Label(calc_frame, text="Declared Value:", font=('Arial', 10)).grid(
            row=1, column=0, sticky='w', padx=5, pady=10
        )
        self.calc_value_entry = ttk.Entry(calc_frame, width=30, font=('Arial', 10))
        self.calc_value_entry.grid(row=1, column=1, padx=5, pady=10)
        
        ttk.Label(calc_frame, text="Currency:", font=('Arial', 10)).grid(
            row=2, column=0, sticky='w', padx=5, pady=10
        )
        self.calc_currency = ttk.Combobox(calc_frame, width=28, font=('Arial', 10), 
                                         values=['USD', 'EUR', 'GBP', 'ZAR', 'JPY', 'CNY'])
        self.calc_currency.set('USD')
        self.calc_currency.grid(row=2, column=1, padx=5, pady=10)
        
        ttk.Button(calc_frame, text="Calculate Duty", command=self.calculate_duty).grid(
            row=3, column=0, columnspan=2, pady=20
        )
        
        # Results display
        results_frame = ttk.LabelFrame(calc_frame, text="Calculation Results", padding=10)
        results_frame.grid(row=4, column=0, columnspan=2, sticky='ew', padx=5, pady=10)
        
        self.calc_result_text = tk.Text(results_frame, height=15, width=70, font=('Courier', 10))
        self.calc_result_text.pack(fill='both', expand=True)
    
    def create_declarations_tab(self):
        """Declarations management tab"""
        
        # Input frame
        input_frame = ttk.LabelFrame(self.decl_tab, text="New Declaration", padding=10)
        input_frame.pack(fill='x', padx=10, pady=10)
        
        fields = [
            ("Declaration Number:", "decl_number"),
            ("HS Code:", "decl_hs"),
            ("Declared Value:", "decl_value"),
            ("Currency:", "decl_currency"),
            ("Origin Country:", "decl_origin"),
            ("Declaration Date:", "decl_date")
        ]
        
        self.decl_entries = {}
        for idx, (label, key) in enumerate(fields):
            ttk.Label(input_frame, text=label).grid(row=idx, column=0, sticky='w', padx=5, pady=5)
            
            if key == "decl_currency":
                entry = ttk.Combobox(input_frame, width=30, values=['USD', 'EUR', 'GBP', 'ZAR'])
                entry.set('USD')
            elif key == "decl_date":
                entry = ttk.Entry(input_frame, width=30)
                entry.insert(0, datetime.now().strftime('%Y-%m-%d'))
            else:
                entry = ttk.Entry(input_frame, width=30)
            
            entry.grid(row=idx, column=1, padx=5, pady=5)
            self.decl_entries[key] = entry
        
        ttk.Button(input_frame, text="Submit Declaration", 
                  command=self.submit_declaration).grid(row=len(fields), column=0, 
                                                        columnspan=2, pady=10)
        
        # Declarations list
        list_frame = ttk.LabelFrame(self.decl_tab, text="Recent Declarations", padding=10)
        list_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        columns = ('decl_num', 'hs_code', 'value', 'risk', 'status')
        self.decl_tree = ttk.Treeview(list_frame, columns=columns, show='headings', height=10)
        
        self.decl_tree.heading('decl_num', text='Declaration #')
        self.decl_tree.heading('hs_code', text='HS Code')
        self.decl_tree.heading('value', text='Value')
        self.decl_tree.heading('risk', text='Risk Score')
        self.decl_tree.heading('status', text='Status')
        
        scrollbar = ttk.Scrollbar(list_frame, orient='vertical', command=self.decl_tree.yview)
        self.decl_tree.configure(yscrollcommand=scrollbar.set)
        
        self.decl_tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        
        # Refresh button
        ttk.Button(list_frame, text="Refresh", command=self.refresh_declarations).pack(pady=5)
    
    def create_reports_tab(self):
        """Reports generation tab"""
        
        report_frame = ttk.LabelFrame(self.report_tab, text="Generate Reports", padding=20)
        report_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        ttk.Label(report_frame, text="Select Report Type:", 
                 font=('Arial', 12, 'bold')).pack(pady=10)
        
        # Monthly report
        monthly_frame = ttk.LabelFrame(report_frame, text="Monthly Trade Report", padding=15)
        monthly_frame.pack(fill='x', pady=10)
        
        ttk.Label(monthly_frame, text="Year:").grid(row=0, column=0, padx=5, pady=5)
        self.report_year = ttk.Entry(monthly_frame, width=10)
        self.report_year.insert(0, str(datetime.now().year))
        self.report_year.grid(row=0, column=1, padx=5, pady=5)
        
        ttk.Label(monthly_frame, text="Month:").grid(row=0, column=2, padx=5, pady=5)
        self.report_month = ttk.Combobox(monthly_frame, width=10, 
                                        values=list(range(1, 13)))
        self.report_month.set(datetime.now().month)
        self.report_month.grid(row=0, column=3, padx=5, pady=5)
        
        ttk.Button(monthly_frame, text="Generate Monthly Report", 
                  command=self.generate_monthly_report).grid(row=0, column=4, padx=10, pady=5)
        
        # Statistics export
        export_frame = ttk.LabelFrame(report_frame, text="Export Data", padding=15)
        export_frame.pack(fill='x', pady=10)
        
        ttk.Button(export_frame, text="Export All Declarations to CSV", 
                  command=self.export_declarations).pack(pady=5)
        
        ttk.Button(export_frame, text="Export Trade Statistics to CSV", 
                  command=self.export_statistics).pack(pady=5)
        
        # Report status
        self.report_status = ttk.Label(report_frame, text="", font=('Arial', 10))
        self.report_status.pack(pady=20)
    
    def create_dashboard_tab(self):
        """Dashboard with key metrics"""
        
        dash_frame = ttk.Frame(self.dash_tab, padding=20)
        dash_frame.pack(fill='both', expand=True)
        
        ttk.Label(dash_frame, text="Dashboard Overview", 
                 font=('Arial', 16, 'bold')).pack(pady=10)
        
        # Metrics frame
        metrics_frame = ttk.Frame(dash_frame)
        metrics_frame.pack(fill='x', pady=20)
        
        # Create metric cards
        self.metric_labels = {}
        metrics = [
            ('Total Declarations', 'total_decl'),
            ('Total Trade Value', 'total_value'),
            ('Total Duty Collected', 'total_duty'),
            ('Avg Risk Score', 'avg_risk')
        ]
        
        for idx, (label, key) in enumerate(metrics):
            card = ttk.LabelFrame(metrics_frame, text=label, padding=15)
            card.grid(row=0, column=idx, padx=10, pady=5, sticky='ew')
            
            value_label = ttk.Label(card, text="--", font=('Arial', 20, 'bold'))
            value_label.pack()
            self.metric_labels[key] = value_label
        
        # Risk distribution
        risk_frame = ttk.LabelFrame(dash_frame, text="Risk Distribution", padding=15)
        risk_frame.pack(fill='both', expand=True, pady=10)
        
        self.risk_text = tk.Text(risk_frame, height=15, font=('Courier', 10))
        self.risk_text.pack(fill='both', expand=True)
        
        # Refresh button
        ttk.Button(dash_frame, text="Refresh Dashboard", 
                  command=self.refresh_dashboard).pack(pady=10)
    
    # ==================== EVENT HANDLERS ====================
    
    def perform_search(self):
        """Search for HS codes"""
        search_term = self.search_entry.get()
        
        if not search_term:
            messagebox.showwarning("Input Required", "Please enter a search term")
            return
        
        # Clear existing results
        for item in self.search_tree.get_children():
            self.search_tree.delete(item)
        
        # Perform search (replace with actual database call)
        # results = self.db.search_by_keyword(search_term, self.fuzzy_var.get())
        
        # Sample results for demonstration
        sample_results = [
            ('8471.30', 'Portable automatic data processing machines', '84 - Machinery', '0%'),
            ('8471.41', 'Automatic data processing machines with CPU', '84 - Machinery', '0%')
        ]
        
        for result in sample_results:
            self.search_tree.insert('', 'end', values=result)
    
    def view_code_details(self, event):
        """View detailed information about selected code"""
        selection = self.search_tree.selection()
        if selection:
            item = self.search_tree.item(selection[0])
            hs_code = item['values'][0]
            messagebox.showinfo("Code Details", f"Viewing details for: {hs_code}")
    
    def calculate_duty(self):
        """Calculate import duty"""
        hs_code = self.calc_hs_entry.get()
        value_str = self.calc_value_entry.get()
        currency = self.calc_currency.get()
        
        if not hs_code or not value_str:
            messagebox.showwarning("Input Required", "Please enter HS code and value")
            return
        
        try:
            value = float(value_str)
            
            # Calculate duty (replace with actual database call)
            # duty_result = self.db.calculate_duty(hs_code, value, currency)
            
            # Sample calculation
            duty_rate = 12.5
            duty_amount = value * (duty_rate / 100)
            total = value + duty_amount
            
            result_text = f"""
DUTY CALCULATION RESULTS
========================

HS Code: {hs_code}
Description: Sample product description

Declared Value: {value:,.2f} {currency}
Duty Rate: {duty_rate}%
Duty Amount: {duty_amount:,.2f} {currency}
Total Value: {total:,.2f} {currency}

Requirements:
- Sample requirement 1
- Sample requirement 2
            """
            
            self.calc_result_text.delete('1.0', 'end')
            self.calc_result_text.insert('1.0', result_text)
            
        except ValueError:
            messagebox.showerror("Invalid Input", "Please enter a valid number for value")
    
    def submit_declaration(self):
        """Submit a new declaration"""
        decl_data = {
            'declaration_number': self.decl_entries['decl_number'].get(),
            'hs_code': self.decl_entries['decl_hs'].get(),
            'declared_value': self.decl_entries['decl_value'].get(),
            'currency': self.decl_entries['decl_currency'].get(),
            'origin_country': self.decl_entries['decl_origin'].get(),
            'declaration_date': self.decl_entries['decl_date'].get()
        }
        
        # Validate
        if not all([decl_data['declaration_number'], decl_data['hs_code'], 
                   decl_data['declared_value']]):
            messagebox.showwarning("Input Required", "Please fill all required fields")
            return
        
        try:
            value = float(decl_data['declared_value'])
            
            # Submit to database (replace with actual call)
            # success, message = self.db.add_declaration(decl_data)
            
            messagebox.showinfo("Success", "Declaration submitted successfully!")
            
            # Clear form
            for entry in self.decl_entries.values():
                if isinstance(entry, ttk.Entry):
                    entry.delete(0, 'end')
            
            self.refresh_declarations()
            
        except ValueError:
            messagebox.showerror("Invalid Input", "Invalid declared value")
    
    def refresh_declarations(self):
        """Refresh declarations list"""
        for item in self.decl_tree.get_children():
            self.decl_tree.delete(item)
        
        # Load from database (replace with actual call)
        # declarations = self.db.get_declarations()
        
        # Sample data
        sample_decl = [
            ('DEC-2026-001', '8471.30', '$25,000', '45', 'Approved'),
            ('DEC-2026-002', '0901.21', '$8,000', '28', 'Approved')
        ]
        
        for decl in sample_decl:
            self.decl_tree.insert('', 'end', values=decl)
    
    def generate_monthly_report(self):
        """Generate monthly trade report"""
        year = self.report_year.get()
        month = self.report_month.get()
        
        try:
            filename = f"trade_report_{year}_{month}.xlsx"
            
            # Generate report (replace with actual call)
            # success, message = self.reporter.generate_monthly_report(
            #     int(year), int(month), filename
            # )
            
            self.report_status.config(text=f"✓ Report generated: {filename}")
            messagebox.showinfo("Success", f"Report saved to {filename}")
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to generate report: {str(e)}")
    
    def export_declarations(self):
        """Export declarations to CSV"""
        filename = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        
        if filename:
            # Export (replace with actual call)
            # declarations = self.db.get_declarations()
            # declarations.to_csv(filename, index=False)
            
            messagebox.showinfo("Success", f"Data exported to {filename}")
    
    def export_statistics(self):
        """Export statistics to CSV"""
        filename = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        
        if filename:
            messagebox.showinfo("Success", f"Statistics exported to {filename}")
    
    def refresh_dashboard(self):
        """Refresh dashboard metrics"""
        # Get dashboard data (replace with actual call)
        # dashboard = self.reporter.generate_dashboard_data()
        
        # Update metrics (sample data)
        self.metric_labels['total_decl'].config(text="156")
        self.metric_labels['total_value'].config(text="$2.5M")
        self.metric_labels['total_duty'].config(text="$187K")
        self.metric_labels['avg_risk'].config(text="42.3")
        
        # Update risk distribution
        risk_text = """
RISK DISTRIBUTION
=================

Low Risk (0-40):      89 declarations (57%)
Medium Risk (41-70):  54 declarations (35%)
High Risk (71-100):   13 declarations (8%)

TOP ORIGIN COUNTRIES
====================
China (CN):    45 declarations
USA (US):      32 declarations
Germany (DE):  24 declarations
Brazil (BR):   18 declarations
        """
        
        self.risk_text.delete('1.0', 'end')
        self.risk_text.insert('1.0', risk_text)


# ==================== RUN GUI ====================

def run_gui():
    """Launch the GUI application"""
    root = tk.Tk()
    app = HSCodeGUI(root)
    root.mainloop()


if __name__ == "__main__":
    run_gui()