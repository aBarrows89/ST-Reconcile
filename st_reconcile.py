#!/usr/bin/env python3
"""
Simple Tire Backlog Reconciliation Tool
Matches RT store export against backlog by IET #/Part.
Edits the original backlog file directly.
"""

import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from datetime import datetime
import os

class ReconcileApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Simple Tire Backlog Reconciliation")
        self.root.geometry("600x450")
        self.root.resizable(False, False)
        
        self.backlog_path = tk.StringVar()
        self.rt_path = tk.StringVar()
        
        self.create_widgets()
    
    def create_widgets(self):
        # Title
        title = tk.Label(self.root, text="Simple Tire Backlog Reconciliation", 
                        font=("Arial", 16, "bold"))
        title.pack(pady=20)
        
        # Backlog file selection
        frame1 = tk.Frame(self.root)
        frame1.pack(fill="x", padx=40, pady=10)
        
        tk.Label(frame1, text="1. Backlog File (Simple Workbook):", font=("Arial", 10)).pack(anchor="w")
        
        backlog_frame = tk.Frame(frame1)
        backlog_frame.pack(fill="x", pady=5)
        
        tk.Entry(backlog_frame, textvariable=self.backlog_path, width=50).pack(side="left")
        tk.Button(backlog_frame, text="Browse", command=self.browse_backlog).pack(side="left", padx=10)
        
        # RT file selection
        frame2 = tk.Frame(self.root)
        frame2.pack(fill="x", padx=40, pady=10)
        
        tk.Label(frame2, text="2. RT Store Export (Stored Purchases):", font=("Arial", 10)).pack(anchor="w")
        
        rt_frame = tk.Frame(frame2)
        rt_frame.pack(fill="x", pady=5)
        
        tk.Entry(rt_frame, textvariable=self.rt_path, width=50).pack(side="left")
        tk.Button(rt_frame, text="Browse", command=self.browse_rt).pack(side="left", padx=10)
        
        # Reconcile button
        tk.Button(self.root, text="Reconcile", command=self.reconcile,
                 font=("Arial", 12, "bold"), bg="#4472C4", fg="white",
                 width=20, height=2).pack(pady=30)
        
        # Status label
        self.status = tk.Label(self.root, text="", font=("Arial", 10))
        self.status.pack(pady=10)
        
        # Results frame
        self.results_frame = tk.Frame(self.root)
        self.results_frame.pack(fill="x", padx=40)
    
    def browse_backlog(self):
        path = filedialog.askopenfilename(
            title="Select Backlog File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if path:
            self.backlog_path.set(path)
    
    def browse_rt(self):
        path = filedialog.askopenfilename(
            title="Select RT Store Export",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if path:
            self.rt_path.set(path)
    
    def find_column(self, df, possible_names):
        """Find column matching any of the possible names (case-insensitive)"""
        for col in df.columns:
            col_lower = col.lower().strip()
            for name in possible_names:
                if col_lower == name.lower().strip():
                    return col
        return None
    
    def reconcile(self):
        if not self.backlog_path.get():
            messagebox.showerror("Error", "Please select a backlog file")
            return
        if not self.rt_path.get():
            messagebox.showerror("Error", "Please select an RT store export file")
            return
        
        self.status.config(text="Processing...")
        self.root.update()
        
        try:
            # Load backlog - try 'IE Tire' sheet first, fallback to first sheet
            try:
                backlog = pd.read_excel(self.backlog_path.get(), sheet_name='IE Tire')
                sheet_name = 'IE Tire'
            except:
                backlog = pd.read_excel(self.backlog_path.get())
                sheet_name = None
            
            # Find part column in backlog - prioritize IET #
            backlog_part_col = self.find_column(backlog, ['IET #', 'IET#', 'iet #', 'iet#'])
            if not backlog_part_col:
                backlog_part_col = self.find_column(backlog, ['part_number', 'part', 'sku', 'partnumber'])
            
            if not backlog_part_col:
                messagebox.showerror("Error", f"Could not find IET # or part_number column in backlog.\nColumns found: {list(backlog.columns)}")
                return
            
            # Find qty column
            backlog_qty_col = self.find_column(backlog, ['return_qty', 'qty', 'quantity'])
            
            if not backlog_qty_col:
                messagebox.showerror("Error", f"Could not find quantity column in backlog.\nColumns found: {list(backlog.columns)}")
                return
            
            # Find value column
            backlog_value_col = self.find_column(backlog, ['total_return_value', 'value', 'total', 'price'])
            
            # Load RT export
            rt = pd.read_excel(self.rt_path.get())
            
            # Find part column in RT
            rt_part_col = self.find_column(rt, ['Part', 'part', 'part_number', 'sku', 'iet #'])
            
            if not rt_part_col:
                messagebox.showerror("Error", f"Could not find Part column in RT export.\nColumns found: {list(rt.columns)}")
                return
            
            # Find qty column in RT
            rt_qty_col = self.find_column(rt, ['Part Qty', 'part qty', 'qty', 'quantity'])
            
            if not rt_qty_col:
                rt['_qty'] = 1
                rt_qty_col = '_qty'
            
            # Aggregate RT by part
            rt_summary = rt.groupby(rt_part_col)[rt_qty_col].sum().to_dict()
            
            # Track results
            received_rows = []
            unmatched_scans = []
            matched_count = 0
            matched_qty = 0
            
            # Process each RT part
            for part, rt_qty in rt_summary.items():
                part_str = str(part).strip()
                
                # Find in backlog
                mask = backlog[backlog_part_col].astype(str).str.strip() == part_str
                matching_indices = backlog[mask].index.tolist()
                
                if not matching_indices:
                    unmatched_scans.append({'Part': part_str, 'Qty': rt_qty})
                    continue
                
                remaining = rt_qty
                
                for idx in matching_indices:
                    if remaining <= 0:
                        break
                    
                    backlog_qty = backlog.loc[idx, backlog_qty_col]
                    if pd.isna(backlog_qty) or backlog_qty <= 0:
                        continue
                    
                    # Calculate unit price
                    unit_price = 0
                    if backlog_value_col:
                        total_val = backlog.loc[idx, backlog_value_col]
                        if pd.notna(total_val) and backlog_qty > 0:
                            unit_price = total_val / backlog_qty
                    
                    # Take what we can
                    take = min(remaining, backlog_qty)
                    
                    # Add to received
                    row = backlog.loc[idx].copy()
                    row[backlog_qty_col] = take
                    if backlog_value_col:
                        row[backlog_value_col] = round(take * unit_price, 2)
                    received_rows.append(row)
                    
                    # Update backlog
                    new_qty = backlog_qty - take
                    backlog.loc[idx, backlog_qty_col] = new_qty
                    if backlog_value_col:
                        backlog.loc[idx, backlog_value_col] = round(new_qty * unit_price, 2)
                    
                    remaining -= take
                    matched_qty += take
                    matched_count += 1
            
            # Remove zero qty rows from backlog
            backlog = backlog[backlog[backlog_qty_col] > 0]
            
            # Create dataframes
            received_df = pd.DataFrame(received_rows) if received_rows else pd.DataFrame()
            unmatched_df = pd.DataFrame(unmatched_scans) if unmatched_scans else pd.DataFrame()
            
            # Load any existing sheets we need to preserve (like Sheet1 pivot table)
            try:
                all_sheets = pd.read_excel(self.backlog_path.get(), sheet_name=None)
            except:
                all_sheets = {}
            
            # Save back to original file
            with pd.ExcelWriter(self.backlog_path.get(), engine='openpyxl') as writer:
                # Write updated backlog to IE Tire sheet
                backlog.to_excel(writer, sheet_name='IE Tire', index=False)
                
                # Write Ready_to_Receive sheet
                if len(received_df) > 0:
                    received_df.to_excel(writer, sheet_name='Ready_to_Receive', index=False)
                
                # Write Unmatched if any
                if len(unmatched_df) > 0:
                    unmatched_df.to_excel(writer, sheet_name='Unmatched_Scans', index=False)
            
            # Show results
            self.status.config(text=f"Done! Updated: {os.path.basename(self.backlog_path.get())}")
            
            for widget in self.results_frame.winfo_children():
                widget.destroy()
            
            results = f"Matched rows: {matched_count}\n"
            results += f"Total qty received: {int(matched_qty)}\n"
            results += f"Remaining backlog: {len(backlog)}\n"
            results += f"Ready to receive: {len(received_df)}\n"
            results += f"Unmatched: {len(unmatched_df)}"
            
            tk.Label(self.results_frame, text=results, font=("Arial", 10), justify="left").pack(anchor="w")
            
            messagebox.showinfo("Success", 
                f"Reconciliation complete!\n\n{results}\n\nUpdated file:\n{self.backlog_path.get()}")
            
        except Exception as e:
            self.status.config(text="Error")
            messagebox.showerror("Error", str(e))

def main():
    root = tk.Tk()
    app = ReconcileApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()
