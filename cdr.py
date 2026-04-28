import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import requests
import webbrowser
from geopy.geocoders import Nominatim
import io 

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.section import WD_ORIENT

class AdvancedCDRAnalyzer:
    def __init__(self, root):
        self.root = root
        self.root.title("Advanced CDR Forensic Analyzer")
        self.root.geometry("1200x800")
        
        self.df = None          
        self.filtered_df = None 
        self.search_timer = None 
        self.current_fig = None       
        self.last_location_data = []  # Changed to list for better Word formatting
        
        self.create_header()
        
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        self.tab_dashboard = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_dashboard, text="CDR Dashboard")
        
        self.tab_locator = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_locator, text="Cell Tower Locator")
        
        self.build_dashboard_tab()
        self.build_locator_tab()

    def create_header(self):
        header_frame = tk.Frame(self.root, bg="#2c3e50", pady=15)
        header_frame.pack(fill=tk.X)
        
        title = tk.Label(header_frame, text="CDR Forensic Analysis Suite", 
                         font=("Helvetica", 18, "bold"), fg="white", bg="#2c3e50")
        title.pack(side=tk.LEFT, padx=20)
        
        btn_frame = tk.Frame(header_frame, bg="#2c3e50")
        btn_frame.pack(side=tk.RIGHT, padx=20)

        upload_btn = tk.Button(btn_frame, text="1. Load Custom CSV", command=self.load_data, 
                               font=("Helvetica", 10, "bold"), bg="#27ae60", fg="white", relief=tk.FLAT, padx=10)
        upload_btn.pack(side=tk.LEFT, padx=5)

        export_btn = tk.Button(btn_frame, text="2. Export Report (.docx)", command=self.export_report, 
                               font=("Helvetica", 10, "bold"), bg="#8e44ad", fg="white", relief=tk.FLAT, padx=10)
        export_btn.pack(side=tk.LEFT, padx=5)

    # ---------------------------------------------------------
    # TAB 1: CDR DASHBOARD LOGIC
    # ---------------------------------------------------------
    def build_dashboard_tab(self):
        self.create_search_bar(self.tab_dashboard)
        self.create_summary_cards(self.tab_dashboard)
        self.create_main_body(self.tab_dashboard)

    def create_search_bar(self, parent):
        search_frame = tk.Frame(parent, pady=10)
        search_frame.pack(fill=tk.X, padx=20)
        
        tk.Label(search_frame, text="Search Name or Number:", font=("Helvetica", 11, "bold")).pack(side=tk.LEFT)
        self.search_var = tk.StringVar()
        self.search_var.trace("w", self.on_search_type)
        
        search_entry = tk.Entry(search_frame, textvariable=self.search_var, width=40, font=("Helvetica", 11))
        search_entry.pack(side=tk.LEFT, padx=10)

    def on_search_type(self, *args):
        if self.search_timer is not None:
            self.root.after_cancel(self.search_timer)
        self.search_timer = self.root.after(400, self.apply_filter)

    def create_summary_cards(self, parent):
        self.summary_frame = tk.Frame(parent, pady=5)
        self.summary_frame.pack(fill=tk.X, padx=20)
        
        self.total_calls_var = tk.StringVar(value="Total Calls: 0")
        self.avg_duration_var = tk.StringVar(value="Avg Duration: 0s")
        
        tk.Label(self.summary_frame, textvariable=self.total_calls_var, font=("Helvetica", 12), 
                 bg="#ecf0f1", width=25, pady=10, relief=tk.RIDGE).pack(side=tk.LEFT, padx=10)
        tk.Label(self.summary_frame, textvariable=self.avg_duration_var, font=("Helvetica", 12), 
                 bg="#ecf0f1", width=25, pady=10, relief=tk.RIDGE).pack(side=tk.LEFT, padx=10)

    def create_main_body(self, parent):
        self.body_frame = tk.Frame(parent)
        self.body_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        
        table_frame = tk.Frame(self.body_frame)
        table_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        columns = ("Sr. No", "Name:", "Number", "Type", "SIM", "Date", "Time", "Duration", "Tags:", "Notes:", "UniqueID")
        
        scroll_y = ttk.Scrollbar(table_frame)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        scroll_x = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL)
        scroll_x.pack(side=tk.BOTTOM, fill=tk.X)
        
        self.tree = ttk.Treeview(table_frame, yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set, 
                                 columns=columns, show="headings")
        self.tree.pack(fill=tk.BOTH, expand=True)
        
        scroll_y.config(command=self.tree.yview)
        scroll_x.config(command=self.tree.xview)
        
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=90, anchor=tk.CENTER) 
            
        self.chart_frame = tk.Frame(self.body_frame, width=500)
        self.chart_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(20, 0))

    def load_data(self):
        file_path = filedialog.askopenfilename(filetypes=[("CSV Files", "*.csv")])
        if not file_path: return
        try:
            self.df = pd.read_csv(file_path)
            if 'Type' in self.df.columns:
                self.df['Type'] = self.df['Type'].fillna('Unknown').astype(str).str.capitalize()
            self.filtered_df = self.df.copy()
            self.update_dashboard()
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load file\n{e}")

    def apply_filter(self):
        if self.df is None: return
        search_term = self.search_var.get().lower()
        if search_term == "":
            self.filtered_df = self.df.copy()
        else:
            mask = (self.df['Name:'].fillna('').astype(str).str.lower().str.contains(search_term) |
                    self.df['Number'].fillna('').astype(str).str.lower().str.contains(search_term))
            self.filtered_df = self.df[mask]
        self.update_dashboard()

    def update_dashboard(self):
        total_calls = len(self.filtered_df)
        avg_dur = pd.to_numeric(self.filtered_df['Duration'], errors='coerce').mean()
        self.total_calls_var.set(f"Total Calls: {total_calls}")
        self.avg_duration_var.set(f"Avg Duration: {avg_dur:.1f} sec" if not pd.isna(avg_dur) else "Avg Duration: 0.0 sec")
        
        for row in self.tree.get_children(): self.tree.delete(row)
        for _, row in self.filtered_df.head(1000).iterrows():
            values = [row.get(col, "") for col in self.tree["columns"]]
            self.tree.insert("", tk.END, values=values)
        self.draw_chart()

    def draw_chart(self):
        for widget in self.chart_frame.winfo_children(): widget.destroy()
        if self.filtered_df.empty: 
            self.current_fig = None
            return

        # Made the figure slightly wider (6, 9) to prevent squishing in export
        self.current_fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(6, 9), dpi=100)
        
        top_numbers = self.filtered_df['Number'].value_counts().head(5).index
        top_data = self.filtered_df[self.filtered_df['Number'].isin(top_numbers)]
        
        if not top_data.empty and 'Type' in top_data.columns:
            pivot_df = top_data.groupby(['Number', 'Type']).size().unstack(fill_value=0)
            pivot_df = pivot_df.reindex(top_numbers)
            color_map = {'Incoming': '#2ecc71', 'Outgoing': '#3498db', 'Missed': '#e74c3c', 'Rejected': '#95a5a6', 'Accepted': '#f1c40f'}
            colors = [color_map.get(col, '#bdc3c7') for col in pivot_df.columns]
            
            pivot_df.plot(kind='bar', stacked=True, ax=ax1, color=colors)
            ax1.set_title('Top Contacts by Call Type', fontsize=11, fontweight='bold')
            ax1.set_ylabel('Total Calls', fontsize=9)
            ax1.set_xlabel('') 
            
            # Fixed the overlapping label issue
            ax1.tick_params(axis='x', rotation=30, labelsize=8)
            for label in ax1.get_xticklabels():
                label.set_ha('right')

            ax1.legend(title="Type", fontsize=8, bbox_to_anchor=(1.05, 1), loc='upper left')

            call_types = self.filtered_df['Type'].value_counts()
            pie_colors = [color_map.get(x, '#bdc3c7') for x in call_types.index]
            if not call_types.empty:
                # Added padding to pie chart to stop text clipping
                call_types.plot(kind='pie', ax=ax2, autopct='%1.1f%%', startangle=90, colors=pie_colors, textprops={'fontsize': 8}, pctdistance=0.75)
                ax2.set_ylabel('')
                ax2.set_title('Call Distribution', fontsize=11, fontweight='bold')

        self.current_fig.tight_layout(pad=2.0)
        canvas = FigureCanvasTkAgg(self.current_fig, master=self.chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    # ---------------------------------------------------------
    # TAB 2: CELL TOWER LOCATOR LOGIC
    # ---------------------------------------------------------
    def build_locator_tab(self):
        container = tk.Frame(self.tab_locator, pady=30, padx=50)
        container.pack(fill=tk.BOTH, expand=True)
        
        tk.Label(container, text="OpenCelliD Geolocation Lookup", font=("Helvetica", 16, "bold")).grid(row=0, column=0, columnspan=2, pady=(0, 20), sticky=tk.W)

        labels = ["MCC (Mobile Country Code):", "MNC (Mobile Network Code):", "LAC / TAC:", "Cell ID (CID):"]
        self.entries = {}
        for i, text in enumerate(labels):
            tk.Label(container, text=text, font=("Helvetica", 11)).grid(row=i+1, column=0, pady=10, sticky=tk.W)
            entry = tk.Entry(container, font=("Helvetica", 11), width=25)
            entry.grid(row=i+1, column=1, pady=10, padx=10)
            self.entries[text] = entry

        controls_frame = tk.Frame(container)
        controls_frame.grid(row=5, column=1, sticky=tk.W, pady=5)

        self.radio_var = tk.StringVar(value="lte")
        tk.Radiobutton(controls_frame, text="LTE", variable=self.radio_var, value="lte").pack(side=tk.LEFT)
        tk.Radiobutton(controls_frame, text="GSM", variable=self.radio_var, value="gsm").pack(side=tk.LEFT)

        self.hex_var = tk.BooleanVar(value=False)
        tk.Checkbutton(controls_frame, text="LAC/CID are Hex", variable=self.hex_var, 
                       fg="#c0392b", font=("Helvetica", 10, "bold")).pack(side=tk.LEFT, padx=(20, 0))

        btn_frame = tk.Frame(container)
        btn_frame.grid(row=6, column=1, pady=20, sticky=tk.W)
        search_btn = tk.Button(btn_frame, text="Locate Tower", command=self.locate_tower, bg="#3498db", fg="white", font=("Helvetica", 11, "bold"), padx=15)
        search_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.maps_btn = tk.Button(btn_frame, text="Open in Google Maps", command=self.open_maps, bg="#e67e22", fg="white", font=("Helvetica", 11, "bold"), state=tk.DISABLED)
        self.maps_btn.pack(side=tk.LEFT)

        self.result_text = tk.Text(container, height=8, width=70, font=("Courier", 11), bg="#f9f9f9", wrap=tk.WORD)
        self.result_text.grid(row=7, column=0, columnspan=2, pady=20)
        
        self.current_lat = None
        self.current_lon = None

    def locate_tower(self):
        mcc = self.entries["MCC (Mobile Country Code):"].get().strip()
        mnc = self.entries["MNC (Mobile Network Code):"].get().strip()
        lac = self.entries["LAC / TAC:"].get().strip()
        cid = self.entries["Cell ID (CID):"].get().strip()
        radio = self.radio_var.get()
        is_hex = self.hex_var.get()

        if not all([mcc, mnc, lac, cid]):
            messagebox.showwarning("Missing Input", "Please fill in all network fields.")
            return

        try:
            mcc_val = int(mcc)
            mnc_val = int(mnc)
            if is_hex:
                lac_val = int(lac, 16)
                cid_val = int(cid, 16)
            else:
                lac_val = int(lac, 0) if lac.lower().startswith('0x') else int(lac)
                cid_val = int(cid, 0) if cid.lower().startswith('0x') else int(cid)
        except ValueError:
            messagebox.showerror("Input Error", "Invalid characters found in your numbers. Did you forget to check the 'Hex' box?")
            return

        self.result_text.delete(1.0, tk.END)
        self.result_text.insert(tk.END, "Querying Unwired Labs API...\n")
        self.root.update()

        url = "https://us1.unwiredlabs.com/v2/process.php"
        payload = {
            "token": "pk.a0bcd63e0779157fd5ff2d6a343b007d",
            "radio": radio,
            "mcc": mcc_val,
            "mnc": mnc_val,
            "cells": [{"lac": lac_val, "cid": cid_val}]
        }

        try:
            response = requests.post(url, json=payload)
            data = response.json()

            if data.get("status") == "ok":
                self.current_lat = data.get("lat")
                self.current_lon = data.get("lon")
                accuracy = data.get("accuracy")
                address = data.get("address")
                
                if not address or address == "N/A" or address == "":
                    self.result_text.insert(tk.END, "Translating coordinates to street address...\n")
                    self.root.update()
                    try:
                        geolocator = Nominatim(user_agent="digital_forensics_toolkit")
                        location = geolocator.reverse(f"{self.current_lat}, {self.current_lon}")
                        address = location.address if location else "Address not found in OSM database."
                    except Exception:
                        address = "Geocoding failed."

                # Store as a list so the Word Document can print each line clearly
                self.last_location_data = [
                    f"Latitude : {self.current_lat}",
                    f"Longitude: {self.current_lon}",
                    f"Accuracy : {accuracy} meters",
                    f"Address  : {address}"
                ]
                              
                self.result_text.delete(1.0, tk.END)
                self.result_text.insert(tk.END, f"STATUS: SUCCESS\n" + "\n".join(self.last_location_data))
                self.maps_btn.config(state=tk.NORMAL) 
            else:
                self.result_text.delete(1.0, tk.END)
                self.result_text.insert(tk.END, f"API Error: {data.get('message', 'Tower not found.')}")
                self.maps_btn.config(state=tk.DISABLED)
                self.last_location_data = []

        except Exception as e:
            self.result_text.delete(1.0, tk.END)
            self.result_text.insert(tk.END, f"Connection Error: {e}")
            self.maps_btn.config(state=tk.DISABLED)

    def open_maps(self):
        if self.current_lat and self.current_lon:
            url = f"https://www.google.com/maps/place/{self.current_lat},{self.current_lon}"
            webbrowser.open(url)

    # ---------------------------------------------------------
    # WORD EXPORT LOGIC (UPDATED WITH LANDSCAPE & DATA TABLE)
    # ---------------------------------------------------------
    def export_report(self):
        if self.filtered_df is None or self.filtered_df.empty:
            messagebox.showwarning("No Data", "There is no data to export. Please load a CSV first.")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx"), ("All Files", "*.*")],
            title="Save Forensic Report As"
        )
        
        if not file_path:
            return 

        try:
            doc = Document()
            
            # --- NEW: Set document to Landscape mode so the wide table fits ---
            section = doc.sections[0]
            new_width, new_height = section.page_height, section.page_width
            section.orientation = WD_ORIENT.LANDSCAPE
            section.page_width = new_width
            section.page_height = new_height

            doc.add_heading('Official CDR Forensic Analysis Report', 0)
            
            search_target = self.search_var.get().strip()
            if search_target == "":
                doc.add_heading('Analysis Target: Global Dataset', level=1)
            else:
                doc.add_heading(f'Analysis Target: {search_target}', level=1)
                
            doc.add_heading('Call Summary', level=2)
            doc.add_paragraph(self.total_calls_var.get())
            doc.add_paragraph(self.avg_duration_var.get())
            
            # Embed Graphs
            if self.current_fig is not None:
                doc.add_heading('Behavioral Visualizations', level=2)
                img_stream = io.BytesIO()
                # Use a larger internal padding to ensure it fits perfectly in word
                self.current_fig.savefig(img_stream, format='png', bbox_inches='tight', pad_inches=0.2)
                img_stream.seek(0)
                
                # Made the image slightly larger in the doc to fit the landscape page
                doc.add_picture(img_stream, width=Inches(7.5))
            
            # Embed Location Data
            doc.add_heading('Cell Tower Geolocation Data', level=2)
            if self.last_location_data:
                p = doc.add_paragraph()
                p.add_run("The following location data was successfully retrieved during this session:\n").bold = True
                for line in self.last_location_data:
                    doc.add_paragraph(line)
            else:
                doc.add_paragraph("No location queries were successfully resolved during this session.")
                
            # --- NEW: Add Tabular Data of the search results ---
            doc.add_heading('Filtered Call Records', level=2)
            
            # Limit to 500 rows to prevent Word from crashing/taking 10 minutes to save
            max_export_rows = 500
            export_df = self.filtered_df.head(max_export_rows)
            
            if len(self.filtered_df) > max_export_rows:
                p = doc.add_paragraph()
                p.add_run(f"Note: To maintain document stability, only the first {max_export_rows} of {len(self.filtered_df)} records are displayed below.").italic = True

            # Create the native Word table
            table = doc.add_table(rows=1, cols=len(export_df.columns))
            table.style = 'Table Grid'
            
            # Add Headers
            hdr_cells = table.rows[0].cells
            for i, column_name in enumerate(export_df.columns):
                hdr_cells[i].text = str(column_name)
                # Make header text bold
                for paragraph in hdr_cells[i].paragraphs:
                    for run in paragraph.runs:
                        run.bold = True
                
            # Add Data Rows
            for index, row in export_df.iterrows():
                row_cells = table.add_row().cells
                for i, val in enumerate(row):
                    # Replace NaN or missing values with empty strings
                    safe_val = "" if pd.isna(val) else str(val)
                    row_cells[i].text = safe_val

            doc.save(file_path)
            messagebox.showinfo("Export Successful", f"Your report has been saved to:\n\n{file_path}")
            
        except Exception as e:
            messagebox.showerror("Export Failed", f"An error occurred while generating the report:\n{e}")

if __name__ == "__main__":
    root = tk.Tk()
    style = ttk.Style()
    if "clam" in style.theme_names():
        style.theme_use("clam")
        
    app = AdvancedCDRAnalyzer(root)
    root.mainloop()