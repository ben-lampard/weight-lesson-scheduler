import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import os
import smtplib
import openpyxl
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from datetime import datetime
import re
import threading

# --- CONFIGURATION ---
MASTER_FILE = 'master-info.xlsx'
ROSTER_FILE = 'pupil-info.xlsx'
STAFF_EMAIL_FILE = 'staff-emails.xlsx' 
CATEGORY_FILE = 'category_list.txt'

# UI SETTINGS

# Only display the pupil name and the three key operational columns in the main table
DISPLAY_HEADERS = ['full-name', 'Groups', 'coach', 'Year Group']
ROSTER_HEADERS = ['upn', 'full-name', 'Year Group', 'Category', 'Groups', 'Email', 'coach-email']

# --- EMAIL SERVER SETTINGS ---
SENDERS_FILE = 'senders_list.txt' 
SMTP_SERVER = "smtp.office365.com" 
SMTP_PORT = 587

class MusicRosterManager:
    def __init__(self, root):
            self.root = root
            self.root.title("School Music Roster & Event Manager")
            self.root.geometry("1300x780")
            
            # Intercept the window close button (X) to check for unsaved changes
            self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
            self.unsaved_changes = False

            self.master_data = []        
            self.staff_master_list = []  
            self.roster_data = {}             
            self.central_categories = []
            self.search_results = []
            self.staff_search_results = []
            self.current_sort_col = None
            self.current_sort_reverse = False
            
            # --- TOP TOOLBAR (Filters, Saving & Management) ---
            top_frame = tk.Frame(self.root)
            top_frame.pack(pady=10, fill='x', padx=10)
            
            tk.Label(top_frame, text="Filter View:", font=('Arial', 10, 'bold')).pack(side='left')
            
            # Dropdown to filter the main roster view
            self.filter_var = tk.StringVar(value="All")
            self.filter_menu = ttk.Combobox(top_frame, textvariable=self.filter_var, state="readonly")
            self.filter_menu.pack(side='left', padx=5)
            self.filter_menu.bind("<<ComboboxSelected>>", self.refresh_table)
            tk.Label(top_frame, text="Search Name:", font=('Arial', 10, 'bold')).pack(side='left', padx=(20, 5))
            self.search_var = tk.StringVar()
            self.search_entry = tk.Entry(top_frame, textvariable=self.search_var, width=20)
            self.search_entry.pack(side='left', padx=5)
            self.search_entry.bind("<KeyRelease>", self.refresh_table)

            # Primary Action - Save
            tk.Button(top_frame, text="SAVE ROSTER", command=self.save_roster_data, bg="#1976d2", fg="white", font=('Arial', 9, 'bold')).pack(side='left', padx=10)

            # Management Dropdown (Styled as a standard bold button)
            manage_btn = tk.Menubutton(top_frame, text="MANAGE \u25BC", bg="#d1c4e9", font=('Arial', 9, 'bold'), relief=tk.RAISED)
            manage_btn.pack(side='left', padx=10)
            
            # Add the dropdown options to the manage button
            manage_menu = tk.Menu(manage_btn, tearoff=0)
            manage_menu.add_command(label="Category Manager", command=self.open_category_manager)
            manage_menu.add_command(label="Group Manager", command=self.open_group_manager)
            manage_menu.add_separator() 
            manage_menu.add_command(label="Sync Master Database", command=self.update_pupil_information)
            
            # Link the menu to the button
            manage_btn.config(menu=manage_menu)

            # --- ACTION BAR (Member Operations & Workflows) ---
            action_frame = tk.Frame(self.root)
            action_frame.pack(fill='x', padx=10, pady=5)
            
            # Group 1: Member Operations (Standard UI styling)
            member_lf = tk.LabelFrame(action_frame, text="Member Operations", font=('Arial', 9, 'bold'))
            member_lf.pack(side='left', fill='y', padx=5)
            
            tk.Button(member_lf, text="Add Pupil", command=self.open_search_window, bg="#c8e6c9").pack(side='left', padx=5, pady=5)
            tk.Button(member_lf, text="Add Staff", command=self.open_staff_search_window, bg="#c8e6c9").pack(side='left', padx=5, pady=5)
            tk.Button(member_lf, text="Edit Selected", command=self.edit_selected_pupil, bg="#fff9c4").pack(side='left', padx=5, pady=5)
            tk.Button(member_lf, text="See Full Details", command=self.show_full_details, bg="#fff9c4").pack(side='left', padx=5, pady=5)
            tk.Button(member_lf, text="Delete Selected", command=self.delete_selected_pupils, bg="#ffcdd2").pack(side='left', padx=5, pady=5)

            # Group 2: Events & Communications (Bold UI styling)
            workflow_lf = tk.LabelFrame(action_frame, text="Events & Communications", font=('Arial', 9, 'bold'))
            workflow_lf.pack(side='right', fill='y', padx=5)
            
            tk.Button(workflow_lf, text="CREATE EVENT", command=self.start_event_wizard, bg="#ffcc80", font=('Arial', 9, 'bold')).pack(side='left', padx=5, pady=5)
            tk.Button(workflow_lf, text="LOAD PAST EVENT", command=self.load_past_event, bg="#ffcc80", font=('Arial', 9, 'bold')).pack(side='left', padx=5, pady=5)
            tk.Button(workflow_lf, text="SEND EMAILS", command=self.start_email_wizard, bg="#1976d2", fg="white", font=('Arial', 9, 'bold')).pack(side='left', padx=10, pady=5)

            # --- MAIN DATA VIEW ---
            tree_container = tk.Frame(self.root)
            tree_container.pack(expand=True, fill='both', padx=10, pady=5)

            # Treeview to display the spreadsheet data
            self.tree = ttk.Treeview(tree_container, columns=DISPLAY_HEADERS, show='headings', selectmode='extended')
            tree_scroll = ttk.Scrollbar(tree_container, orient="vertical", command=self.tree.yview)
            self.tree.configure(yscrollcommand=tree_scroll.set)
            
            # Link sorting logic to column headers and set wider column widths
            col_widths = {'full-name': 260, 'Groups': 240, 'coach': 200, 'Year Group': 120}
            for col in DISPLAY_HEADERS:
                self.tree.heading(col, text=col, command=lambda _col=col: self.treeview_sort_column(_col, False))
                self.tree.column(col, width=col_widths.get(col, 200), anchor='w')
                
            self.tree.pack(side='left', expand=True, fill='both')
            tree_scroll.pack(side='right', fill='y')

            # Allow double-clicking a row to edit details
            self.tree.bind("<Double-1>", lambda event: self.edit_selected_pupil())

            # --- STATUS BAR ---
            self.status_var = tk.StringVar()
            self.status_bar = tk.Label(self.root, textvariable=self.status_var, bd=1, relief=tk.SUNKEN, anchor='w', padx=10, font=('Arial', 9, 'italic'), bg="#f0f0f0")
            self.status_bar.pack(side='bottom', fill='x')

            # Load initial data on startup
            self.set_status("Initializing system components...")
            self.load_master_data()
            self.load_staff_email_data() 
            self.load_categories_list()
            self.load_senders_list()
            self.load_roster_data()
            self.refresh_table()
            self.update_filter_list()
            
            self.set_status(f"System Ready. Active Roster: {len(self.roster_data)} entries loaded.")

    def set_status(self, text):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.status_var.set(f" [{timestamp}]  {text}")
        self.root.update_idletasks()

    def flag_unsaved(self):
        """Helper to mark data as modified and update UI without writing to disk."""
        self.unsaved_changes = True
        self.refresh_table()
        self.update_filter_list()
        self.set_status("Unsaved changes pending. Click 'Save Roster' to commit.")

    def on_closing(self):
        """Triggered when the user clicks the application 'X' button."""
        if self.unsaved_changes:
            response = messagebox.askyesnocancel("Unsaved Changes", "You have unsaved changes in the roster.\nDo you want to save before exiting?")
            if response is True:  # Yes
                self.save_roster_data()
                self.root.destroy()
            elif response is False:  # No
                self.root.destroy()
            # If None (Cancel), do nothing and return to the app
        else:
            self.root.destroy()

    def treeview_sort_column(self, col, reverse):
        l = [(self.tree.set(k, col), k) for k in self.tree.get_children('')]
        def natural_sort_key(item):
            text = item[0]
            return [int(c) if c.isdigit() else c.lower() for c in re.split('([0-9]+)', text)]
        l.sort(key=natural_sort_key, reverse=reverse)
        for index, (val, k) in enumerate(l):
            self.tree.move(k, '', index)
            
        # Track the newly active sort column and direction
        self.current_sort_col = col
        self.current_sort_reverse = reverse

    def get_all_groups(self):
        unique = set()
        for d in self.roster_data.values():
            for g in d.get('Groups','').split(','):
                if g.strip(): unique.add(g.strip())
        return sorted(list(unique))

    # --- STAFF SEARCH SYSTEM ---
    def open_staff_search_window(self):
        sw = tk.Toplevel(self.root); sw.title("Add Staff Member"); sw.geometry("450x500"); sw.grab_set()
        tk.Label(sw, text="Search Staff Name:", font=('Arial', 10, 'bold')).pack(pady=5)
        ent = tk.Entry(sw, width=40); ent.pack(pady=5); ent.focus_set()
        lb = tk.Listbox(sw, width=60, height=15); lb.pack(pady=10, padx=10, fill='both', expand=True)

        def do_staff_search(event=None):
            q = ent.get().lower().strip(); lb.delete(0, 'end'); self.staff_search_results = []
            if not q: return
            for row in self.staff_master_list:
                name = row.get('full-name', '').strip()
                staff_key = f"STAFF_{name}"
                if staff_key in self.roster_data: continue
                if q in name.lower():
                    self.staff_search_results.append(row); lb.insert('end', f"{name} (Staff)")
        ent.bind("<KeyRelease>", do_staff_search)
        
        def confirm():
            sel = lb.curselection()
            if not sel: return
            s = self.staff_search_results[sel[0]]; name = s.get('full-name', '').strip()
            staff_key = f"STAFF_{name}"
            self.roster_data[staff_key] = {
                'upn': 'STAFF', 'full-name': name, 'Year Group': 'Staff',
                'Category': 'Staff', 'Groups': 'Staff', 'Email': s.get('Work Email', '').strip(), 'coach-email': 'N/A'
            }
            self.flag_unsaved(); sw.destroy()
        tk.Button(sw, text="Add Selected Staff", command=confirm, bg="lightblue").pack(pady=10)

    # --- DATA HANDLING ---
    def load_staff_email_data(self):
        self.staff_master_list = []
        self.staff_emails = {}
        if not os.path.exists(STAFF_EMAIL_FILE): return
        try:
            wb = openpyxl.load_workbook(STAFF_EMAIL_FILE, data_only=True)
            rows = list(wb.active.iter_rows(values_only=True))
            if not rows: return
            
            headers = [str(h).strip() if h is not None else "" for h in rows[0]]
            for row in rows[1:]:
                if not any(row): continue
                row_dict = {h: (str(row[i]).strip() if i < len(row) and row[i] is not None else "") for i, h in enumerate(headers)}
                
                if row_dict.get('full-name'):
                    self.staff_master_list.append(row_dict)

        except Exception as e:
            messagebox.showwarning("Staff Data Warning", f"Could not read {STAFF_EMAIL_FILE}.\nError: {e}")
    def load_master_data(self):
        if not os.path.exists(MASTER_FILE): return
        try:
            wb = openpyxl.load_workbook(MASTER_FILE, data_only=True)
            rows = list(wb.active.iter_rows(values_only=True))
            if not rows: return
            
            headers = [str(h).strip() if h is not None else "" for h in rows[0]]
            self.master_data = []
            for row in rows[1:]:
                if not any(row): continue
                row_dict = {h: (str(row[i]).strip() if i < len(row) and row[i] is not None else "") for i, h in enumerate(headers)}
                self.master_data.append(row_dict)
        except Exception as e:
            messagebox.showerror("Data Load Error", f"Could not read {MASTER_FILE}:\n{e}")

    def load_roster_data(self):
        if not os.path.exists(ROSTER_FILE): return
        try:
            wb = openpyxl.load_workbook(ROSTER_FILE, data_only=True)
            rows = list(wb.active.iter_rows(values_only=True))
            if not rows: return
            
            headers = [str(h).strip() if h is not None else "" for h in rows[0]]
            for row in rows[1:]:
                if not any(row): continue
                row_dict = {h: (str(row[i]).strip() if i < len(row) and row[i] is not None else "") for i, h in enumerate(headers)}
                
                upn = row_dict.get('upn', row_dict.get('UPN', '')).strip()
                name = row_dict.get('full-name', row_dict.get('pupil-name', '')).strip()
                
                if not upn and not name:
                    continue
                
                if upn.upper() == "STAFF":
                    key = f"STAFF_{name}"
                elif upn:
                    key = upn
                else:
                    key = name

                # Match against master data to backfill missing emails and details
                if upn != "STAFF" and self.master_data:
                    master_row = next((r for r in self.master_data if str(r.get('upn', '')).strip() == upn), None)
                    if master_row:
                        # Backfill coach-email if blank or 'N/A'
                        if not row_dict.get('coach-email') or row_dict.get('coach-email') == 'N/A':
                            row_dict['coach-email'] = master_row.get('coach-email', 'N/A')
                        
                        # Backfill pupil-email and Email if blank or 'N/A'
                        m_pupil_email = master_row.get('pupil-email') or master_row.get('Email', 'N/A')
                        if not row_dict.get('pupil-email') or row_dict.get('pupil-email') == 'N/A':
                            row_dict['pupil-email'] = m_pupil_email
                        if not row_dict.get('Email') or row_dict.get('Email') == 'N/A':
                            row_dict['Email'] = m_pupil_email

                        # Populate any other display columns present in master
                        for col in DISPLAY_HEADERS:
                            if col not in row_dict and col in master_row:
                                row_dict[col] = master_row[col]

                self.roster_data[key] = row_dict
        except Exception as e: 
            print(f"Warning: Could not load {ROSTER_FILE} properly. Error: {e}")
            
    def update_pupil_information(self):
        self.load_master_data()
        if not self.master_data:
            messagebox.showerror("Error", "Master data is empty or missing. Aborting update.")
            return

        valid_upns = {str(row.get('upn', '')).strip() for row in self.master_data}
        keys_to_remove = []

        for key, pupil in list(self.roster_data.items()):
            upn = str(pupil.get('upn', '')).strip()
            name = pupil.get('full-name', '').strip()
            if upn == "STAFF": continue
                
            if upn not in valid_upns:
                confirm_delete = messagebox.askyesno("Pupil Not Found", f"'{name}' was not found in the updated database.\n\nDELETE them from the music roster?")
                if confirm_delete: keys_to_remove.append(key)

        if keys_to_remove:
            for k in keys_to_remove: self.roster_data.pop(k, None)
            self.flag_unsaved()
            messagebox.showinfo("Sync Complete", f"Successfully removed {len(keys_to_remove)} pupil(s).")
        else:
            messagebox.showinfo("Sync Complete", "All roster pupils verified against the database.")

    def save_roster_data(self):
        wb = openpyxl.Workbook()
        sheet = wb.active
        
    # Dynamically gather all unique headers from stored pupil records
        all_headers = []
        for row_dict in self.roster_data.values():
            for key in row_dict.keys():
                if key not in all_headers:
                    all_headers.append(key)
        
        # Guarantee key roster columns are present in the output
        for h in ROSTER_HEADERS:
            if h not in all_headers:
                all_headers.append(h)

        # Fallback if the roster is completely empty
        if not all_headers:
            all_headers = ROSTER_HEADERS
            
        # Write the header row
        sheet.append(all_headers)
        
        # Write pupil data matching the dynamic headers
        for key in self.roster_data:
            row_dict = self.roster_data[key]
            sheet.append([row_dict.get(h, "") for h in all_headers])
            
        wb.save(ROSTER_FILE)
        
        self.unsaved_changes = False
        self.refresh_table()
        self.update_filter_list()
        self.set_status(f"Changes saved successfully to disk. Roster count: {len(self.roster_data)}")
        
    def load_categories_list(self):
        if os.path.exists(CATEGORY_FILE):
            with open(CATEGORY_FILE, 'r') as f: self.central_categories = sorted([line.strip() for line in f if line.strip()])
        else:
            self.central_categories = ["Band", "Choir", "Orchestra", "Drama"]
            self.save_categories_list()

    def save_categories_list(self):
        with open(CATEGORY_FILE, 'w') as f:
            for s in sorted(self.central_categories): f.write(f"{s}\n")
        if hasattr(self, 'filter_menu'): self.update_filter_list()

    def load_senders_list(self):
        self.senders_list = []
        if os.path.exists(SENDERS_FILE):
            with open(SENDERS_FILE, 'r') as f:
                self.senders_list = sorted([line.strip() for line in f if line.strip()])
        else:
            self.senders_list = ["admin@school.org.uk"]
            self.save_senders_list()

    def save_senders_list(self):
        with open(SENDERS_FILE, 'w') as f:
            for email in sorted(self.senders_list): f.write(f"{email}\n")

    def refresh_table(self, event=None):
        for item in self.tree.get_children(): self.tree.delete(item)
        sel = self.filter_var.get().lower()
        search_query = getattr(self, 'search_var', tk.StringVar()).get().lower().strip()
        visible_count = 0 
        for key, d in self.roster_data.items():
            # Skip entries with no key to avoid Tkinter reserved ID collision
            if not key:
                continue
                
            name_match = search_query in d.get('full-name', '').lower()
            
            if (sel == "all" or sel in d.get('Category','').lower() or sel in d.get('Groups','').lower()) and name_match:
                # Check alternative casing (e.g., 'Year Group' vs 'year-group') so data is never blank
                row_vals = []
                for col in DISPLAY_HEADERS:
                    val = d.get(col) or d.get(col.lower()) or d.get(col.replace(' ', '-').lower()) or d.get(col.replace('-', ' ').title()) or ''
                    row_vals.append(val)
                self.tree.insert('', 'end', values=row_vals, iid=key)
                visible_count += 1
        if hasattr(self, 'current_sort_col') and self.current_sort_col:
            self.treeview_sort_column(self.current_sort_col, self.current_sort_reverse)
        
        # Preserve status warning if changes are unsaved
        if not self.unsaved_changes:
            self.set_status(f"Filter view set to '{self.filter_var.get()}'. Showing {visible_count} of {len(self.roster_data)} entries.")

    def update_filter_list(self):
        self.filter_menu['values'] = ["All"] + self.central_categories + self.get_all_groups()

    # --- PUPIL SEARCH ---
    def open_search_window(self):
        sw = tk.Toplevel(self.root); sw.title("Add Pupil"); sw.geometry("450x500"); sw.grab_set()
        ent = tk.Entry(sw, width=40); ent.pack(pady=10); ent.focus_set()
        lb = tk.Listbox(sw, width=60, height=15); lb.pack(pady=5, padx=10, fill='both', expand=True)

        def do_search(event=None):
            q = ent.get().lower().strip()
            lb.delete(0, 'end')
            self.search_results = []
            
            if len(q) < 2: 
                return
                
            print(f"--- Search triggered for '{q}' ---")
            print(f"Total master records loaded: {len(self.master_data)}")
            
            for row in self.master_data:
                upn = str(row.get('upn', '')).strip()
                
                # Skip if already in roster
                if upn in self.roster_data: 
                    continue
                
                # Safely extract name, falling back to 'Name' if 'full-name' is missing
                name = str(row.get('full-name', row.get('Name', 'Unknown'))).strip()
                
                if q in name.lower():
                    self.search_results.append(row)
                    y_group = str(row.get('year-group', row.get ('Year Group', '??'))).strip()
                    lb.insert('end', f"{name} (Year {y_group})")
            
            print(f"Matches found: {len(self.search_results)}")

        ent.bind("<KeyRelease>", do_search)
        
        def confirm():
                sel = lb.curselection()
                if not sel: return
                p = self.search_results[sel[0]]
                upn = p.get('upn', '').strip()
                name = p.get('full-name', '').strip()

                # Pull emails directly from master-info row
                p_email = p.get('pupil-email') or p.get('Email', 'N/A')
                c_email = p.get('coach-email', 'N/A')

                init = {
                    'upn': upn,
                    'Category': '',
                    'Groups': '',
                    'Email': p_email,          # Used by email wizard and roster export
                    'pupil-email': p_email,    # Used by the main GUI table display
                    'coach-email': c_email     # Used by both GUI and roster export
                }
                det = self.ask_pupil_details(name, init)
                if det: 
                    # Sync year group under both casing styles for table and export views
                    y_val = p.get('year-group', p.get('Year Group', ''))
                    p['year-group'] = y_val
                    p['Year Group'] = y_val
                    
                    # Combine all master fields with user inputs and store
                    self.roster_data[upn] = {**p, **det}
                    self.flag_unsaved()
                    sw.destroy()
                    
        tk.Button(sw, text="Select & Assign", command=confirm, bg="lightblue").pack(pady=10)

    def start_event_wizard(self, idet=None, ipup=None):
        fw = tk.Toplevel(self.root); fw.title("Event Details"); fw.geometry("350x350"); fw.grab_set()
        ents = {}
        for lbl_t, key in [("Event Name:", 'title'), ("Date:", 'date'), ("Venue:", 'venue'), ("Staff Lead:", 'staff')]:
            tk.Label(fw, text=lbl_t).pack(); e = tk.Entry(fw, width=40); e.pack()
            if idet: e.insert(0, idet.get(key, ""))
            elif key == 'date': e.insert(0, datetime.now().strftime('%d/%m/%Y'))
            ents[key] = e
        def go():
            d = {k: v.get() for k, v in ents.items()}
            if d['title']: fw.destroy(); self.open_event_selection_window(d, ipup)
        tk.Button(fw, text="Next >> Select Team", command=go, bg="lightblue").pack(pady=20)

    def open_event_selection_window(self, edet, ipup=None):
        ew = tk.Toplevel(self.root); ew.title(f"Select Roster for {edet['title']}"); ew.geometry("950x650"); ew.grab_set()
        sel_t = ipup if ipup else {}
        
        mf = tk.Frame(ew); mf.pack(expand=True, fill='both', padx=10, pady=10)
        lf, mid, rf = tk.LabelFrame(mf, text="Available"), tk.Frame(mf), tk.LabelFrame(mf, text="Selected")
        lf.pack(side='left', expand=True, fill='both'); mid.pack(side='left', padx=10); rf.pack(side='left', expand=True, fill='both')
        
        tk.Label(lf, text="Filter:").pack(side='top')
        wf = tk.StringVar(value="All")
        filt = ttk.Combobox(lf, textvariable=wf, values=self.filter_menu['values'], state="readonly")
        filt.pack(pady=5)
        
        at, st = ttk.Treeview(lf, columns=('N','Y'), show='headings'), ttk.Treeview(rf, columns=('N','Y'), show='headings')
        for t in [at, st]:
            for c in [('N','Name'),('Y','Year')]: t.heading(c[0], text=c[1]); t.column(c[0], width=150)
            t.pack(expand=True, fill='both')

        def ref():
            for t in [at, st]: [t.delete(i) for i in t.get_children()]
            f = wf.get().lower()
            for k, d in self.roster_data.items():
                if k in sel_t:
                    st.insert('', 'end', values=(d['full-name'], d['Year Group']), iid=k)
                elif f=="all" or f in d.get('Category','').lower() or f in d.get('Groups','').lower():
                    at.insert('', 'end', values=(d['full-name'], d['Year Group']), iid=k)
        
        filt.bind("<<ComboboxSelected>>", lambda e: ref())
        tk.Button(mid, text="Add >>", width=12, command=lambda:[sel_t.update({i: self.roster_data[i] for i in at.selection()}), ref()]).pack(pady=5)
        tk.Button(mid, text="<< Remove", width=12, command=lambda:[[sel_t.pop(i, None) for i in st.selection()], ref()]).pack(pady=5)
        ref()


        def gen():
            if not sel_t: return
            final_rows = []
            all_possible_headers = []
            if self.master_data:
                all_possible_headers = list(self.master_data[0].keys())
            for h in ROSTER_HEADERS:
                if h not in all_possible_headers: all_possible_headers.append(h)

            for key, roster_item in sel_t.items():
                upn_code = "STAFF" if key.startswith("STAFF_") else key
                if upn_code == "STAFF":
                    final_rows.append(roster_item)
                else:
                    master_row = next((r.copy() for r in self.master_data if str(r.get('upn','')).strip() == upn_code), None)
                    if master_row:
                        master_row.update(roster_item) 
                        final_rows.append(master_row)
                    else:
                        final_rows.append(roster_item) 

            fn = f"Event_{edet['title'].replace(' ','_')}_{datetime.now().strftime('%H%M')}.xlsx"
            try:
                wb = openpyxl.Workbook()
                sheet = wb.active
                sheet.append(["EVENT:", edet['title']])
                sheet.append(["DATE:", edet['date']])
                sheet.append(["VENUE:", edet['venue']])
                sheet.append(["STAFF:", edet['staff']])
                sheet.append([]) # Blank spacer row
                
                if final_rows:
                    sheet.append(all_possible_headers)
                    for r_dict in final_rows:
                        sheet.append([r_dict.get(h, "") for h in all_possible_headers])
                        
                wb.save(fn)
                messagebox.showinfo("Success", f"Saved event with full details: {fn}")
                ew.destroy()
            except Exception as e:
                messagebox.showerror("Error", f"Could not save file: {e}")
        tk.Button(ew, text="EXPORT", command=gen, bg="orange", font=('Arial', 10, 'bold')).pack(pady=10)


    def load_past_event(self):
        fp = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if not fp: return
        try:
            wb = openpyxl.load_workbook(fp, data_only=True)
            rows = list(wb.active.iter_rows(values_only=True))
            
            det = {'title': '', 'date': '', 'venue': '', 'staff': ''}
            for r in rows[:4]: # First 4 rows handle metadata
                if len(r) >= 2 and r[0]:
                    lbl, val = str(r[0]).strip().upper(), str(r[1]).strip() if r[1] is not None else ""
                    if "EVENT" in lbl or "FIXTURE" in lbl: det['title'] = val
                    elif "DATE" in lbl: det['date'] = val
                    elif "VENUE" in lbl: det['venue'] = val
                    elif "STAFF" in lbl: det['staff'] = val
                    
            ipup = {}
            if len(rows) > 5: # Row 6 contains headers
                headers = [str(h).strip() if h is not None else "" for h in rows[5]]
                for row in rows[6:]:
                    if not any(row): continue
                    row_dict = {h: (str(row[i]).strip() if i < len(row) and row[i] is not None else "") for i, h in enumerate(headers)}
                    upn = row_dict.get('upn', '')
                    name = row_dict.get('full-name', '')
                    k = f"{upn}_{name}"
                    
                    if k in self.roster_data: ipup[k] = self.roster_data[k]
                    else:
                        for rk, rd in self.roster_data.items():
                            if rd.get('upn') == upn:
                                ipup[rk] = rd; break
                                
            self.start_event_wizard(det, ipup)
        except Exception as e: 
            messagebox.showerror("Error", f"Could not load past event file.\n\nDetails: {e}")
    def start_email_wizard(self):
        ew = tk.Toplevel(self.root); ew.title("Bulk Emailer"); ew.geometry("950x600"); ew.grab_set()
        recs = {}
        mf = tk.Frame(ew); mf.pack(expand=True, fill='both', padx=10, pady=10)
        lf, mid, rf = tk.LabelFrame(mf, text="Available"), tk.Frame(mf), tk.LabelFrame(mf, text="Recipients")
        lf.pack(side='left', expand=True, fill='both'); mid.pack(side='left', padx=10); rf.pack(side='left', expand=True, fill='both')
        
        wf = tk.StringVar(value="All")
        email_filter = ttk.Combobox(lf, textvariable=wf, values=self.filter_menu['values'], state="readonly")
        email_filter.pack(pady=5)
        
        at, st = ttk.Treeview(lf, columns=('N','E'), show='headings'), ttk.Treeview(rf, columns=('N','E'), show='headings')
        for t in [at, st]:
            for c in [('N','Name'),('E','Email')]: t.heading(c[0], text=c[1]); t.column(c[0], width=150)
            t.pack(expand=True, fill='both')
            
        def ref():
            for t in [at, st]: [t.delete(i) for i in t.get_children()]
            f = wf.get().lower()
            for k, d in self.roster_data.items():
                if k in recs: st.insert('', 'end', values=(d['full-name'], d.get('Email','N/A')), iid=k)
                elif f=="all" or f in d.get('Category','').lower() or f in d.get('Groups','').lower(): at.insert('', 'end', values=(d['full-name'], d.get('Email','N/A')), iid=k)

        email_filter.bind("<<ComboboxSelected>>", lambda e: ref())

        tk.Button(mid, text="Add >>", command=lambda:[recs.update({i: self.roster_data[i] for i in at.selection()}), ref()]).pack(pady=5)
        tk.Button(mid, text="<< Remove", command=lambda:[[recs.pop(i, None) for i in st.selection()], ref()]).pack(pady=5)
        ref(); tk.Button(ew, text="COMPOSE MESSAGE >>", command=lambda:[ew.destroy(), self.open_email_composer(recs)] if recs else None).pack(pady=10)

    def open_email_composer(self, recipients):
        comp = tk.Toplevel(self.root); comp.title("Compose Message"); comp.geometry("600x620"); comp.grab_set()

        sender_frame = tk.Frame(comp); sender_frame.pack(anchor='w', padx=20, pady=10)
        tk.Label(sender_frame, text="From (Sender):").pack(side='left')
        
        sender_var = tk.StringVar(value=self.senders_list[0] if self.senders_list else "")
        sender_menu = ttk.Combobox(sender_frame, textvariable=sender_var, values=self.senders_list, state="readonly", width=35)
        sender_menu.pack(side='left', padx=5)
        
        def add_sender():
            new_email = simpledialog.askstring("Add Sender", "Enter new email address:", parent=comp)
            if new_email and new_email.strip() not in self.senders_list:
                self.senders_list.append(new_email.strip()); self.save_senders_list()
                sender_menu['values'] = self.senders_list; sender_var.set(new_email.strip())         
                
        tk.Button(sender_frame, text="Add New Sender", command=add_sender, bg="#e0e0e0").pack(side='left', padx=5)

        tk.Label(comp, text="Subject:").pack(anchor='w', padx=20)
        sub_e = tk.Entry(comp, width=70); sub_e.pack(padx=20, pady=5)
        
        tk.Label(comp, text="Message:").pack(anchor='w', padx=20)
        body_t = tk.Text(comp, width=70, height=15); body_t.pack(padx=20, pady=5)
        
        cc_v = tk.BooleanVar(value=False); tk.Checkbutton(comp, text="CC Staff Lead", variable=cc_v).pack()
        
        def send():
            selected_sender = sender_var.get()
            if not selected_sender: messagebox.showerror("Error", "Please select or add a sender email.", parent=comp); return
                
            pw = simpledialog.askstring("Login", f"Password for {selected_sender}:", show='*', parent=comp)
            if not pw: return
            
            sub, body, cc_coach = sub_e.get(), body_t.get("1.0", "end-1c"), cc_v.get()
            auth_btn.config(state='disabled', text="Connecting & Sending...")

            def email_worker():
                sc, fc = 0, 0
                try:
                    # Connect to server
                    server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=15)
                    server.starttls()
                    server.login(selected_sender, pw) 
                    
                    for k, p in recipients.items():
                        # Safely clean the email string to catch #N/A, None, or blank spaces
                        to_e = str(p.get('Email', '')).strip()
                        if not to_e or to_e.upper() in ["N/A", "#N/A", "NONE"]: 
                            fc += 1
                            continue
                            
                        # An inner try/except ensures one broken email doesn't crash the whole batch
                        try:
                            msg = MIMEMultipart()
                            msg['From'] = selected_sender
                            msg['To'] = to_e
                            msg['Subject'] = sub
                            dest = [to_e]
                            
                            # Clean and verify CC email 
                            coach_e = str(p.get('coach-email', '')).strip()
                            if cc_coach and coach_e and coach_e.upper() not in ["N/A", "#N/A", "NONE"]: 
                                msg['Cc'] = coach_e
                                dest.append(coach_e)
                                
                            fn = p['full-name'].split(',')[1].strip() if ',' in p['full-name'] else p['full-name']
                            msg.attach(MIMEText(f"Hi {fn},\n\n{body}", 'plain'))
                            
                            # Attempt to send to this specific pupil
                            server.sendmail(selected_sender, dest, msg.as_string())
                            sc += 1
                        except Exception as loop_err:
                            # If this specific pupil fails, tally the failure and keep iterating
                            print(f"Failed to send to {to_e}: {loop_err}")
                            fc += 1

                    # Cleanly close the server connection after the loop finishes
                    server.quit()
                    self.root.after(0, lambda: send_success_ui(sc, fc))
                    
                except smtplib.SMTPAuthenticationError: 
                    self.root.after(0, lambda: send_error_ui("Authentication Failed.\nPlease check your password and email address."))
                except Exception as e: 
                    self.root.after(0, lambda: send_error_ui(f"Network or Server Error:\n{e}"))

            def send_success_ui(success_count, fail_count): messagebox.showinfo("Done", f"Sent: {success_count}, Failed: {fail_count}", parent=comp); comp.destroy()
            def send_error_ui(error_message): messagebox.showerror("Email Error", error_message, parent=comp); auth_btn.config(state='normal', text="AUTHENTICATE & SEND")

            threading.Thread(target=email_worker, daemon=True).start()
                
        auth_btn = tk.Button(comp, text="AUTHENTICATE & SEND", command=send, bg="#4caf50", fg="white"); auth_btn.pack(pady=20)

    # --- CATEGORY MANAGER ---
    def open_category_manager(self):
        cm_win = tk.Toplevel(self.root); cm_win.title("Category Manager"); cm_win.geometry("500x500"); cm_win.grab_set()

        lb_f = tk.Frame(cm_win); lb_f.pack(expand=True, fill='both', padx=20, pady=10)
        lb = tk.Listbox(lb_f, font=('Arial', 10)); lb.pack(side='left', expand=True, fill='both')
        sb = ttk.Scrollbar(lb_f, command=lb.yview); sb.pack(side='right', fill='y'); lb.config(yscrollcommand=sb.set)

        def ref_cm():
            lb.delete(0, 'end')
            for c in self.central_categories: lb.insert('end', c)

        def edit_category_members():
            if not lb.curselection(): return
            cat_name = lb.get(lb.curselection()[0])
            current_members = {k: v for k, v in self.roster_data.items() if cat_name in [c.strip() for c in v.get('Category','').split(',')]}
            cm_win.destroy(); self.start_category_wizard(initial=current_members, existing_name=cat_name)

        def delete_category():
            if not lb.curselection(): return
            cat_to_del = lb.get(lb.curselection()[0])
            if messagebox.askyesno("Confirm Delete", f"Remove category '{cat_to_del}' completely?"):
                self.central_categories.remove(cat_to_del)
                self.save_categories_list()
                for k in self.roster_data:
                    cs = [x.strip() for x in self.roster_data[k].get('Category','').split(',') if x.strip()]
                    if cat_to_del in cs:
                        cs.remove(cat_to_del); self.roster_data[k]['Category'] = ", ".join(cs)
                self.flag_unsaved(); ref_cm()

        btn_f = tk.Frame(cm_win); btn_f.pack(pady=10)
        tk.Button(btn_f, text="Edit Members", command=edit_category_members, width=15, bg="#fff9c4").grid(row=0, column=0, padx=5, pady=2)
        tk.Button(btn_f, text="Delete Category", command=delete_category, width=15, bg="#ffcdd2").grid(row=0, column=1, padx=5, pady=2)
        tk.Button(btn_f, text="New Category", command=lambda:[cm_win.destroy(), self.start_category_wizard()], width=15, bg="#ccffcc").grid(row=1, column=0, columnspan=2, padx=5, pady=2)
        ref_cm()

    def start_category_wizard(self, initial=None, existing_name=None):
        cw = tk.Toplevel(self.root); cw.title("Selection"); cw.geometry("1000x650"); cw.grab_set()
        sel = initial if initial else {}
        
        mf = tk.Frame(cw); mf.pack(expand=True, fill='both', padx=10, pady=10)
        lf, mid, rf = tk.LabelFrame(mf, text="Available"), tk.Frame(mf), tk.LabelFrame(mf, text="In Category")
        lf.pack(side='left', expand=True, fill='both'); mid.pack(side='left', padx=10); rf.pack(side='left', expand=True, fill='both')
        
        fv = tk.StringVar(value="All")
        filt_cb = ttk.Combobox(lf, textvariable=fv, values=self.filter_menu['values'], state="readonly"); filt_cb.pack(pady=5)
        
        at, st = ttk.Treeview(lf, columns=('N','Y'), show='headings'), ttk.Treeview(rf, columns=('N','Y'), show='headings')
        for t in [at, st]:
            for c in [('N','Name'),('Y','Year')]: t.heading(c[0], text=c[1]); t.column(c[0], width=120)
            t.pack(expand=True, fill='both')

        def ref_ui():
            for t in [at, st]:
                for item in t.get_children(): t.delete(item)
            f = fv.get().lower()
            for k, d in self.roster_data.items():
                if k in sel: st.insert('', 'end', values=(d['full-name'], d['Year Group']), iid=k)
                elif f=="all" or f in d.get('Category','').lower() or f in d.get('Groups','').lower(): at.insert('', 'end', values=(d['full-name'], d['Year Group']), iid=k)

        def add_to_sel():
            for i in at.selection(): sel[i] = self.roster_data[i]
            ref_ui()

        def rem_from_sel():
            for i in st.selection(): sel.pop(i, None)
            ref_ui()

        tk.Button(mid, text="Add >>", command=add_to_sel, bg="#ccffcc", width=12).pack(pady=5)
        tk.Button(mid, text="<< Remove", command=rem_from_sel, bg="#ffcccc", width=12).pack(pady=5)
        
        filt_cb.bind("<<ComboboxSelected>>", lambda e: ref_ui()); ref_ui()

        def save():
            name = existing_name if existing_name else simpledialog.askstring("Name", "Category Name:")
            if not name: return
            
            # Save centrally if new
            if name.strip() not in self.central_categories:
                self.central_categories.append(name.strip())
                self.save_categories_list()

            if existing_name:
                for k in self.roster_data:
                    cs = [x.strip() for x in self.roster_data[k].get('Category','').split(',') if x.strip()]
                    if existing_name in cs: cs.remove(existing_name); self.roster_data[k]['Category'] = ", ".join(cs)
            for k in sel:
                cs = [x.strip() for x in self.roster_data[k].get('Category','').split(',') if x.strip()]
                if name.strip() not in cs: cs.append(name.strip()); self.roster_data[k]['Category'] = ", ".join(cs)
            
            self.flag_unsaved(); cw.destroy()

        tk.Button(cw, text="SAVE CHANGES", command=save, bg="#4caf50", fg="white", font=('Arial', 10, 'bold')).pack(pady=10)

    # --- GROUP MANAGER ---
    def open_group_manager(self):
        gm_win = tk.Toplevel(self.root); gm_win.title("Group Manager"); gm_win.geometry("500x500"); gm_win.grab_set()

        lb_f = tk.Frame(gm_win); lb_f.pack(expand=True, fill='both', padx=20, pady=10)
        lb = tk.Listbox(lb_f, font=('Arial', 10)); lb.pack(side='left', expand=True, fill='both')
        sb = ttk.Scrollbar(lb_f, command=lb.yview); sb.pack(side='right', fill='y'); lb.config(yscrollcommand=sb.set)

        def ref_gm():
            lb.delete(0, 'end')
            for g in self.get_all_groups(): lb.insert('end', g)

        def edit_group_members():
            if not lb.curselection(): return
            group_name = lb.get(lb.curselection()[0])
            current_members = {k: v for k, v in self.roster_data.items() if group_name in [g.strip() for g in v.get('Groups','').split(',')]}
            gm_win.destroy(); self.start_group_wizard(initial=current_members, existing_name=group_name)

        def delete_group():
            if not lb.curselection(): return
            group_to_del = lb.get(lb.curselection()[0])
            if messagebox.askyesno("Confirm Delete", f"Remove group '{group_to_del}' from all members?"):
                for k in self.roster_data:
                    gs = [x.strip() for x in self.roster_data[k].get('Groups','').split(',') if x.strip()]
                    if group_to_del in gs:
                        gs.remove(group_to_del); self.roster_data[k]['Groups'] = ", ".join(gs)
                self.flag_unsaved(); ref_gm()

        def duplicate_group():
            if not lb.curselection(): return
            old_name = lb.get(lb.curselection()[0])
            new_name = simpledialog.askstring("Duplicate", f"Create copy of '{old_name}' named:")
            if new_name and new_name.strip():
                for k in self.roster_data:
                    gs = [x.strip() for x in self.roster_data[k].get('Groups','').split(',') if x.strip()]
                    if old_name in gs and new_name not in gs:
                        gs.append(new_name.strip()); self.roster_data[k]['Groups'] = ", ".join(gs)
                self.flag_unsaved(); ref_gm()

        btn_f = tk.Frame(gm_win); btn_f.pack(pady=10)
        tk.Button(btn_f, text="Edit Members", command=edit_group_members, width=15, bg="#fff9c4").grid(row=0, column=0, padx=5, pady=2)
        tk.Button(btn_f, text="Duplicate Group", command=duplicate_group, width=15).grid(row=0, column=1, padx=5, pady=2)
        tk.Button(btn_f, text="Delete Group", command=delete_group, width=15, bg="#ffcdd2").grid(row=1, column=0, padx=5, pady=2)
        tk.Button(btn_f, text="New Group Wizard", command=lambda:[gm_win.destroy(), self.start_group_wizard()], width=15, bg="#ccffcc").grid(row=1, column=1, padx=5, pady=2)
        ref_gm()
        
    def start_group_wizard(self, initial=None, existing_name=None):
        gw = tk.Toplevel(self.root); gw.title("Selection"); gw.geometry("1000x650"); gw.grab_set()
        sel = initial if initial else {}
        
        mf = tk.Frame(gw); mf.pack(expand=True, fill='both', padx=10, pady=10)
        lf, mid, rf = tk.LabelFrame(mf, text="Available"), tk.Frame(mf), tk.LabelFrame(mf, text="In Group")
        lf.pack(side='left', expand=True, fill='both'); mid.pack(side='left', padx=10); rf.pack(side='left', expand=True, fill='both')
        
        fv = tk.StringVar(value="All")
        filt_cb = ttk.Combobox(lf, textvariable=fv, values=self.filter_menu['values'], state="readonly"); filt_cb.pack(pady=5)
        
        at, st = ttk.Treeview(lf, columns=('N','Y'), show='headings'), ttk.Treeview(rf, columns=('N','Y'), show='headings')
        for t in [at, st]:
            for c in [('N','Name'),('Y','Year')]: t.heading(c[0], text=c[1]); t.column(c[0], width=120)
            t.pack(expand=True, fill='both')

        def ref_ui():
            for t in [at, st]:
                for item in t.get_children(): t.delete(item)
            f = fv.get().lower()
            for k, d in self.roster_data.items():
                if k in sel: st.insert('', 'end', values=(d['full-name'], d['Year Group']), iid=k)
                elif f=="all" or f in d.get('Category','').lower() or f in d.get('Groups','').lower(): at.insert('', 'end', values=(d['full-name'], d['Year Group']), iid=k)

        def add_to_sel():
            for i in at.selection(): sel[i] = self.roster_data[i]
            ref_ui()

        def rem_from_sel():
            for i in st.selection(): sel.pop(i, None)
            ref_ui()

        tk.Button(mid, text="Add >>", command=add_to_sel, bg="#ccffcc", width=12).pack(pady=5)
        tk.Button(mid, text="<< Remove", command=rem_from_sel, bg="#ffcccc", width=12).pack(pady=5)
        
        filt_cb.bind("<<ComboboxSelected>>", lambda e: ref_ui()); ref_ui()

        def save():
            name = existing_name if existing_name else simpledialog.askstring("Name", "Group Name:")
            if not name or not sel: return
            if existing_name:
                for k in self.roster_data:
                    gs = [x.strip() for x in self.roster_data[k].get('Groups','').split(',') if x.strip()]
                    if existing_name in gs: gs.remove(existing_name); self.roster_data[k]['Groups'] = ", ".join(gs)
            for k in sel:
                gs = [x.strip() for x in self.roster_data[k].get('Groups','').split(',') if x.strip()]
                if name.strip() not in gs: gs.append(name.strip()); self.roster_data[k]['Groups'] = ", ".join(gs)
            self.flag_unsaved(); gw.destroy()

        tk.Button(gw, text="SAVE CHANGES", command=save, bg="#4caf50", fg="white", font=('Arial', 10, 'bold')).pack(pady=10)
            
    def ask_pupil_details(self, name, cur):
        win = tk.Toplevel(self.root)
        win.title(f"Details for {name}")
        win.geometry("550x600")
        win.grab_set()
        res = {'d': None, 'ok': False}

        def save_action():
            selected_cats = [c for c, v in cat_vars.items() if v.get()]
            selected_grps = [g for g, v in group_vars.items() if v.get()]
            
            new_g = new_g_e.get().strip()
            if new_g and new_g not in selected_grps:
                selected_grps.append(new_g)

            res['d'] = {
                'Category': ", ".join(selected_cats),
                'Groups': ", ".join(selected_grps),
                'Email': cur.get('Email','N/A'),
                'coach-email': cur.get('coach-email', 'N/A')
            }
            res['ok'] = True
            win.destroy()

        save_btn = tk.Button(win, text="SAVE CHANGES", command=save_action, bg="#4caf50", fg="white", font=('Arial', 10, 'bold'), height=2)
        save_btn.pack(side="bottom", fill='x', padx=40, pady=15)

        ef = tk.Frame(win)
        ef.pack(side="bottom", fill="x", padx=20, pady=10)

        tk.Label(ef, text="Add New Group (Optional):").pack()
        new_g_e = tk.Entry(ef, width=45)
        new_g_e.pack(pady=2)

        lists_frame = tk.Frame(win)
        lists_frame.pack(expand=True, fill='both', padx=20, pady=10)

        def create_scrollable_checklist(parent, title, items, current_selection):
            container = tk.Frame(parent)
            container.pack(side="left", expand=True, fill="both", padx=5)
            
            tk.Label(container, text=title, font=('Arial', 10, 'bold')).pack(pady=5)
            
            canvas = tk.Canvas(container)
            scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
            scroll_frame = tk.Frame(canvas)
            
            scroll_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
            canvas.create_window((0, 0), window=scroll_frame, anchor="nw")
            canvas.configure(yscrollcommand=scrollbar.set)
            
            canvas.pack(side="left", fill="both", expand=True)
            scrollbar.pack(side="right", fill="y")
            
            vars_dict = {}
            for item in items:
                var = tk.BooleanVar(value=(item in current_selection))
                tk.Checkbutton(scroll_frame, text=item, variable=var).pack(anchor='w')
                vars_dict[item] = var
                
            return vars_dict

        cur_cats = [x.strip() for x in cur.get('Category', '').split(',') if x.strip()]
        cur_groups = [x.strip() for x in cur.get('Groups', '').split(',') if x.strip()]
        all_groups = self.get_all_groups()

        cat_vars = create_scrollable_checklist(lists_frame, "Categories", self.central_categories, cur_cats)
        group_vars = create_scrollable_checklist(lists_frame, "Groups", all_groups, cur_groups)

        self.root.wait_window(win)
        return res['d'] if res['ok'] else None

    def edit_selected_pupil(self):
        it = self.tree.selection()
        if it:
            key = it[0]
            det = self.ask_pupil_details(self.roster_data[key]['full-name'], self.roster_data[key])
            if det: 
                self.roster_data[key].update(det)
                self.flag_unsaved()

    def delete_selected_pupils(self):
        it = self.tree.selection()
        if it and messagebox.askyesno("Confirm", "Remove Selected?"):
            for i in it: self.roster_data.pop(i, None)
            self.flag_unsaved()

    def show_full_details(self):
        it = self.tree.selection()
        if not it: return
        key = it[0]
        if key.startswith("STAFF_"): upn, name = "STAFF", key.replace("STAFF_", "")
        else: upn, name = key, self.roster_data[key].get('full-name', 'Unknown')
            
        r_i = self.roster_data.get(key, {}); m_i = next((r for r in self.master_data if str(r.get('upn','')).strip()==upn), {})
        win = tk.Toplevel(self.root); win.title(name); win.geometry("500x600")
        txt = tk.Text(win, wrap='word', font=('Consolas', 10), padx=10, pady=10); txt.pack(expand=True, fill='both')
        for k in ROSTER_HEADERS: txt.insert('end', f"{k:15}: {r_i.get(k,'N/A')}\n")
        txt.insert('end', "\n--- MASTER RECORD ---\n"); [txt.insert('end', f"{k:15}: {v}\n") for k,v in m_i.items()]
        txt.config(state='disabled')



if __name__ == "__main__":
    root = tk.Tk()
    app = MusicRosterManager(root)
    root.mainloop()
