import openpyxl  # Replaced csv with openpyxl
from collections import defaultdict
import json
import os
import copy
import shutil
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import filedialog
from tkinter import simpledialog

def show_user_message(message):
    """Displays a popup to the user to communicate errors visually."""
    err_root = tk.Tk()
    err_root.withdraw()
    messagebox.showwarning("Scheduling Notice", message)
    err_root.destroy()

# File configuration
DATA_FOLDER = 'pupil timetables'
PUPIL_INFO_FILE = 'pupil-info.xlsx'  # Updated to .xlsx
WEIGHTS_FILE = 'weights.json'
HISTORY_FILE = 'history.json'
OUTPUT_FILE = 'timetable.xlsx'    # Updated to .xlsx
RULES_FILE = 'saved-rules.json'
GROUP_INSTRUMENTS_FILE = 'group-instruments.json'
CONFIG_FOLDER = 'configs'
TIMETABLES_OUTPUT_FOLDER = 'teacher timetables'
os.makedirs(CONFIG_FOLDER, exist_ok=True)
os.makedirs(TIMETABLES_OUTPUT_FOLDER, exist_ok=True)

DEFAULT_WEIGHTS = {
    'Maths': -2, 'English': -2, 'Science': -2,
    'Biology': -2, 'Chemistry': -2, 'Physics': -2,
    'PE': -5, 'Voc PE': -5
}

DAY_ORDER = {'Mon': 1, 'Tue': 2, 'Wed': 3, 'Thu': 4, 'Fri': 5}

# Ensures output table correctly orders Break and Lunch between periods without type errors
PERIOD_ORDER = {
    1: 1, 2: 2, 'Break': 2.5,
    3: 3, 4: 4, 5: 5, 'Lunch': 5.5,
    6: 6, 7: 7
}

# Maps (Period, Slot Half) to 12-hour clock times; Break and Lunch are single slots
CLOCK_TIMES = {
    (1, 'A'): '08:30', (1, 'B'): '08:55',
    (2, 'A'): '09:15', (2, 'B'): '09:40',
    'Break': '10:00',
    (3, 'A'): '10:30', (3, 'B'): '10:55',
    (4, 'A'): '11:15', (4, 'B'): '11:40',
    (5, 'A'): '12:00', (5, 'B'): '12:25',
    'Lunch': '12:45',
    (6, 'A'): '01:30', (6, 'B'): '01:55',
    (7, 'A'): '02:15', (7, 'B'): '02:40'
}

INDIV_PREFIX = "Individual ("

def is_individual_pool(gid):
    """Returns True if a group ID is a built-in individual lesson pool."""
    s = str(gid).strip()
    return s.startswith(INDIV_PREFIX) and s.endswith(")")

def get_individual_instrument(gid):
    """Extracts the instrument name from 'Individual (Piano)' -> 'Piano'."""
    s = str(gid).strip()
    return s[len(INDIV_PREFIX):-1].strip()

def load_data(path, fallback):
    """Loads JSON data or returns fallback if the file does not exist."""
    if os.path.exists(path):
        with open(path, 'r', encoding='utf-8') as f:
            return json.load(f)
    return fallback


def save_data(data, path):
    """Saves dictionary data to a JSON file."""
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(data, f, indent=4)

def normalize_name(name):
    """
    Splits a name into lowercase words and sorts them alphabetically.
    E.g. 'John, Smith' and 'Smith, John' both become ('john', 'smith').
    """
    if not name:
        return ()
    # Replace commas with spaces, split into words, and sort them
    parts = [part.strip().lower() for part in str(name).replace(',', ' ').split() if part.strip()]
    return tuple(sorted(parts))

def get_first_name(name):
    """Extracts only the first name from 'First Last' or 'Last, First'."""
    if not name:
        return ""
    name = str(name).strip()
    if ',' in name:
        # Handles 'Smith, John' -> 'John'
        parts = name.split(',')
        return parts[1].strip().split()[0] if len(parts) > 1 and parts[1].strip() else parts[0].strip()
    # Handles 'John Smith' -> 'John'
    return name.split()[0]


def load_pupil_groups(file_path, timetable_data):
    """Matches pupils, extracts year groups, UPNs, and instruments, and finds subjects."""
    if not os.path.exists(file_path):
        print(f"Error: Could not find '{file_path}'.")
        return {}, [], {}, {}, [], {}, {}, {}

    # Map normalized names to the exact name string used in the timetable files
    tt_student_map = {}
    for entry in timetable_data:
        student = str(entry.get('student') or '').strip()
        if student:
            tt_student_map[normalize_name(student)] = student

    subjects = sorted(list(set(e.get('subject', '') for e in timetable_data if e.get('subject'))))
    groups = defaultdict(list)
    active_pupils = set()
    pupil_years = {}
    group_instruments = defaultdict(list)  # Stores lists of instruments per group
    pupil_instruments = defaultdict(list)  # Stores instruments per individual pupil
    pupil_short_names = {}
    pupil_upns = {}  # Stores the UPN for each matched pupil
    unmatched = []

    wb = openpyxl.load_workbook(file_path, data_only=True)
    sheet = wb.active

    # Normalize headers: converts lowercase and turns spaces/underscores into hyphens
    # E.g., 'Full Name', 'full_name', and 'full-name' all become 'full-name'
    headers = {}
    for idx, cell in enumerate(sheet[1]):
        if cell.value is not None:
            clean_key = str(cell.value).strip().lower().replace(' ', '-').replace('_', '-')
            headers[clean_key] = idx

    # Look up columns using standardized hyphenated keys
    group_col = headers.get('group')
    name_col = headers.get('full-name', headers.get('name', headers.get('pupil-name')))
    short_col = headers.get('short-name')
    year_col = headers.get('year-group', headers.get('year'))
    inst_col = headers.get('groups', headers.get('instrument', headers.get('instruments')))
    # Looks for a column header named "UPN" or "Pupil UPN"
    upn_col = headers.get('upn', headers.get('pupil-upn'))

    for row in sheet.iter_rows(min_row=2, values_only=True):
        raw_gid = str(row[group_col] or '').strip() if group_col is not None else ''
        # Split by comma and ignore blank, 'none', or 'unassigned' values
        group_ids = [
            g.strip() for g in raw_gid.split(',')
            if g.strip().lower() not in ('', 'none', 'unassigned')
        ]
        full_name = str(row[name_col] or '').strip() if name_col is not None else ''
        short_name = str(row[short_col] or full_name).strip() if short_col is not None else full_name
        year_group = str(row[year_col] or '').strip() if year_col is not None else ''

        raw_instruments = str(row[inst_col] or '').strip() if inst_col is not None else ''
        instruments = [item.strip() for item in raw_instruments.split(',') if item.strip()]
        
        # Extract the UPN value from the row if the UPN column exists
        upn_val = str(row[upn_col] or '').strip() if upn_col is not None else ''

        matched_student = tt_student_map.get(normalize_name(full_name))

        if matched_student:
            # Record individual instruments regardless of grouping
            for inst in instruments:
                if inst not in pupil_instruments[matched_student]:
                    pupil_instruments[matched_student].append(inst)

            # Assign to explicit groups or Individual (Instrument) pools
            for g_id in group_ids:
                # If 'Individual' was typed in Excel without an instrument, only auto-map if pupil plays 1 instrument
                if g_id.lower() == 'individual':
                    if len(instruments) == 1:
                        g_id = f"{INDIV_PREFIX}{instruments[0]})"
                    else:
                        print(f"Notice: '{matched_student}' has 'Individual' without a specific instrument. Treating as Unassigned.")
                        continue
                if matched_student not in groups[g_id]:
                    groups[g_id].append(matched_student)

            active_pupils.add(matched_student)
            pupil_years[matched_student] = year_group
            # Store only the first name for display on schedules
            pupil_short_names[matched_student] = get_first_name(short_name)
            # Store the pupil's UPN
            pupil_upns[matched_student] = upn_val
            
        elif full_name:
            unmatched.append((raw_gid, full_name))

    # Load explicit group instruments from storage
    saved_group_insts = load_data(GROUP_INSTRUMENTS_FILE, {})
    for gid, insts in saved_group_insts.items():
        group_instruments[gid] = list(insts)

    # Always lock built-in Individual (Instrument) pools to their specific instrument
    for gid in groups:
        if is_individual_pool(gid):
            group_instruments[gid] = [get_individual_instrument(gid)]

    return dict(groups), sorted(list(active_pupils)), pupil_years, dict(group_instruments), subjects, pupil_short_names, dict(pupil_instruments), pupil_upns

def save_pupil_groups_to_excel(file_path, groups_dict):
    """Updates the 'group' column in pupil-info.xlsx safely using a temporary file and backup."""
    backup_path = file_path.replace(".xlsx", "_backup.xlsx")
    
    try:
        # 1. Create a safe backup before modifying the file
        if os.path.exists(file_path):
            shutil.copy2(file_path, backup_path)
            
        wb = openpyxl.load_workbook(file_path)
        sheet = wb.active

        # Normalize headers (1-indexed for openpyxl cells)
        headers = {}
        for idx, cell in enumerate(sheet[1]):
            if cell.value is not None:
                clean_key = str(cell.value).strip().lower().replace(' ', '-').replace('_', '-')
                headers[clean_key] = idx + 1

        group_col = headers.get('group')
        name_col = headers.get('full-name', headers.get('name', headers.get('pupil-name')))
        
        if not group_col or not name_col:
            show_user_message("Could not find 'group' or 'full-name' column in Excel. Save aborted.")
            return False

        student_to_group = defaultdict(list)
        for gid, members in groups_dict.items():
            for member in members:
                student_to_group[normalize_name(member)].append(gid)

        # Update matching rows in the sheet
        for row in range(2, sheet.max_row + 1):
            cell_name = sheet.cell(row=row, column=name_col).value
            if cell_name:
                norm = normalize_name(cell_name)
                # Join multiple assignments with a comma, or explicitly mark as Unassigned
                assigned = sorted(student_to_group.get(norm, []))
                groups_str = ", ".join(assigned) if assigned else "Unassigned"
                sheet.cell(row=row, column=group_col, value=groups_str)
        # 2. Save to a temporary file first to prevent corruption if the script crashes mid-save
        temp_path = file_path + ".tmp"
        wb.save(temp_path)
        
        # 3. Atomically replace the original file with the new temporary file
        os.replace(temp_path, file_path)
        
        return True
        
    except PermissionError:
        show_user_message(f"Save failed! Please close '{file_path}' in Excel and try again.")
        return False
    except Exception as e:
        # Catch all other errors so the script doesn't silently fail or wipe data
        show_user_message(f"An unexpected error occurred during save:\n{e}\n\nYour data is safe in '{backup_path}'.")
        return False

def calculate_score(subject, student_history, weights):
    """Calculates penalty: -3 for 1 miss, -9 for 2 misses, -27 for 3 misses."""
    base = int(weights.get(subject, 0))
    times_missed = student_history.get(subject, 0)
    penalty = (3 ** times_missed) if times_missed > 0 else 0
    return base - penalty

def load_all_timetables(folder_path):
    """Scans a folder and combines all .json files into a single master timetable."""
    combined_timetable = []
    
    # Check if the folder exists
    if not os.path.exists(folder_path):
        print(f"Error: Could not find folder '{folder_path}'.")
        return combined_timetable

    # Loop through every file in the folder
    for filename in os.listdir(folder_path):
        if filename.endswith('.json'):
            file_path = os.path.join(folder_path, filename)
            
            # Read and append the data from each .json file
            with open(file_path, 'r', encoding='utf-8') as f:
                try:
                    data = json.load(f)
                    if isinstance(data, list):
                        combined_timetable.extend(data)
                except json.JSONDecodeError:
                    print(f"Warning: '{filename}' is not a valid JSON file and was skipped.")
                    
    return combined_timetable


def hungarian_assignment(cost_matrix):
    """
    Pure Python Hungarian Algorithm (O(N^2 * M)).
    Solves optimal assignment of groups (rows) to teaching slots (columns).
    """
    
    # Prevents IndexError if no lessons are selected and matrix is empty
    if not cost_matrix or not cost_matrix[0]:
        return {}
    
    n = len(cost_matrix)
    m = len(cost_matrix[0])
    u = [0] * (n + 1)
    v = [0] * (m + 1)
    p = [0] * (m + 1)
    way = [0] * (m + 1)

    for i in range(1, n + 1):
        p[0] = i
        j0 = 0
        minv = [float('inf')] * (m + 1)
        used = [False] * (m + 1)

        while True:
            used[j0] = True
            i0 = p[j0]
            delta = float('inf')
            j1 = 0

            for j in range(1, m + 1):
                if not used[j]:
                    cur = cost_matrix[i0 - 1][j - 1] - u[i0] - v[j]
                    if cur < minv[j]:
                        minv[j] = cur
                        way[j] = j0
                    if minv[j] < delta:
                        delta = minv[j]
                        j1 = j

            for j in range(m + 1):
                if used[j]:
                    u[p[j]] += delta
                    v[j] -= delta
                else:
                    minv[j] -= delta

            j0 = j1
            if p[j0] == 0:
                break

        while True:
            j1 = way[j0]
            p[j0] = p[j1]
            j0 = j1
            if j0 == 0:
                break

    return {p[j] - 1: j - 1 for j in range(1, m + 1) if p[j] != 0}

def open_group_manager(parent_root, groups, group_instruments, all_instruments, active_pupils, pupil_file, on_update=None, on_group_renamed=None, on_group_deleted=None):
    """Popup modal to view, rename, assign instruments, and manage pupil groups."""
    top = tk.Toplevel(parent_root)
    top.title("Manage Pupil Groups")
    top.geometry("700x520")
    top.grab_set()

    # --- Top Frame: Group Selector & Actions ---
    top_frame = tk.Frame(top, pady=8)
    top_frame.pack(fill='x', padx=10)

    tk.Label(top_frame, text="Select Group:", font=("Arial", 9, "bold")).pack(side='left', padx=5)
    
    # Ensure a built-in Individual pool exists for every instrument
    for inst in all_instruments:
        pool_id = f"{INDIV_PREFIX}{inst})"
        if pool_id not in groups:
            groups[pool_id] = []
        group_instruments[pool_id] = [inst]

    def get_sorted_groups():
        """Lists Individual pools first, followed by regular groups alphabetically."""
        indiv = sorted([str(g) for g in groups.keys() if is_individual_pool(g)])
        regular = sorted([str(g) for g in groups.keys() if str(g).strip() and not is_individual_pool(g)])
        return indiv + regular

    existing_groups = get_sorted_groups()
    group_cb = ttk.Combobox(top_frame, values=existing_groups, state="readonly", width=22)
    group_cb.pack(side='left', padx=5)
    if existing_groups:
        group_cb.set(existing_groups[0])

    def is_reserved_name(name):
        low = name.strip().lower()
        return low in ('unassigned', 'individual', 'none') or low.startswith(INDIV_PREFIX.lower())

    def create_new_group():
        new_name = simpledialog.askstring("New Group", "Enter name for the new group:", parent=top)
        if new_name and new_name.strip():
            if ',' in new_name:
                messagebox.showwarning("Invalid Name", "Group names cannot contain commas.", parent=top)
                return
            if is_reserved_name(new_name):
                messagebox.showwarning("Invalid Name", "That name is reserved for system assignments.", parent=top)
                return

            gid = new_name.strip()
            if gid not in groups:
                groups[gid] = []
                group_instruments[gid] = []
            group_cb['values'] = get_sorted_groups()
            group_cb.set(gid)
            refresh_group_view()

    def rename_group():
        old_gid = group_cb.get().strip()
        if not old_gid or old_gid not in groups or is_individual_pool(old_gid):
            return
        new_gid = simpledialog.askstring("Rename Group", f"Enter new name for '{old_gid}':", initialvalue=old_gid, parent=top)
        if new_gid and new_gid.strip() and new_gid.strip() != old_gid:
            if ',' in new_gid:
                messagebox.showwarning("Invalid Name", "Group names cannot contain commas.", parent=top)
                return
            if is_reserved_name(new_gid):
                messagebox.showwarning("Invalid Name", "That name is reserved for system assignments.", parent=top)
                return

            new_gid = new_gid.strip()
            groups[new_gid] = groups.pop(old_gid)
            group_instruments[new_gid] = group_instruments.pop(old_gid, [])
            group_cb['values'] = get_sorted_groups()
            group_cb.set(new_gid)
            refresh_group_view()

            if on_group_renamed:
                on_group_renamed(old_gid, new_gid)

    def delete_group():
        gid = group_cb.get().strip()
        if not gid or gid not in groups or is_individual_pool(gid):
            return
        if messagebox.askyesno("Delete Group", f"Delete '{gid}' and unassign its pupils?", parent=top):
            del groups[gid]
            group_instruments.pop(gid, None)
            updated_vals = get_sorted_groups()
            group_cb['values'] = updated_vals
            group_cb.set(updated_vals[0] if updated_vals else "")
            refresh_group_view()

            if on_group_deleted:
                on_group_deleted(gid)

    tk.Button(top_frame, text="+ New Group", command=create_new_group).pack(side='left', padx=4)
    rename_btn = tk.Button(top_frame, text="Rename", command=rename_group)
    rename_btn.pack(side='left', padx=4)
    delete_btn = tk.Button(top_frame, text="Delete", command=delete_group)
    delete_btn.pack(side='left', padx=4)

    # --- Instrument Tickbox Frame ---
    inst_frame = tk.LabelFrame(top, text="Assigned Group Instrument(s)", padx=8, pady=4)
    inst_frame.pack(fill='x', padx=10, pady=4)

    inst_vars = {}
    inst_cbs = {}
    def on_instrument_toggle():
        gid = group_cb.get().strip()
        if gid and not is_individual_pool(gid):
            group_instruments[gid] = [inst for inst, var in inst_vars.items() if var.get()]

    for inst in all_instruments:
        var = tk.BooleanVar(value=False)
        inst_vars[inst] = var
        cb = tk.Checkbutton(inst_frame, text=inst, variable=var, command=on_instrument_toggle)
        cb.pack(side='left', padx=6)
        inst_cbs[inst] = cb

    # --- Dual Listbox Frame: Pupil Assignment ---
    list_frame = tk.Frame(top)
    list_frame.pack(fill='both', expand=True, padx=10, pady=4)

    left_frame = tk.Frame(list_frame)
    left_frame.pack(side='left', fill='both', expand=True)
    tk.Label(left_frame, text="All Pupils").pack(anchor='w')
    all_pupils_lb = tk.Listbox(left_frame, selectmode=tk.SINGLE, exportselection=False)
    all_pupils_lb.pack(fill='both', expand=True)
    for p in active_pupils:
        all_pupils_lb.insert(tk.END, p)

    right_frame = tk.Frame(list_frame)
    right_frame.pack(side='right', fill='both', expand=True)
    group_label = tk.Label(right_frame, text="Current Group Members")
    group_label.pack(anchor='w')
    group_members_lb = tk.Listbox(right_frame, selectmode=tk.SINGLE, exportselection=False)
    group_members_lb.pack(fill='both', expand=True)

    def refresh_group_view(*args):
        gid = group_cb.get().strip()
        group_members_lb.delete(0, tk.END)

        if not gid:
            group_label.config(text="Select or create a Group above")
            for var in inst_vars.values():
                var.set(False)
            return

        is_indiv = is_individual_pool(gid)
        # Lock Rename, Delete, and Instrument checkboxes for built-in Individual pools
        btn_state = "disabled" if is_indiv else "normal"
        rename_btn.config(state=btn_state)
        delete_btn.config(state=btn_state)

        group_label.config(text=f"Pupils in: {gid}")
        for member in groups.get(gid, []):
            group_members_lb.insert(tk.END, member)

        assigned_insts = group_instruments.get(gid, [])
        for inst, var in inst_vars.items():
            var.set(inst in assigned_insts)
            inst_cbs[inst].config(state=btn_state)

    group_cb.bind("<<ComboboxSelected>>", refresh_group_view)

    # Center: Add / Remove Buttons
    btn_frame = tk.Frame(list_frame, padx=8)
    btn_frame.pack(side='left', fill='y', pady=40)

    def add_to_group():
        sel = all_pupils_lb.curselection()
        gid = group_cb.get().strip()
        if not gid or not sel:
            return
        pupil = all_pupils_lb.get(sel[0])

        if gid not in groups:
            groups[gid] = []
        if pupil not in groups[gid]:
            groups[gid].append(pupil)
        refresh_group_view()

    def remove_from_group():
        sel = group_members_lb.curselection()
        gid = group_cb.get().strip()
        if not sel or not gid:
            return
        pupil = group_members_lb.get(sel[0])
        if gid in groups and pupil in groups[gid]:
            groups[gid].remove(pupil)
        refresh_group_view()

    tk.Button(btn_frame, text="Add >>", command=add_to_group, width=8).pack(pady=4)
    tk.Button(btn_frame, text="<< Remove", command=remove_from_group, width=8).pack(pady=4)

    # --- Save Button ---
    def save_and_close():
        # Check if the save was successful before continuing
        success = save_pupil_groups_to_excel(pupil_file, groups)
        if not success:
            return  # Stop the function here so the success message isn't shown
            
        # Save instruments for custom groups only (Individual pools are derived from their name)
        custom_group_insts = {k: v for k, v in group_instruments.items() if not is_individual_pool(k)}
        save_data(custom_group_insts, GROUP_INSTRUMENTS_FILE)

        messagebox.showinfo("Saved", f"Group assignments and instruments updated successfully.")
        top.destroy()
        if on_update:
            on_update()

    tk.Button(top, text="Save Changes", command=save_and_close,
              bg="#2e7d32", fg="white", font=("Arial", 9, "bold"), pady=5).pack(pady=8)

    refresh_group_view()

def open_block_rules_dialog(parent_root, active_pupils, pupil_years, subjects, days, periods, blocked_rules, on_change=None):
    """Popup window for adding and removing Custom Block Rules with resizable sections."""
    top = tk.Toplevel(parent_root)
    top.title("Custom Block Rules")
    top.geometry("480x520")
    top.grab_set()  # Keep focus on this window until closed

    # PanedWindow lets the user drag the bar between target selection and active rules
    paned = tk.PanedWindow(top, orient=tk.VERTICAL, sashrelief=tk.RAISED, sashwidth=6, bg="#d0d0d0")
    paned.pack(fill='both', expand=True, padx=10, pady=10)

    # --- Top Pane: Rule Builder ---
    builder_frame = tk.LabelFrame(paned, text=" Add New Block Rule ", padx=8, pady=8)
    paned.add(builder_frame, minsize=200, stretch="always")

    target_frame = tk.Frame(builder_frame)
    target_frame.pack(fill='x', pady=2)
    tk.Label(target_frame, text="Apply rule to:").pack(side='left', padx=(0, 6))
    target_type = tk.StringVar(top, value="Individual")
    tk.Radiobutton(target_frame, text="Individuals", variable=target_type, value="Individual").pack(side='left')
    tk.Radiobutton(target_frame, text="Year Group", variable=target_type, value="Year Group").pack(side='left')

    tk.Label(builder_frame, text="Select Target(s):").pack(anchor='w', pady=(4, 0))
    target_list_frame = tk.Frame(builder_frame)
    target_list_frame.pack(fill='both', expand=True, pady=2)

    target_scroll = tk.Scrollbar(target_list_frame, orient="vertical")
    target_listbox = tk.Listbox(target_list_frame, selectmode=tk.MULTIPLE, height=6,
                                exportselection=False, yscrollcommand=target_scroll.set)
    target_scroll.config(command=target_listbox.yview)
    target_listbox.pack(side='left', fill='both', expand=True)
    target_scroll.pack(side='right', fill='y')

    unique_years = sorted(list(set(y for y in pupil_years.values() if y)))

    def update_target_list(*args):
        target_listbox.delete(0, tk.END)
        items = active_pupils if target_type.get() == "Individual" else unique_years
        for item in items:
            target_listbox.insert(tk.END, item)

    target_type.trace_add("write", update_target_list)
    update_target_list()

    rule_frame = tk.Frame(builder_frame)
    rule_frame.pack(fill='x', pady=6)
    tk.Label(rule_frame, text="Block:").pack(side='left', padx=(0, 5))
    rule_type = tk.StringVar(top, value="Period")
    ttk.Combobox(rule_frame, textvariable=rule_type, values=["Period", "Day", "Subject"],
                 state="readonly", width=10).pack(side='left', padx=(0, 5))
    rule_value = tk.StringVar(top)
    rule_value_cb = ttk.Combobox(rule_frame, textvariable=rule_value, state="readonly", width=16)
    rule_value_cb.pack(side='left', fill='x', expand=True)

    def update_rule_values(*args):
        if rule_type.get() == "Period":
            rule_value_cb['values'] = periods
        elif rule_type.get() == "Day":
            rule_value_cb['values'] = days
        elif rule_type.get() == "Subject":
            rule_value_cb['values'] = subjects
        if rule_value_cb['values']:
            rule_value_cb.current(0)

    rule_type.trace_add("write", update_rule_values)
    update_rule_values()

    # --- Bottom Pane: Active Block Rules ---
    active_frame = tk.LabelFrame(paned, text=" Active Block Rules ", padx=8, pady=8)
    paned.add(active_frame, minsize=150, stretch="always")

    active_list_frame = tk.Frame(active_frame)
    active_list_frame.pack(fill='both', expand=True, pady=(0, 6))

    blocked_scroll = tk.Scrollbar(active_list_frame, orient="vertical")
    blocked_listbox = tk.Listbox(active_list_frame, height=6, yscrollcommand=blocked_scroll.set)
    blocked_scroll.config(command=blocked_listbox.yview)
    blocked_listbox.pack(side='left', fill='both', expand=True)
    blocked_scroll.pack(side='right', fill='y')

    def refresh_blocked_list():
        """Redraws the listbox from the shared blocked_rules list."""
        blocked_listbox.delete(0, tk.END)
        for r in blocked_rules:
            blocked_listbox.insert(tk.END, f"{r['target']} | Block {r['rule_type']}: {r['rule_value']}")

    def add_block():
        selected = [target_listbox.get(i) for i in target_listbox.curselection()]
        for sel in selected:
            rule = {
                "target_type": target_type.get(),
                "target": sel,
                "rule_type": rule_type.get(),
                "rule_value": str(rule_value.get())
            }
            if rule not in blocked_rules:
                blocked_rules.append(rule)
        target_listbox.selection_clear(0, tk.END)
        refresh_blocked_list()
        if on_change:
            on_change()

    def remove_block():
        selected = blocked_listbox.curselection()
        if selected:
            blocked_rules.pop(selected[0])
            refresh_blocked_list()
            if on_change:
                on_change()

    tk.Button(builder_frame, text="Add Block Rule(s)", command=add_block).pack(pady=(2, 0))
    tk.Button(active_frame, text="Remove Selected Rule", command=remove_block).pack()

    tk.Button(top, text="Done", command=top.destroy, bg="#2e7d32", fg="white",
              font=("Arial", 9, "bold"), width=12).pack(pady=(0, 10))

    refresh_blocked_list()


def open_manual_overrides_dialog(parent_root, groups, active_pupils, days, manual_overrides, on_change=None):
    """Popup window for adding and removing Manual Overrides with resizable sections."""
    top = tk.Toplevel(parent_root)
    top.title("Manual Overrides")
    top.geometry("500x480")
    top.grab_set()  # Keep focus on this window until closed

    # PanedWindow lets the user drag the divider between the form and the active overrides list
    paned = tk.PanedWindow(top, orient=tk.VERTICAL, sashrelief=tk.RAISED, sashwidth=6, bg="#d0d0d0")
    paned.pack(fill='both', expand=True, padx=10, pady=10)

    # --- Top Pane: Override Form ---
    form_frame = tk.LabelFrame(paned, text=" Add Manual Override ", padx=8, pady=8)
    paned.add(form_frame, minsize=190, stretch="never")

    tk.Label(form_frame, text="Select Group / Pupil:").pack(anchor='w')
    override_target_var = tk.StringVar(top)
    group_items = [
        f"Group: {gid}" for gid in sorted(groups.keys())
        if str(gid).strip() and not is_individual_pool(gid)
    ]
    combined_targets = group_items + sorted(active_pupils)

    override_target_cb = ttk.Combobox(form_frame, textvariable=override_target_var,
                                      values=combined_targets, state="readonly")
    override_target_cb.pack(fill='x', pady=2)
    if combined_targets:
        override_target_cb.current(0)

    time_select_frame = tk.Frame(form_frame)
    time_select_frame.pack(fill='x', pady=4)

    tk.Label(time_select_frame, text="Day:").pack(side='left', padx=(0, 4))
    override_day_var = tk.StringVar(top, value=days[0])
    override_day_cb = ttk.Combobox(time_select_frame, textvariable=override_day_var,
                                   values=days, state="readonly", width=6)
    override_day_cb.pack(side='left', padx=(0, 10))

    tk.Label(time_select_frame, text="Period:").pack(side='left', padx=(0, 4))
    override_period_options = [1, 2, "Break", 3, 4, 5, "Lunch", 6, 7]
    override_period_var = tk.StringVar(top, value=str(override_period_options[0]))
    override_period_cb = ttk.Combobox(time_select_frame, textvariable=override_period_var,
                                      values=override_period_options, state="readonly", width=8)
    override_period_cb.pack(side='left')

    override_anytime_var = tk.BooleanVar(top, value=False)

    def toggle_anytime():
        state = "disabled" if override_anytime_var.get() else "readonly"
        override_day_cb.config(state=state)
        override_period_cb.config(state=state)

    tk.Checkbutton(form_frame, text="Any Time (Auto-schedule)",
                   variable=override_anytime_var, command=toggle_anytime).pack(anchor='w', pady=2)

    tk.Label(form_frame, text="Lesson Length:").pack(anchor='w', pady=(4, 0))
    override_type_var = tk.StringVar(top, value="Full Lesson")
    ttk.Combobox(form_frame, textvariable=override_type_var,
                 values=["Full Lesson", "First Half", "Second Half", "Single Half (Any)"],
                 state="readonly").pack(fill='x', pady=2)

    # --- Bottom Pane: Active Overrides List ---
    list_frame = tk.LabelFrame(paned, text=" Active Manual Overrides ", padx=8, pady=8)
    paned.add(list_frame, minsize=140, stretch="always")

    ov_list_container = tk.Frame(list_frame)
    ov_list_container.pack(fill='both', expand=True, pady=(0, 6))

    ov_scroll = tk.Scrollbar(ov_list_container, orient="vertical")
    override_listbox = tk.Listbox(ov_list_container, height=6, yscrollcommand=ov_scroll.set)
    ov_scroll.config(command=override_listbox.yview)
    override_listbox.pack(side='left', fill='both', expand=True)
    ov_scroll.pack(side='right', fill='y')

    def refresh_override_list():
        """Redraws the listbox from the shared manual_overrides list."""
        override_listbox.delete(0, tk.END)
        for ov in manual_overrides:
            target = ov.get('target', ov.get('pupil', ''))
            time_str = "Any Time" if ov.get('anytime') else f"{ov['day']} P{ov['period']}"
            override_listbox.insert(tk.END, f"{target} | {time_str} ({ov['type']})")

    def add_override():
        target = override_target_var.get()
        if not target:
            return
        is_anytime = override_anytime_var.get()
        day = "Any" if is_anytime else override_day_var.get()
        raw_period = override_period_var.get()
        period = "Any" if is_anytime else (int(raw_period) if str(raw_period).isdigit() else raw_period)
        l_type = override_type_var.get()

        manual_overrides.append({
            "target": target, "pupil": target,
            "day": day, "period": period,
            "type": l_type, "anytime": is_anytime
        })
        refresh_override_list()
        if on_change:
            on_change()

    def remove_override():
        sel = override_listbox.curselection()
        if sel:
            manual_overrides.pop(sel[0])
            refresh_override_list()
            if on_change:
                on_change()

    tk.Button(form_frame, text="Add Override", command=add_override).pack(pady=(6, 0))
    tk.Button(list_frame, text="Remove Selected Override", command=remove_override).pack()

    tk.Button(top, text="Done", command=top.destroy, bg="#2e7d32", fg="white",
              font=("Arial", 9, "bold"), width=12).pack(pady=(0, 10))

    refresh_override_list()

def launch_scheduler_gui(groups, active_pupils, current_weights, pupil_years, group_instruments, subjects, pupil_instruments, pupil_file, process_callback, commit_callback):
    """GUI with resizable PanedWindows and dedicated buttons for Rules & Overrides."""
    root = tk.Tk()
    root.title("Timetable Optimization")
    root.geometry("820x620")
    root.minsize(620, 480)

    days = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri']
    periods = [1, 2, 3, 4, 5, 6, 7]

    # Shared lists modified by the popup windows and saved/loaded with configurations
    blocked_rules = []
    manual_overrides = []

    # Pack the button container FIRST at the bottom so buttons are never clipped
    bottom_controls = tk.Frame(root)
    bottom_controls.pack(side='bottom', fill='x', padx=10, pady=(0, 10))

    # --- Main Vertical Split: Blueprint (Top) vs. Instruments & Preview (Bottom) ---
    main_paned = tk.PanedWindow(root, orient=tk.VERTICAL, sashrelief=tk.RAISED, sashwidth=6, bg="#d0d0d0")
    main_paned.pack(fill='both', expand=True, padx=10, pady=(10, 5))

    # --- Section 1: Schedule Blueprint ---
    frame_left = tk.LabelFrame(main_paned, text=" 1. Schedule Blueprint ", padx=10, pady=8)
    main_paned.add(frame_left, minsize=210, stretch="always")

    tk.Label(frame_left, text="Set availability per slot:").grid(row=0, column=0, columnspan=6, sticky="w")
    for col, d in enumerate(days):
        tk.Label(frame_left, text=d, font=("Arial", 9, "bold")).grid(row=1, column=col+1)
        # Allows day columns to stretch smoothly when the window or pane is resized
        frame_left.columnconfigure(col+1, weight=1)

    slot_vars = {}
    slot_options = ["-", "Full (Split)", "First Half", "Second Half"]
    for row, p in enumerate(periods):
        frame_left.rowconfigure(row+2, weight=1)
        tk.Label(frame_left, text=f"P{p}", font=("Arial", 9, "bold")).grid(row=row+2, column=0, sticky="e", padx=5)
        for col, d in enumerate(days):
            var = tk.StringVar(value="-")
            cb = ttk.Combobox(frame_left, textvariable=var, values=slot_options, state="readonly", width=11)
            cb.grid(row=row+2, column=col+1, padx=3, pady=2, sticky="ew")
            slot_vars[(d, p)] = var

    # --- Bottom Horizontal Split: Instruments (Left) vs. Pupils Preview (Right) ---
    bottom_paned = tk.PanedWindow(main_paned, orient=tk.HORIZONTAL, sashrelief=tk.RAISED, sashwidth=6, bg="#d0d0d0")
    main_paned.add(bottom_paned, minsize=180, stretch="always")

    # --- Section 2: Instrument Filter (Scrollable so resizing smaller never hides boxes) ---
    frame_inst = tk.LabelFrame(bottom_paned, text=" 2. Target Instruments ", padx=8, pady=8)
    bottom_paned.add(frame_inst, minsize=180, stretch="always")

    all_instruments = set(inst for inst_list in group_instruments.values() for inst in inst_list if inst)
    all_instruments.update(inst for inst_list in pupil_instruments.values() for inst in inst_list if inst)
    unique_instruments = sorted(list(all_instruments))
    inst_vars = {inst: tk.BooleanVar(value=False) for inst in unique_instruments}

    # Set a compact starting size so the canvas doesn't force the window taller
    inst_canvas = tk.Canvas(frame_inst, height=100, width=160, highlightthickness=0)
    inst_scroll = tk.Scrollbar(frame_inst, orient="vertical", command=inst_canvas.yview)
    inst_inner = tk.Frame(inst_canvas)

    inst_inner.bind("<Configure>", lambda e: inst_canvas.configure(scrollregion=inst_canvas.bbox("all")))
    inst_canvas.create_window((0, 0), window=inst_inner, anchor="nw")
    inst_canvas.configure(yscrollcommand=inst_scroll.set)
    inst_canvas.pack(side="left", fill="both", expand=True)
    inst_scroll.pack(side="right", fill="y")

    # --- Section 3: Pupil Preview ---
    frame_preview = tk.LabelFrame(bottom_paned, text=" 3. Pupils to be Scheduled (0) ", padx=8, pady=8)
    bottom_paned.add(frame_preview, minsize=260, stretch="always")

    preview_scroll = tk.Scrollbar(frame_preview, orient="vertical")
    preview_listbox = tk.Listbox(frame_preview, height=8, yscrollcommand=preview_scroll.set)
    preview_scroll.config(command=preview_listbox.yview)
    preview_listbox.pack(side="left", fill="both", expand=True)
    preview_scroll.pack(side="right", fill="y")

    def update_pupil_preview(*args):
        """Reactively lists explicitly assigned pupils matching the ticked instruments."""
        preview_listbox.delete(0, tk.END)
        selected_insts = [inst for inst, var in inst_vars.items() if var.get()]

        if not selected_insts:
            frame_preview.config(text=" 3. Pupils to be Scheduled (0) ")
            return

        preview_entries = []

        for gid, members in sorted(groups.items()):
            if not members:
                continue

            if is_individual_pool(gid):
                # Explicit individual lessons
                inst = get_individual_instrument(gid)
                if inst in selected_insts:
                    for m in members:
                        preview_entries.append(f"{m}  |  {inst}  (Individual)")
            else:
                # Regular group lessons
                g_insts = group_instruments.get(gid, [])
                if not g_insts:
                    g_insts = [inst for m in members for inst in pupil_instruments.get(m, [])]

                matched_insts = sorted(list(set(inst for inst in g_insts if inst in selected_insts)))
                if matched_insts:
                    inst_str = ", ".join(matched_insts)
                    for m in members:
                        preview_entries.append(f"{m}  |  {inst_str}  (Group: {gid})")

        for entry in sorted(preview_entries):
            preview_listbox.insert(tk.END, entry)

        frame_preview.config(text=f" 3. Pupils to be Scheduled ({len(preview_entries)}) ")

    tk.Label(inst_inner, text="Select Instruments:", font=("Arial", 9, "bold")).pack(anchor='w')
    for inst in unique_instruments:
        inst_vars[inst].trace_add("write", update_pupil_preview)
        tk.Checkbutton(inst_inner, text=inst if inst else "Unknown", variable=inst_vars[inst]).pack(anchor='w')

    # --- Button Badge Updater & Group Sync Helpers ---
    def update_button_badges():
        """Shows live rule/override counts on the toolbar buttons."""
        block_btn.config(text=f"Block Rules ({len(blocked_rules)})")
        override_btn.config(text=f"Manual Overrides ({len(manual_overrides)})")

    def propagate_group_rename(old_gid, new_gid):
        """Updates group names across active manual overrides."""
        old_tag = f"Group: {old_gid}"
        new_tag = f"Group: {new_gid}"
        for ov in manual_overrides:
            if ov.get('target') == old_tag or ov.get('pupil') == old_tag:
                ov['target'] = new_tag
                ov['pupil'] = new_tag
        update_button_badges()

    def propagate_group_delete(deleted_gid):
        """Purges any overrides attached to a deleted group."""
        deleted_tag = f"Group: {deleted_gid}"
        manual_overrides[:] = [ov for ov in manual_overrides if ov.get('target') != deleted_tag]
        update_button_badges()

    # --- Toolbar Row 1: Rules, Overrides & Group Management ---
    tools_frame = tk.Frame(bottom_controls)
    tools_frame.pack(fill='x', pady=(0, 5))

    block_btn = tk.Button(
        tools_frame, text="Block Rules (0)", bg="#546e7a", fg="white",
        command=lambda: open_block_rules_dialog(
            root, active_pupils, pupil_years, subjects, days, periods,
            blocked_rules, on_change=update_button_badges
        )
    )
    block_btn.pack(side='left', fill='x', expand=True, padx=4)

    override_btn = tk.Button(
        tools_frame, text="Manual Overrides (0)", bg="#546e7a", fg="white",
        command=lambda: open_manual_overrides_dialog(
            root, groups, active_pupils, days,
            manual_overrides, on_change=update_button_badges
        )
    )
    override_btn.pack(side='left', fill='x', expand=True, padx=4)

    tk.Button(
        tools_frame, text="Manage Pupil Groups", bg="#1976d2", fg="white",
        command=lambda: open_group_manager(
            root, groups, group_instruments, unique_instruments, active_pupils, pupil_file,
            on_update=update_pupil_preview,
            on_group_renamed=propagate_group_rename,
            on_group_deleted=propagate_group_delete
        )
    ).pack(side='left', fill='x', expand=True, padx=4)

    # --- Toolbar Row 2: Configuration Save / Load ---
    config_frame = tk.Frame(bottom_controls)
    config_frame.pack(fill='x', pady=(0, 5))

    def save_all_config():
        filename = filedialog.asksaveasfilename(
            initialdir=CONFIG_FOLDER,
            defaultextension=".json",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")],
            title="Save Configuration As..."
        )
        if not filename:
            return

        data = {
            'slots': {f"{d}_{p}": slot_vars[(d, p)].get() for d in days for p in periods},
            'blocks': blocked_rules,
            'overrides': manual_overrides,
            'instruments': {inst: var.get() for inst, var in inst_vars.items()}
        }
        save_data(data, filename)
        print(f"Configuration saved successfully to '{os.path.basename(filename)}'.")

    def load_all_config():
        filename = filedialog.askopenfilename(
            initialdir=CONFIG_FOLDER,
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")],
            title="Load Configuration..."
        )
        if not filename:
            return
        data = load_data(filename, {})

        slots_data = data.get('slots', data) if 'slots' in data or any(k.startswith('Mon_') for k in data) else {}
        for d in days:
            for p in periods:
                key = f"{d}_{p}"
                if key in slots_data:
                    slot_vars[(d, p)].set(slots_data[key])

        blocked_rules.clear()
        blocked_rules.extend(data.get('blocks', []))

        manual_overrides.clear()
        manual_overrides.extend(data.get('overrides', []))

        for inst, checked in data.get('instruments', {}).items():
            if inst in inst_vars:
                inst_vars[inst].set(checked)

        update_button_badges()
        print(f"Configuration loaded successfully from '{os.path.basename(filename)}'.")

    tk.Button(config_frame, text="Save Full Configuration", command=save_all_config).pack(side='left', fill='x', expand=True, padx=4)
    tk.Button(config_frame, text="Load Full Configuration", command=load_all_config).pack(side='left', fill='x', expand=True, padx=4)

    # --- Final Submission Row ---
    action_frame = tk.Frame(bottom_controls)
    action_frame.pack(fill='x')

    config = {}

    def submit():
        config['blueprint'] = []
        for (d, p), var in slot_vars.items():
            val = var.get()
            if val != "-":
                config['blueprint'].append({"day": d, "period": p, "type": val})

        config['blocks'] = blocked_rules
        config['overrides'] = manual_overrides
        config['instruments'] = [inst for inst, v in inst_vars.items() if v.get()]
        config['weights'] = current_weights

        process_callback(config)

    tk.Button(
        action_frame, text="Generate Schedule",
        command=submit,
        bg="#2e7d32", fg="white", font=("Arial", 10, "bold"), pady=8
    ).pack(side='left', fill='x', expand=True, padx=4)

    tk.Button(
        action_frame, text="Commit Schedule to History",
        command=commit_callback,
        bg="#1565c0", fg="white", font=("Arial", 10, "bold"), pady=8
    ).pack(side='left', fill='x', expand=True, padx=4)

    root.mainloop()

def get_priority_groups(groups, group_keys, num_available_slots):
    """GUI to select priority groups when slots are oversubscribed."""
    # Use Toplevel instead of Tk because the main GUI is still running
    top = tk.Toplevel()
    top.title("Priority Selection")
    top.grab_set() # Forces focus to this popup window

    header_text = (
        f"Not enough space to schedule all lessons "
        f"({num_available_slots} slots available vs. {len(group_keys)} required).\n"
        f"Select priority pupils/groups who MUST be scheduled this week:"
    )
    tk.Label(top, text=header_text, font=("Arial", 10, "bold"), pady=10, padx=10).pack()
    frame = tk.Frame(top, padx=10, pady=10)
    frame.pack(fill='both', expand=True)

    canvas = tk.Canvas(frame)
    scrollbar = tk.Scrollbar(frame, orient="vertical", command=canvas.yview)
    scrollable_frame = tk.Frame(canvas)
    
    scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
    canvas.configure(yscrollcommand=scrollbar.set)
    
    canvas.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    priority_vars = {}
    for gid in group_keys:
        # Explicitly assign variables to the Toplevel window
        var = tk.BooleanVar(top, value=False)
        priority_vars[gid] = var
        pupils_str = ", ".join(groups[gid])
        tk.Checkbutton(scrollable_frame, text=f"{pupils_str}", variable=var).pack(anchor='w')

    priorities = []
    def submit():
        for gid, var in priority_vars.items():
            if var.get():
                priorities.append(gid)
        top.destroy()

    tk.Button(top, text="Continue & Maximize Scores", command=submit, bg="#2e7d32", fg="white", pady=5).pack(pady=10)
    
    # Wait for the user to submit and close the window before returning to the schedule generator
    top.wait_window()
    return priorities

def commit_schedule_to_history(history, history_file, pupil_upns, active_pupils):
    """Reads a verified timetable Excel file and commits missed subjects to history.json."""
    file_path = filedialog.askopenfilename(
        initialdir=TIMETABLES_OUTPUT_FOLDER,
        initialfile=OUTPUT_FILE if os.path.exists(OUTPUT_FILE) else "",
        filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        title="Select Verified Schedule to Commit to History..."
    )
    if not file_path:
        return

    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        sheet = wb.active
    except Exception as e:
        messagebox.showerror("Error Reading File", f"Could not open '{os.path.basename(file_path)}':\n{e}")
        return

    # Find column positions from the header row (row 1)
    headers = {}
    for idx, cell in enumerate(sheet[1]):
        if cell.value is not None:
            clean_key = str(cell.value).strip().lower().replace(' ', '-').replace('_', '-')
            headers[clean_key] = idx

    breakdown_col = headers.get('individual-breakdown')
    upn_col = headers.get('upn', headers.get('pupil-upn'))

    if breakdown_col is None:
        messagebox.showwarning(
            "Missing Column",
            "Could not find the 'Individual Breakdown' column in the selected Excel file."
        )
        return

    # Map UPNs (and normalized names as fallback) to the exact student key used in history.json
    upn_to_student = {
        str(upn).strip(): student
        for student, upn in pupil_upns.items()
        if str(upn).strip()
    }
    norm_name_to_student = {normalize_name(student): student for student in active_pupils}

    pending_updates = []
    skipped_warnings = []

    for row_idx, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
        raw_breakdown = row[breakdown_col] if breakdown_col < len(row) else None
        breakdown_str = str(raw_breakdown).strip() if raw_breakdown is not None else ""

        # Skip hyphens (e.g., Free Time rows) and blank cells
        if not breakdown_str or breakdown_str == "-":
            continue

        raw_upn = row[upn_col] if (upn_col is not None and upn_col < len(row)) else None
        upn_str = str(raw_upn).strip() if raw_upn is not None else ""
        upn_list = [u.strip() for u in upn_str.split(",") if u.strip() and u.strip() != "-"]

        # Split group breakdowns: "Smith, John (Maths: -2); Doe, Jane (English: -2)"
        entries = [item.strip() for item in breakdown_str.split(";") if item.strip()]

        for idx, entry in enumerate(entries):
            if "(" not in entry or not entry.endswith(")"):
                skipped_warnings.append(f"Row {row_idx}: Unrecognized format '{entry}'")
                continue

            open_idx = entry.rfind("(")
            raw_name = entry[:open_idx].strip()
            details = entry[open_idx + 1:-1].strip()
            subj = details.split(":", 1)[0].strip()

            # Ignore Break, Lunch, or Unknown entries
            if not subj or subj in ("Break", "Lunch", "Unknown", "-"):
                continue

            # Resolve the exact pupil key using UPN first, then normalized name
            student_key = None
            if len(upn_list) == len(entries) and upn_list[idx] in upn_to_student:
                student_key = upn_to_student[upn_list[idx]]
            else:
                for u in upn_list:
                    mapped = upn_to_student.get(u)
                    if mapped and normalize_name(mapped) == normalize_name(raw_name):
                        student_key = mapped
                        break

            if not student_key:
                student_key = norm_name_to_student.get(normalize_name(raw_name), raw_name)

            pending_updates.append((student_key, subj))

    if not pending_updates:
        messagebox.showinfo("No Updates Found", "No valid lesson records were found to add to history.")
        return

    unique_pupils = len(set(s for s, _ in pending_updates))
    confirm_msg = (
        f"Found {len(pending_updates)} lesson record(s) across {unique_pupils} pupil(s) "
        f"in '{os.path.basename(file_path)}'.\n\n"
        f"Commit these updates to '{history_file}'?"
    )
    if skipped_warnings:
        confirm_msg += f"\n\n({len(skipped_warnings)} unrecognized cell entry/entries will be skipped.)"

    if not messagebox.askyesno("Confirm History Update", confirm_msg):
        return

    # Backup existing history.json before writing
    if os.path.exists(history_file):
        shutil.copy2(history_file, history_file.replace(".json", "_backup.json"))

    for student_key, subj in pending_updates:
        if student_key not in history:
            history[student_key] = {}
        history[student_key][subj] = history[student_key].get(subj, 0) + 1

    save_data(history, history_file)
    print(f"Committed {len(pending_updates)} lesson record(s) from '{file_path}' to '{history_file}'.")
    messagebox.showinfo("History Updated", f"Successfully updated '{history_file}' with {len(pending_updates)} lesson record(s).")

def run_scheduler():
    timetable = load_all_timetables(DATA_FOLDER)
    if not timetable:
        print(f"Error: No timetable records found in the '{DATA_FOLDER}' folder.")
        return True

    # Unpack pupil_upns alongside the other pupil dictionaries
    groups, active_pupils, pupil_years, group_instruments, subjects, pupil_short_names, pupil_instruments, pupil_upns = load_pupil_groups(PUPIL_INFO_FILE, timetable)
    
    # Check if pupils were found in the timetables (instead of checking groups)
    if not active_pupils:
        print(f"Error: No matching pupils found between '{PUPIL_INFO_FILE}' and '{DATA_FOLDER}'.")
        show_user_message("No pupils from 'pupil-info.xlsx' could be matched to timetables.\nPlease check file headers and pupil names.")
        return True

    # If groups are empty, notify in console but still allow GUI to open so you can assign them
    if not groups:
        print("Notice: No groups currently assigned in Excel. Use 'Manage Pupil Groups' in the UI to create them.")

    weights = load_data(WEIGHTS_FILE, DEFAULT_WEIGHTS)
    history = load_data(HISTORY_FILE, {})

    weights_changed = False
    for subj in subjects:
        if subj not in weights:
            print(f"\nNotice: No weight found for '{subj}'.")
            while True:
                try:
                    val = int(input(f"Please enter an integer weight for {subj} (e.g., -2): "))
                    weights[subj] = val
                    weights_changed = True
                    break
                except ValueError:
                    print("Invalid input. Please enter a whole number.")
                    
    if weights_changed:
        save_data(weights, WEIGHTS_FILE)
        print("New weights saved to file.\n")

    # --- Generation Logic Wrapped in Callback ---
    def generate_schedule(config):
        if not config or not config.get('blueprint'):
            print("Scheduling cancelled: No teaching slots selected in the blueprint.")
            return

        allowed_instruments = config.get('instruments', [])
        if not allowed_instruments:
            print("Scheduling cancelled: No instruments selected.")
            return

        current_history = copy.deepcopy(history)
        blocked_rules = config['blocks']

        available_slots = []
        for slot in config['blueprint']:
            d = slot['day']
            p = slot['period']
            t = slot['type']
            if t in ("Full (Split)", "Full Period"):
                available_slots.append((d, p, "Slot A"))
                available_slots.append((d, p, "Slot B"))
            elif t == "First Half":
                available_slots.append((d, p, "First Half"))
            elif t == "Second Half":
                available_slots.append((d, p, "Second Half"))

        # Separate manual overrides into Group overrides vs. Individual pupil overrides
        override_targets = [ov.get('target', ov.get('pupil')) for ov in config.get('overrides', [])]
        manual_override_groups = set()
        manual_override_pupils = set()
        for t in override_targets:
            if str(t).startswith("Group: "):
                manual_override_groups.add(str(t).replace("Group: ", "").strip())
            elif t:
                manual_override_pupils.add(str(t))

        filtered_groups = {}
        current_group_instruments = {}
        assigned_instruments_per_pupil = defaultdict(set)

        # 1. Process explicit Individual pools and regular Groups
        for gid, members in groups.items():
            if not members:
                continue

            if is_individual_pool(gid):
                inst = get_individual_instrument(gid)
                for m in members:
                    assigned_instruments_per_pupil[m].add(inst)
                    if inst in allowed_instruments:
                        solo_id = f"Solo_{m}__{inst}"
                        filtered_groups[solo_id] = [m]
                        current_group_instruments[solo_id] = [inst]
            else:
                g_insts = list(group_instruments.get(gid, []))
                if not g_insts:
                    g_insts = list(set(inst for m in members for inst in pupil_instruments.get(m, [])))

                for m in members:
                    assigned_instruments_per_pupil[m].update(g_insts)

                if any(inst in allowed_instruments for inst in g_insts) or gid in manual_override_groups:
                    filtered_groups[gid] = members.copy()
                    current_group_instruments[gid] = g_insts

        # 2. Manual Overrides have higher authority: allow overridden pupils even if Unassigned
        for pupil in manual_override_pupils:
            has_solo = any(str(gid).startswith(f"Solo_{pupil}__") for gid in filtered_groups)
            if not has_solo:
                solo_id = f"Solo_{pupil}"
                filtered_groups[solo_id] = [pupil]
                unassigned_insts = [
                    inst for inst in pupil_instruments.get(pupil, [])
                    if inst not in assigned_instruments_per_pupil[pupil]
                ]
                current_group_instruments[solo_id] = unassigned_insts or pupil_instruments.get(pupil, [])

        # 3. Flag pupils who play a currently picked instrument with no assignment (and no manual override)
        unassigned_flagged = []
        for pupil in active_pupils:
            if pupil in manual_override_pupils:
                continue
            missing_insts = [
                inst for inst in pupil_instruments.get(pupil, [])
                if inst in allowed_instruments and inst not in assigned_instruments_per_pupil[pupil]
            ]
            if missing_insts:
                unassigned_flagged.append(f"{pupil} ({', '.join(missing_insts)})")

        if unassigned_flagged:
            notice_msg = "The following pupils will not be scheduled: " + ", ".join(unassigned_flagged)
            print(notice_msg)
            messagebox.showwarning("Unassigned Pupils", notice_msg)

        current_groups = filtered_groups
        if not current_groups:
            print("Scheduling stopped: No assigned pupils or overrides to schedule.")
            return

        subject_map = {(e['student'], e['day'], e['period']): e['subject'] for e in timetable}
        final_schedule = []
        overrides = config.get('overrides', [])
        pupil_to_group = {m: gid for gid, members in current_groups.items() for m in members}

        fixed_overrides = [ov for ov in overrides if not ov.get('anytime') and ov.get('day') != "Any"]
        anytime_overrides = [ov for ov in overrides if ov.get('anytime') or ov.get('day') == "Any"]

        def resolve_target_gid(target_str):
            """Maps 'Group: X' to 'X', or a pupil name to their solo ID."""
            if str(target_str).startswith("Group: "):
                clean_gid = str(target_str).replace("Group: ", "").strip()
                if clean_gid in current_groups:
                    return clean_gid
            elif f"Solo_{target_str}" in current_groups:
                return f"Solo_{target_str}"
            else:
                for gid in current_groups:
                    if str(gid).startswith(f"Solo_{target_str}__"):
                        return gid
            if target_str in current_groups:
                return target_str
            return pupil_to_group.get(target_str)

        for ov in fixed_overrides:
            target = ov.get('target', ov.get('pupil'))
            day = ov['day']
            period = ov['period']
            ov_type = ov['type']

            gid = resolve_target_gid(target)
            if not gid or gid not in current_groups:
                continue

            members = current_groups[gid]
            if period in ("Break", "Lunch"):
                # Break and Lunch are single slots and do not consume teaching blueprint periods
                slot_label = "Single Slot"
            elif ov_type == "Full Lesson":
                available_slots = [s for s in available_slots if not (s[0] == day and s[1] == period)]
                slot_label = "Full Period (Override)"
            elif ov_type == "First Half":
                match = next((s for s in available_slots if s[0] == day and s[1] == period and s[2] in ("Slot A", "First Half")), None)
                if match: available_slots.remove(match)
                slot_label = "First Half (Override)"
            elif ov_type == "Second Half":
                match = next((s for s in available_slots if s[0] == day and s[1] == period and s[2] in ("Slot B", "Second Half")), None)
                if match: available_slots.remove(match)
                slot_label = "Second Half (Override)"
            elif ov_type == "Single Half (Any)":
                # Matches either the first or second half slot if available
                match = next((s for s in available_slots if s[0] == day and s[1] == period and s[2] in ("Slot A", "First Half", "Slot B", "Second Half")), None)
                if match: 
                    available_slots.remove(match)
                    # Dynamically label the slot based on the half that was claimed
                    slot_label = "First Half (Override)" if match[2] in ("Slot A", "First Half") else "Second Half (Override)"
                else:
                    slot_label = "Single Half (Override - No Slots Available)"

            breakdown_parts = []
            member_scores = []

            # Check if this is a non-scholastic break/lunch lesson
            is_break_or_lunch = str(period) in ("Break", "Lunch")

            for m in members:
                if is_break_or_lunch:
                    # No scholastic lessons are missed, so no history or penalty is accumulated
                    member_scores.append(0)
                    breakdown_parts.append(f"{m} ({period}: 0)")
                else:
                    subj = subject_map.get((m, day, period), "Unknown")
                    indiv_score = calculate_score(subj, current_history.get(m, {}), weights)
                    member_scores.append(indiv_score)
                    breakdown_parts.append(f"{m} ({subj}: {indiv_score})")

                    if m not in current_history:
                        current_history[m] = {}
                    current_history[m][subj] = current_history[m].get(subj, 0) + 1

            # Retrieve the specific instruments taught to this group
            lesson_insts = [inst for inst in current_group_instruments.get(gid, []) if inst in allowed_instruments]
            inst_label = ", ".join(lesson_insts) if lesson_insts else "Unassigned"
            
            final_schedule.append({
                'Day': day, 'Period': period, 'Slot': slot_label,
                'Instrument': inst_label,
                'Group': "Individual" if str(gid).startswith("Solo_") else f"{gid}",
                'Pupils': ", ".join(pupil_short_names.get(m, m) for m in members),
                'UPN': ", ".join(pupil_upns.get(m, '') for m in members if pupil_upns.get(m)),
                'Group Score': min(member_scores) if member_scores else 0,
                'Individual Breakdown': "; ".join(breakdown_parts)
            })

            # Remove the group so it isn't scheduled twice
            del current_groups[gid]

        PROHIBITIVE_COST = 999999
        anytime_full_groups = []
        for ov in anytime_overrides:
            if ov.get('type') == "Full Lesson":
                target = ov.get('target', ov.get('pupil'))
                gid = resolve_target_gid(target)
                if gid and gid in current_groups and gid not in anytime_full_groups:
                    anytime_full_groups.append(gid)

        if anytime_full_groups:
            period_counts = defaultdict(int)
            for (d, p, part) in available_slots:
                if part in ("Slot A", "Slot B"):
                    period_counts[(d, p)] += 1

            candidate_periods = [dp for dp, count in period_counts.items() if count == 2]
            candidate_periods.sort(key=lambda x: (DAY_ORDER.get(x[0], 99), x[1]))

            full_cost_matrix = []
            for gid in anytime_full_groups:
                members = current_groups[gid]
                row = []
                for (day, period) in candidate_periods:
                    is_blocked = False
                    for m in members:
                        subj = subject_map.get((m, day, period))
                        m_year = pupil_years.get(m, "")
                        for rule in blocked_rules:
                            applies = (rule["target_type"] == "Individual" and rule["target"] == m) or \
                                      (rule["target_type"] == "Year Group" and rule["target"] == m_year)
                            if applies:
                                if rule["rule_type"] == "Period" and rule["rule_value"] == str(period): is_blocked = True
                                elif rule["rule_type"] == "Day" and rule["rule_value"] == day: is_blocked = True
                                elif rule["rule_type"] == "Subject" and rule["rule_value"] == subj: is_blocked = True

                    if is_blocked:
                        row.append(PROHIBITIVE_COST)
                        continue

                    member_scores = []
                    valid = True
                    for m in members:
                        subj = subject_map.get((m, day, period))
                        if subj is None:
                            valid = False
                            break
                        member_scores.append(calculate_score(subj, current_history.get(m, {}), weights))

                    if not valid: row.append(PROHIBITIVE_COST)
                    else: row.append(-min(member_scores))
                full_cost_matrix.append(row)

            full_assignment = hungarian_assignment(full_cost_matrix)
            for g_idx, p_idx in full_assignment.items():
                gid = anytime_full_groups[g_idx]
                members = current_groups[gid]
                day, period = candidate_periods[p_idx]
                cost = full_cost_matrix[g_idx][p_idx]

                breakdown_parts = []
                for m in members:
                    subj = subject_map[(m, day, period)]
                    indiv_score = calculate_score(subj, current_history.get(m, {}), weights)
                    breakdown_parts.append(f"{m} ({subj}: {indiv_score})")
                    if m not in current_history:
                        current_history[m] = {}
                    current_history[m][subj] = current_history[m].get(subj, 0) + 1

                # Retrieve the specific instruments taught to this group
                lesson_insts = current_group_instruments.get(gid, [])
                inst_label = ", ".join(lesson_insts) if lesson_insts else "Unassigned"

                final_schedule.append({
                    'Day': day, 'Period': period, 'Slot': "Full Period (Auto)",
                    'Instrument': inst_label,
                    'Group': "Individual" if str(gid).startswith("Solo_") else f"{gid}",
                    'Pupils': ", ".join(pupil_short_names.get(m, m) for m in members),
                    # Combine UPNs for all pupils in this lesson separated by commas
                    'UPN': ", ".join(pupil_upns.get(m, '') for m in members if pupil_upns.get(m)),
                    'Group Score': -cost, 'Individual Breakdown': "; ".join(breakdown_parts)
                })
                # Claim the slots and remove the group so they aren't double-booked
                available_slots = [s for s in available_slots if not (s[0] == day and s[1] == period)]
                del current_groups[gid]

        group_keys = sorted(list(current_groups.keys()))
        priority_groups = []

        if len(group_keys) > len(available_slots):
            priority_groups = get_priority_groups(current_groups, group_keys, len(available_slots))
            if len(priority_groups) > len(available_slots):
                show_user_message(f"Cannot schedule {len(priority_groups)} priority groups into {len(available_slots)} slots.\n\nPlease select fewer priorities.")
                return

        cost_matrix = []
        DUMMY_COST = 500000
        num_dummies = max(0, len(group_keys) - len(available_slots))

        for gid in group_keys:
            members = current_groups[gid]
            row = []
            for (day, period, _) in available_slots:
                is_blocked = False
                for m in members:
                    subj = subject_map.get((m, day, period))
                    m_year = pupil_years.get(m, "")
                    for rule in blocked_rules:
                        applies = (rule["target_type"] == "Individual" and rule["target"] == m) or \
                                  (rule["target_type"] == "Year Group" and rule["target"] == m_year)
                        if applies:
                            if rule["rule_type"] == "Period" and rule["rule_value"] == str(period): is_blocked = True
                            elif rule["rule_type"] == "Day" and rule["rule_value"] == day: is_blocked = True
                            elif rule["rule_type"] == "Subject" and rule["rule_value"] == subj: is_blocked = True

                if is_blocked:
                    row.append(PROHIBITIVE_COST)
                    continue

                member_scores = []
                valid = True
                for m in members:
                    subject = subject_map.get((m, day, period))
                    if subject is None:
                        valid = False
                        break
                    score = calculate_score(subject, current_history.get(m, {}), weights)
                    member_scores.append(score)

                if not valid: row.append(PROHIBITIVE_COST)
                else: row.append(-min(member_scores))

            for _ in range(num_dummies):
                if gid in priority_groups: row.append(PROHIBITIVE_COST)
                else: row.append(DUMMY_COST)
            cost_matrix.append(row)

        assignment = hungarian_assignment(cost_matrix)

        used_slots = set()

        for g_idx, slot_idx in assignment.items():
            gid = group_keys[g_idx]
            members = current_groups[gid]
            cost = cost_matrix[g_idx][slot_idx]

            if slot_idx >= len(available_slots):
                print(f"Skipped: {', '.join(members)} (Dropped to maximize overall scores)")
                continue

            day, period, part = available_slots[slot_idx]
            if cost >= PROHIBITIVE_COST:
                print(f"Warning: Could not schedule Group {gid} ({', '.join(members)}) without timetable conflicts.")
                continue
            group_score = -cost
            breakdown_parts = []
            for m in members:
                subj = subject_map[(m, day, period)]
                indiv_score = calculate_score(subj, current_history.get(m, {}), weights)
                breakdown_parts.append(f"{m} ({subj}: {indiv_score})")
                if m not in current_history:
                    current_history[m] = {}
                current_history[m][subj] = current_history[m].get(subj, 0) + 1

            lesson_insts = [inst for inst in current_group_instruments.get(gid, []) if inst in allowed_instruments]
            inst_label = ", ".join(lesson_insts) if lesson_insts else "Unassigned"

            final_schedule.append({
                'Day': day, 'Period': period, 'Slot': part,
                'Instrument': inst_label,
                'Group': "Individual" if str(gid).startswith("Solo_") else f"{gid}",
                'Pupils': ", ".join(pupil_short_names.get(m, m) for m in members),
                'UPN': ", ".join(pupil_upns.get(m, '') for m in members if pupil_upns.get(m)),
                'Group Score': group_score, 'Individual Breakdown': "; ".join(breakdown_parts)
            })

            used_slots.add(slot_idx)

        # Identify unfilled slots and explicitly add them as free time
        for i, (day, period, part) in enumerate(available_slots):
            if i not in used_slots:
                final_schedule.append({
                    'Day': day, 'Period': period, 'Slot': part,
                    'Instrument': "-",
                    'Group': "Free Time",
                    'Pupils': "-",
                    'UPN': "-",
                    'Group Score': "-",
                    'Individual Breakdown': "-"
                })

        # Sorts by Day, then chronological Period (P1 -> P2 -> Break -> P3 -> P4 -> P5 -> Lunch -> P6 -> P7)
        final_schedule.sort(key=lambda x: (DAY_ORDER.get(x['Day'], 99), PERIOD_ORDER.get(x['Period'], 99), x['Slot']))

        for row in final_schedule:
            if row['Period'] in ('Break', 'Lunch'):
                # Single-slot lookup
                row['Time'] = CLOCK_TIMES.get(row['Period'], "Unknown")
            else:
                # Split period A/B lookup
                is_second_half = 'B' in row['Slot'] or 'Second' in row['Slot']
                part = 'B' if is_second_half else 'A'
                row['Time'] = CLOCK_TIMES.get((row['Period'], part), "Unknown")

        # Added 'Instrument' to the exported Excel column headers to clarify the lesson type
        fieldnames = ['Day', 'Time', 'Pupils', 'Period', 'Slot', 'Instrument', 'Group', 'UPN', 'Group Score', 'Individual Breakdown']

        save_path = filedialog.asksaveasfilename(
            initialdir=TIMETABLES_OUTPUT_FOLDER,
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=OUTPUT_FILE,
            title="Save or Append Timetable..."
        )

        if save_path:
            if os.path.exists(save_path):
                wb = openpyxl.load_workbook(save_path)
                sheet = wb.active
            else:
                wb = openpyxl.Workbook()
                sheet = wb.active
                sheet.append(fieldnames)

            for row_data in final_schedule:
                row = [row_data.get(field, '') for field in fieldnames]
                sheet.append(row)

            wb.save(save_path)
            print(f"\nTimetable generated successfully! Exported to '{save_path}'.")
            print("Verify the schedule in Excel, then click 'Commit Schedule to History' to update history.json.")
            
        else:
            print("\nSave cancelled. Timetable was not exported.\n")

        print("-" * 50)
        for row in final_schedule:
            print(f"{row['Day']} {row['Time']} | P{row['Period']} ({row['Slot']}) | {row['Instrument']} | {row['Group']}: {row['Pupils']} (UPN: {row['UPN']})")
            print(f"  Overall Score: {row['Group Score']} | Breakdown: {row['Individual Breakdown']}")
        print("-" * 50)

    launch_scheduler_gui(
        groups, active_pupils, weights, pupil_years, group_instruments,
        subjects, pupil_instruments, PUPIL_INFO_FILE,
        process_callback=generate_schedule,
        commit_callback=lambda: commit_schedule_to_history(history, HISTORY_FILE, pupil_upns, active_pupils)
    )
    
    return True

if __name__ == "__main__":
        try:
            run_scheduler()
        except Exception as e:
            show_user_message(f"An unexpected error occurred:\n{e}\n\nPlease check your data and selections.")
