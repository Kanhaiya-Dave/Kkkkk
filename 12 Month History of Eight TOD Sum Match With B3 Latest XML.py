import xml.etree.ElementTree as ET
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
import threading
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from tkinter import PhotoImage
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed
import time

# ----------------- PARAM CODES -----------------
PARAM_CODES = {
    "B3": ["P7-1-18-1-0","P7-1-18-2-0","P7-1-5-2-0","P7-1-18-3-0","P7-1-18-0-0","P7-1-13-2-0","P7-1-5-1-0","P1202-1-5-2-0"],
    "B3 Export": ["P7-1-6-2-0","P7-1-6-1-0"],
    "B5": ["P7-4-18-1-0","P7-4-18-2-0","P7-4-5-2-0","P7-4-18-3-0","P7-4-18-0-0","P7-4-13-2-0","P7-4-5-1-0","P1202-4-5-2-0"],
    "B9": ["P4-4-4-0-0","P4-4-4-1-0"],
    "TOD": ["P7-1-18-1-0","P7-1-18-2-0","P7-1-5-2-0","P7-1-18-3-0","P7-1-18-0-0","P7-1-13-2-0","P7-1-5-1-0","P1202-1-5-2-0"],
    "TOD Export": ["P7-1-6-2-0","P7-1-6-1-0"]
}

# ----------------- UTILITY FUNCTIONS -----------------
def safe_float(val):
    """Converts value to float safely, returns 0 for blanks or invalid."""
    try:
        if val is None:
            return 0.0
        val = str(val).strip()
        if val == "" or val.lower() in ["nan", "none", "-"]:
            return 0.0
        return float(val)
    except:
        return 0.0

def get_param_value(block, tag, param_list, attr={}):
    if block is None:
        return 0
    for item in block.findall(tag):
        if all(item.attrib.get(k) == v for k, v in attr.items()):
            if item.attrib.get("PARAMCODE") in param_list:
                return safe_float(item.attrib.get("VALUE", 0))
    return 0

def get_tod(block, param_list, tod):
    return get_param_value(block, "B4", param_list, {"TOD": tod})

# ----------------- EXTRACT ROWS -----------------
def extract_rows(xml_file):
    try:
        tree = ET.parse(xml_file)
        root = tree.getroot()
        meter_no = root.findtext(".//D1/G1", default="null")
        d1 = root.find(".//D1")
        # meter_make = d1.findtext("G22", "")
        # if meter_make in ["", "-", None]:
        #     g22 = d1.find("G22")
        #     meter_make = g22.attrib.get("NAME", "NA") if g22 is not None else "NA"
        g22 = d1.find("G22")
        if g22 is not None:
            # Try to get text inside <G22>
            meter_make = g22.text.strip() if g22.text else ""
            # If text is empty, use NAME attribute
            if meter_make in ["", "-", None]:
                meter_make = g22.attrib.get("NAME", "NA")
        else:
            meter_make = "NA"

        

        m_year = root.findtext(".//D1/G1221", default="null")
        current_read_date = root.findtext(".//D1/G2", default="null")
        d3_00 = root.find(".//D3/D3-00")

        current_vals = {
            "B3 current value": get_param_value(d3_00, "B3", PARAM_CODES["B3"]),
            "B3 current export value": get_param_value(d3_00, "B3", PARAM_CODES["B3 Export"]),
            "B5 current value": get_param_value(d3_00, "B5", PARAM_CODES["B5"]),
            "B9 current value": get_param_value(d3_00, "B9", PARAM_CODES["B9"]),
            "TOD1 current value": get_tod(d3_00, PARAM_CODES["TOD"], "1"),
            "TOD2 current value": get_tod(d3_00, PARAM_CODES["TOD"], "2"),
            "TOD3 current value": get_tod(d3_00, PARAM_CODES["TOD"], "3"),
            "TOD4 current value": get_tod(d3_00, PARAM_CODES["TOD"], "4"),
            "TOD1 current export value": get_tod(d3_00, PARAM_CODES["TOD Export"], "1"),
            "TOD2 current export value": get_tod(d3_00, PARAM_CODES["TOD Export"], "2"),
            "TOD3 current export value": get_tod(d3_00, PARAM_CODES["TOD Export"], "3"),
            "TOD4 current export value": get_tod(d3_00, PARAM_CODES["TOD Export"], "4"),
            "Current reading date": current_read_date
        }

        rows = []
        for d3 in root.findall(".//D3/*"):
            if not d3.tag.startswith("D3-") or d3.tag == "D3-00":
                continue
            dt = d3.attrib.get("DATETIME", "null")
            try:
                dt = pd.to_datetime(dt, dayfirst=True).strftime('%d-%m-%Y')
            except:
                pass

            tod_values = {f"TOD{i} value": get_tod(d3, PARAM_CODES["TOD"], str(i)) for i in range(1, 9)}
            tod_sum = sum(tod_values.values())
            b3_value = get_param_value(d3, "B3", PARAM_CODES["B3"])
            tod_sum_match = "YES" if abs(tod_sum - b3_value) <= 10 else "NO"

            row = {
                "XML File": os.path.basename(xml_file),
                "Meter number": meter_no,
                "Meter make/code": meter_make,
                "Reading date": dt,
                "Manufacturing Year": m_year,
                "B3 value": b3_value,
                "B5 value": get_param_value(d3, "B5", PARAM_CODES["B5"]),
                "B9 value": get_param_value(d3, "B9", PARAM_CODES["B9"]),
                "B3 export value": get_param_value(d3, "B3", PARAM_CODES["B3 Export"]),
                **tod_values,
                "TOD_SUM": tod_sum,
                "TOD_SUM_MATCH": tod_sum_match
            }
            row.update(current_vals)
            rows.append(row)
        return rows
    except Exception as e:
        print(f"Error reading {xml_file}: {e}")
        return []

# ----------------- SAVE EXCEL -----------------
def save_excel(df, path):
    df.to_excel(path, index=False, startrow=1)
    wb = load_workbook(path)
    ws = wb.active
    thin = Border(left=Side(style='thin'), right=Side(style='thin'),
                  top=Side(style='thin'), bottom=Side(style='thin'))

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(df.columns))
    top = ws.cell(row=1, column=1)
    top.value = "TOD REPORT"
    top.font = Font(size=16, bold=True, color="FFFFFF")
    top.alignment = Alignment(horizontal='center')
    top.fill = PatternFill(start_color="000080", fill_type="solid")

    header_fill = PatternFill(start_color="00ADD8E6", fill_type="solid")
    for c, col in enumerate(df.columns, 1):
        cell = ws.cell(row=2, column=c)
        cell.value = col
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')
        cell.border = thin

    meter_colors = {}
    for r in range(3, len(df) + 3):
        meter_no = ws.cell(row=r, column=2).value
        if meter_no not in meter_colors:
            meter_colors[meter_no] = PatternFill(start_color="CCFFCC" if len(meter_colors) % 2 == 0 else "FFFFCC", fill_type="solid")
        for c in range(1, len(df.columns) + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = meter_colors[meter_no]
            if df.columns[c - 1] == "TOD_SUM_MATCH" and cell.value == "NO":
                cell.fill = PatternFill(start_color="FF9999", fill_type="solid")
            cell.alignment = Alignment(horizontal='center')
            cell.border = thin

    for col in ws.columns:
        ws.column_dimensions[get_column_letter(col[0].column)].width = max(len(str(cell.value or "")) for cell in col) + 2

    wb.save(path)

# ----------------- GUI LOGIC -----------------
data = []
folder_path = ""
columns = [
    "XML File","Meter number","Meter make/code","Manufacturing Year","Reading date",
    "B3 value","B5 value","B9 value","B3 export value",
    "TOD1 value","TOD2 value","TOD3 value","TOD4 value","TOD5 value","TOD6 value","TOD7 value","TOD8 value",
    "TOD_SUM","TOD_SUM_MATCH",
    "TOD1 current value","TOD2 current value","TOD3 current value","TOD4 current value",
    "TOD1 current export value","TOD2 current export value","TOD3 current export value","TOD4 current export value",
    "Current reading date","B3 current value","B5 current value","B9 current value","B3 current export value"
]

def generate_filename(base_path, ext):
    if not os.path.exists(base_path + ext):
        return base_path + ext
    i = 1
    while True:
        new_path = f"{base_path} ({i}){ext}"
        if not os.path.exists(new_path):
            return new_path
        i += 1

def _upload_worker():
    global data, folder_path
    files = filedialog.askopenfilenames(filetypes=[("XML files", "*.xml")])
    if not files: return
    data.clear()
    latest = {}
    for f in files:
        try:
            t = ET.parse(f)
            r = t.getroot()
            m = r.findtext(".//D1/G1", "null")
            g2 = r.findtext(".//D1/G2", "01-01-1900 00:00:00")
            for fmt in ("%d-%m-%Y %H:%M:%S", "%d-%m-%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
                try:
                    d = datetime.strptime(g2, fmt); break
                except: d = datetime.min
            if m not in latest or d > latest[m][0]:
                latest[m] = (d, f)
        except: continue

    total = len(latest)
    folder_path = os.path.dirname(list(latest.values())[0][1])
    status_label.config(text=f"Found {total} latest meter files... Starting parsing.")
    root.update_idletasks()

    processed = 0
    with ThreadPoolExecutor(max_workers=10) as ex:
        futures = {ex.submit(extract_rows, f): f for _, (_, f) in latest.items()}
        for future in as_completed(futures):
            rows = future.result()
            if rows: data.extend(rows)
            processed += 1
            status_label.config(text=f"Processed {processed}/{total} files...")
            root.update_idletasks()

    messagebox.showinfo("Loaded", f"{len(data)} rows loaded from {total} latest files.")
    status_label.config(text=f"✅ Completed: {total} files processed successfully!")

def upload_files():
    status_label.config(text="Starting file loading...")
    threading.Thread(target=_upload_worker).start()

def _export_worker(ftype):
    if not data:
        messagebox.showwarning("No Data", "Upload files first.")
        return
    if not folder_path:
        messagebox.showwarning("No Folder", "Upload files first.")
        return

    df = pd.DataFrame(data).reindex(columns=columns)
    df["Reading date"] = pd.to_datetime(df["Reading date"], errors="coerce", dayfirst=True)
    cutoff = datetime.strptime("01-03-2025 00:00:00", "%d-%m-%Y %H:%M:%S")
    df = df[df["Reading date"] >= cutoff]
    if df.empty:
        messagebox.showwarning("No Data", "No readings after cutoff date.")
        return

    df.sort_values(by=["Meter number", "Reading date"], inplace=True)
    df["Reading date"] = df["Reading date"].dt.strftime("%d-%m-%Y")

    base = os.path.join(folder_path, f"History of Eight TOD Sum Match With B3 {datetime.now().strftime('%d-%m-%Y_%H-%M')}")
    path = generate_filename(base, ".xlsx" if ftype == "excel" else ".csv")

    if ftype == "excel": save_excel(df, path)
    else: df.to_csv(path, index=False)

    messagebox.showinfo("Success", f"Saved {ftype.upper()}:\n{path}")

def export_data(ftype):
    threading.Thread(target=_export_worker, args=(ftype,)).start()

# ----------------- GUI -----------------
root = tk.Tk()
root.title("EIGHT TOD REPORT")
root.geometry("650x500")
root.configure(bg="#E6F2FF")
root.resizable(False, False)

try:
    upload_icon = PhotoImage(file="upload_icon.png")
    excel_icon = PhotoImage(file="excel_icon.png")
    csv_icon = PhotoImage(file="csv_icon.png")
except:
    upload_icon = excel_icon = csv_icon = None

tk.Label(root, text="EIGHT TOD REPORT", font=("Arial", 16, "bold"), bg="#E6F2FF", fg="#003366").pack(pady=20)

style = ttk.Style()
style.configure("TButton", padding=(15, 10), font=("Arial", 11))

ttk.Button(root, text=" Upload XML", command=upload_files, image=upload_icon, compound="left").pack(pady=10, fill='x', padx=20)
ttk.Button(root, text="Export to Excel", command=lambda: export_data("excel"), image=excel_icon, compound="left").pack(pady=10, fill='x', padx=20)
ttk.Button(root, text="Export to CSV", command=lambda: export_data("csv"), image=csv_icon, compound="left").pack(pady=10, fill='x', padx=20)

status_label = tk.Label(root, text="", font=("Arial", 10), bg="#E6F2FF", fg="#003366")
status_label.pack(pady=10)

tk.Label(root, text="Kanhaiya Dave © 2025", font=("Arial", 12), bg="#E6F2FF", fg="#003366").pack(side="bottom", pady=10)

root.mainloop()
