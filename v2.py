import os
import tkinter as tk
from tkinter import filedialog, messagebox
from openpyxl import load_workbook
from docx import Document

def load_mapping(excel_path):
    """Load mapping from Excel file into a dictionary."""
    mapping = {}
    wb = load_workbook(excel_path)
    sheet = wb.active
    for row in sheet.iter_rows(min_row=2, values_only=True):
        doc_name, dmc_code = row
        if doc_name and dmc_code:
            mapping[str(dmc_code).strip()] = str(doc_name).strip()
    return mapping

def replace_in_docx(file_path, mapping):
    """Replace DMC codes in the given Word document based on mapping."""
    doc = Document(file_path)
    changed = False

    for para in doc.paragraphs:
        for dmc, doc_name in mapping.items():
            if dmc in para.text:
                para.text = para.text.replace(dmc, doc_name)
                changed = True

    if changed:
        doc.save(file_path)
        print(f"Updated: {file_path}")

def auto_update_docs(folder_path, excel_path):
    """Auto update all docx files in folder based on Excel mapping."""
    mapping = load_mapping(excel_path)
    if not mapping:
        messagebox.showerror("Error", "No valid mapping found in Excel!")
        return

    for filename in os.listdir(folder_path):
        if filename.endswith(".docx"):
            file_path = os.path.join(folder_path, filename)
            replace_in_docx(file_path, mapping)

    messagebox.showinfo("Success", "All DOCX files updated successfully!")

def select_folder():
    folder = filedialog.askdirectory(title="Select Folder Containing DOCX Files")
    folder_entry.delete(0, tk.END)
    folder_entry.insert(0, folder)

def select_excel():
    excel = filedialog.askopenfilename(title="Select Mapping Excel File", filetypes=[("Excel Files", "*.xlsx")])
    excel_entry.delete(0, tk.END)
    excel_entry.insert(0, excel)

def run_auto_update():
    folder = folder_entry.get()
    excel = excel_entry.get()
    if not folder or not excel:
        messagebox.showerror("Error", "Please select both folder and Excel file!")
        return
    auto_update_docs(folder, excel)

# GUI Setup
root = tk.Tk()
root.title("Auto DOCX DMC Reference Updater")
root.geometry("600x250")

tk.Label(root, text="Select DOCX Folder:").pack(pady=5)
folder_entry = tk.Entry(root, width=70)
folder_entry.pack()
tk.Button(root, text="Browse Folder", command=select_folder).pack(pady=5)

tk.Label(root, text="Select Mapping Excel File:").pack(pady=5)
excel_entry = tk.Entry(root, width=70)
excel_entry.pack()
tk.Button(root, text="Browse Excel", command=select_excel).pack(pady=5)

tk.Button(root, text="Run Auto Update", command=run_auto_update, bg="#0078D7", fg="white", height=2).pack(pady=15)

root.mainloop()
