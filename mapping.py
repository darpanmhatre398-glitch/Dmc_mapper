import os
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import json
import shutil

class DMCMapperApp:
    def __init__(self, root):
        self.root = root
        self.root.title("DMC Mapping Tool")
        self.root.geometry("950x550")

        title_label = tk.Label(root, text="DMC Mapping Tool", font=("Arial", 18, "bold"))
        title_label.pack(pady=10)

        frame = tk.Frame(root)
        frame.pack(pady=10)

        # Excel
        tk.Label(frame, text="Excel Mapping File:").grid(row=0, column=0, sticky="e")
        self.excel_path = tk.Entry(frame, width=60)
        self.excel_path.grid(row=0, column=1, padx=5)
        tk.Button(frame, text="Browse", command=self.browse_excel).grid(row=0, column=2, padx=5)

        # Folder
        tk.Label(frame, text="DOCX Folder:").grid(row=1, column=0, sticky="e")
        self.docx_path = tk.Entry(frame, width=60)
        self.docx_path.grid(row=1, column=1, padx=5)
        tk.Button(frame, text="Browse", command=self.browse_docx).grid(row=1, column=2, padx=5)

        # Buttons
        btn_frame = tk.Frame(root)
        btn_frame.pack(pady=10)
        tk.Button(btn_frame, text="Generate Mapping", command=self.generate_mapping, bg="#0078D7", fg="white").grid(row=0, column=0, padx=5)
        tk.Button(btn_frame, text="Rename Files", command=self.rename_files, bg="#ff9800", fg="white").grid(row=0, column=1, padx=5)
        tk.Button(btn_frame, text="Export to JSON", command=self.export_json, bg="#4CAF50", fg="white").grid(row=0, column=2, padx=5)

        # Table
        columns = ("Doc Name", "DMC Code", "Category", "Description", "File Path")
        self.tree = ttk.Treeview(root, columns=columns, show="headings", height=15)
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=170)
        self.tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # Enable editing
        self.tree.bind("<Double-1>", self.on_double_click)

        self.mapping_data = []
        self.edit_box = None

    def browse_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
        if path:
            self.excel_path.delete(0, tk.END)
            self.excel_path.insert(0, path)

    def browse_docx(self):
        path = filedialog.askdirectory()
        if path:
            self.docx_path.delete(0, tk.END)
            self.docx_path.insert(0, path)

    def generate_mapping(self):
        excel_file = self.excel_path.get()
        docx_folder = self.docx_path.get()

        if not os.path.exists(excel_file) or not os.path.exists(docx_folder):
            messagebox.showerror("Error", "Please select valid Excel file and DOCX folder.")
            return

        try:
            df = pd.read_excel(excel_file)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to read Excel:\n{e}")
            return

        required_cols = ["Doc_Name", "DMC_Code", "Category", "Description"]
        for col in required_cols:
            if col not in df.columns:
                messagebox.showerror("Error", f"Excel missing column: {col}")
                return

        df["Doc_Name"] = df["Doc_Name"].astype(str).str.strip().str.lower()

        self.mapping_data.clear()

        for file in os.listdir(docx_folder):
            if file.endswith(".docx"):
                file_path = os.path.join(docx_folder, file)
                base_name = os.path.splitext(file)[0].lower().strip()

                match = df[df["Doc_Name"] == base_name]
                if not match.empty:
                    dmc_code = match.iloc[0]["DMC_Code"]
                    category = match.iloc[0].get("Category", "")
                    desc = match.iloc[0].get("Description", "")
                else:
                    dmc_code = ""
                    category = ""
                    desc = ""

                self.mapping_data.append({
                    "Doc Name": os.path.splitext(file)[0],
                    "DMC Code": dmc_code,
                    "Category": category,
                    "Description": desc,
                    "File Path": file_path
                })

        # Display
        self.tree.delete(*self.tree.get_children())
        for row in self.mapping_data:
            self.tree.insert("", tk.END, values=(row["Doc Name"], row["DMC Code"], row["Category"], row["Description"], row["File Path"]))

        messagebox.showinfo("Success", "Mapping generated successfully!")

    def on_double_click(self, event):
        """Enable in-place editing of treeview cells"""
        item_id = self.tree.identify_row(event.y)
        column = self.tree.identify_column(event.x)
        col_index = int(column.replace("#", "")) - 1
        if item_id and col_index < 4:  # only editable columns
            x, y, width, height = self.tree.bbox(item_id, column)
            value = self.tree.item(item_id, "values")[col_index]

            self.edit_box = tk.Entry(self.tree)
            self.edit_box.place(x=x, y=y, width=width, height=height)
            self.edit_box.insert(0, value)
            self.edit_box.focus()

            def save_edit(event):
                new_value = self.edit_box.get()
                values = list(self.tree.item(item_id, "values"))
                values[col_index] = new_value
                self.tree.item(item_id, values=values)
                self.update_mapping(item_id, col_index, new_value)
                self.edit_box.destroy()
                self.edit_box = None

            self.edit_box.bind("<Return>", save_edit)
            self.edit_box.bind("<FocusOut>", lambda e: self.edit_box.destroy())

    def update_mapping(self, item_id, col_index, new_value):
        """Keep mapping_data synced with tree edits"""
        item_index = self.tree.index(item_id)
        keys = ["Doc Name", "DMC Code", "Category", "Description"]
        key = keys[col_index]
        self.mapping_data[item_index][key] = new_value

    def rename_files(self):
        renamed_count = 0
        for row in self.mapping_data:
            old_path = row["File Path"]
            if row["DMC Code"]:
                folder = os.path.dirname(old_path)
                new_name = f"{row['DMC Code']}.docx"
                new_path = os.path.join(folder, new_name)
                try:
                    if old_path != new_path:
                        shutil.move(old_path, new_path)
                        row["File Path"] = new_path
                        renamed_count += 1
                except Exception as e:
                    print(f"Rename error {old_path}: {e}")

        messagebox.showinfo("Rename Complete", f"Renamed {renamed_count} files successfully!")
        self.refresh_tree()

    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        for row in self.mapping_data:
            self.tree.insert("", tk.END, values=(row["Doc Name"], row["DMC Code"], row["Category"], row["Description"], row["File Path"]))

    def export_json(self):
        if not self.mapping_data:
            messagebox.showerror("Error", "No mapping data to export.")
            return

        save_path = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("JSON Files", "*.json")])
        if save_path:
            with open(save_path, "w", encoding="utf-8") as f:
                json.dump(self.mapping_data, f, indent=4)
            messagebox.showinfo("Success", "Exported to JSON successfully!")

if __name__ == "__main__":
    root = tk.Tk()
    app = DMCMapperApp(root)
    root.mainloop()
