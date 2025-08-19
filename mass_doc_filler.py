import zipfile
import os
from tkinter import filedialog, messagebox, ttk
import tkinter as tk
from openpyxl import load_workbook

def excel_to_dynamic_dict(file_path, sheet_name=None):
  wb = load_workbook(filename=file_path, read_only=True, data_only=True)
  ws = wb[sheet_name] if sheet_name else wb.active

  header_row = None
  headers = []

  for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
    if row and any(cell is not None for cell in row):
      headers = [str(cell).strip() if cell is not None else "" for cell in row]
      header_row = i
      break

  if not headers:
    raise ValueError("No header row found")

  result = {}

  for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
    if not row or all(cell is None for cell in row):
      continue

    key = row[0]
    if key is None:
      continue

    row_dict = {}
    for col_idx in range(0, len(headers)):
      col_name = headers[col_idx]
      if col_name:
        row_dict[str(col_name)] = str(row[col_idx])

      result[str(key)] = row_dict

  return result

def update_zip_file(input_zip, output_zip, updated_content, text_h, text_f):
  in_zip = zipfile.ZipFile(input_zip, 'r')
  out_zip = zipfile.ZipFile(output_zip, 'w')
  
  for file in in_zip.infolist():
    if file.filename == "word/document.xml":
      out_zip.writestr(file, updated_content.encode())
    elif file.filename == "word/header1.xml":
      out_zip.writestr(file, text_h.encode())
    elif file.filename == "word/footer1.xml":
      out_zip.writestr(file, text_f.encode())
    else:
      out_zip.writestr(file, in_zip.read(file.filename))

  in_zip.close()
  out_zip.close()


class QuickSelector(ttk.Frame):
  def __init__(self, parent):
    super().__init__(parent, padding=12)
    self.parent = parent
    self.parent.title("Autoreport Generator")
    self.parent.resizable(True, True)  # allow resize both directions

    # state
    self.template_path = tk.StringVar()
    self.db_xlsx = tk.StringVar()

    self._build_ui()

  def _build_ui(self):
    header = ttk.Label(self, text="Inputs", font=("Segoe UI", 12, "bold"))
    header.grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))

    # template
    ttk.Label(self, text="Select your template file (.docx):").grid(
        row=1, column=0, sticky="w"
    )
    self.template_entry = ttk.Entry(
        self, textvariable=self.template_path, width=48
    )
    self.template_entry.grid(row=1, column=1, sticky="ew", padx=(6, 6))
    btn_tmpl = ttk.Button(self, text="Browse...", command=self.select_template)
    btn_tmpl.grid(row=1, column=2, sticky="e")

    # dataset
    ttk.Label(self, text="Select your dataset (.xlsx):").grid(
        row=2, column=0, sticky="w", pady=(8, 0)
    )
    self.db_entry = ttk.Entry(self, textvariable=self.db_xlsx, width=48)
    self.db_entry.grid(row=2, column=1, sticky="ew", padx=(6, 6), pady=(8, 0))
    btn_db = ttk.Button(self, text="Browse...", command=self.select_db_xlsx)
    btn_db.grid(row=2, column=2, sticky="e", pady=(8, 0))

    # buttons
    button_frame = ttk.Frame(self)
    button_frame.grid(row=3, column=0, columnspan=3, pady=(12, 0), sticky="e")

    self.proceed_btn = ttk.Button(
        button_frame, text="Proceed", command=self.on_proceed
    )
    self.proceed_btn.grid(row=0, column=0, padx=(0, 6))

    self.clear_btn = ttk.Button(
        button_frame, text="Clear", command=self.clear_all
    )
    self.clear_btn.grid(row=0, column=1, padx=(0, 6))

    # status
    self.status = ttk.Label(
        self, text="Select files and click Proceed.", foreground="gray"
    )
    self.status.grid(row=4, column=0, columnspan=3, sticky="w", pady=(10, 0))

    # spacing
    for child in self.winfo_children():
        child.grid_configure(padx=2, pady=2)

    # expand columns with resize
    self.columnconfigure(1, weight=1)
    self.grid(row=0, column=0, sticky="nsew")

    # make parent expand too
    self.parent.columnconfigure(0, weight=1)
    self.parent.rowconfigure(0, weight=1)

  def select_template(self):
    paths = filedialog.askopenfilenames(
      title="Select template files", filetypes=[("Word files", "*.docx")]
    )
    if paths:
      # Filter only .docx files just in case
      docx_files = [p for p in paths if p.lower().endswith(".docx")]
      if not docx_files:
        messagebox.showerror("Invalid file", "Please select at least one .docx template.")
        return

      # Save as comma-separated string (or list if you prefer)
      self.template_path.set(";".join(docx_files))

      # Update status (show first file for brevity)
      self.status.config(
        text=f"{len(docx_files)} template(s) selected: {os.path.basename(docx_files[0])} …",
        foreground="black"
      )

  def select_db_xlsx(self):
    path = filedialog.askopenfilename(
        title="Select dataset (.xlsx)",
        filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
    )
    if path:
        if not path.lower().endswith(".xlsx"):
            messagebox.showerror("Invalid file", "Please select a .xlsx dataset.")
            return
        self.db_xlsx.set(path)
        self.status.config(
            text=f"Dataset selected: {os.path.basename(path)}", foreground="black"
        )

  def clear_all(self):
    self.template_path.set("")
    self.db_xlsx.set("")
    self.status.config(
        text="Cleared. Select files and click Proceed.", foreground="gray"
    )

  def on_proceed(self):
    errors = []
    if not self.template_path.get().strip():
        errors.append("Template file (.docx) is required.")
    if not self.db_xlsx.get().strip():
        errors.append("Dataset (.xlsx) is required.")
    elif not self.db_xlsx.get().lower().endswith(".xlsx"):
        errors.append("Dataset must be a .xlsx file.")

    if errors:
        messagebox.showerror("Validation error", "\n".join(errors))
        return

    self.selections = {
        "template": self.template_path.get(),
        "db_xlsx": self.db_xlsx.get(),
    }
    self.status.config(text="Ready to proceed!", foreground="green")
    self.quit()

def get_folder_path(file_path):
  folder_path = os.path.dirname(file_path)
  return folder_path

def main():
  root = tk.Tk()
  app = QuickSelector(root)
  root.mainloop()
  if not hasattr(app, "selections") or app.selections is None:
    root.destroy()
    return main()

  archivos = app.selections["template"].split(";")
  contracts = excel_to_dynamic_dict(app.selections["db_xlsx"])

  for p, contract_data in contracts.items():

    for j in archivos:
      acta_archivo = zipfile.ZipFile(j, "r")
      documento = acta_archivo.open("word/document.xml", "r")
      doc_header = acta_archivo.open("word/header1.xml", "r")
      doc_footer = acta_archivo.open("word/footer1.xml", "r")

      text = documento.read().decode()
      text_h = doc_header.read().decode()
      text_f = doc_footer.read().decode()

      documento.close()
      doc_header.close()
      doc_footer.close()
      acta_archivo.close()
      
      for i in list(contract_data.keys()):
        text = text.replace(i, contract_data[i])
        text_h = text_h.replace(i, contract_data[i])
        text_f = text_f.replace(i, contract_data[i])
      
      filename = os.path.basename(j)  # just "template_1.docx"
      results_folder = os.path.join(os.path.dirname(j), "results")  # or parent folder
      os.makedirs(results_folder, exist_ok=True)
      results_path = os.path.join(results_folder, f"{p}_{filename}")
      
      update_zip_file(j, results_path, text, text_h, text_f)

if __name__ == "__main__":
  main()
