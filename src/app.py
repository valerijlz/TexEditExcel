import datetime
import os
import re
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openpyxl import load_workbook


class ExcelUpdaterApp:

  def __init__(self, root):
    self.root = root
    self.root.title("Автоматизация замены в Excel")
    self.root.geometry("650x500")
    self.root.minsize(550, 400)

    # --- 1. Фрейм выбора папки ---
    folder_frame = tk.LabelFrame(
        root, text=" Папка с файлами Excel ", padx=10, pady=10
    )
    folder_frame.pack(fill="x", padx=10, pady=10)

    self.path_entry = tk.Entry(folder_frame, width=50, font=("Arial", 10))
    self.path_entry.pack(side="left", padx=(0, 10), expand=True, fill="x")

    initial_path = self.get_application_path()
    self.path_entry.insert(0, initial_path)

    browse_btn = tk.Button(
        folder_frame, text="Обзор...", command=self.browse_folder, width=10
    )
    browse_btn.pack(side="right")

    # --- 2. Фрейм для правил замены (динамический список) ---
    rules_frame = tk.LabelFrame(
        root, text=" Правила замены (Что искать -> На что заменить) ", padx=10, pady=10
    )
    rules_frame.pack(fill="both", expand=True, padx=10, pady=5)

    self.canvas = tk.Canvas(rules_frame, borderwidth=0, highlightthickness=0)
    self.scrollbar = ttk.Scrollbar(
        rules_frame, orient="vertical", command=self.canvas.yview
    )
    self.scrollable_frame = tk.Frame(self.canvas)

    self.scrollable_frame.bind(
        "<Configure>",
        lambda e: self.canvas.configure(
            scrollregion=self.canvas.bbox("all")
        ),
    )
    self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
    self.canvas.configure(yscrollcommand=self.scrollbar.set)

    self.canvas.pack(side="left", fill="both", expand=True)
    self.scrollbar.pack(side="right", fill="y")

    self.entries = []
    self.add_row()

    # --- 3. Нижняя панель с кнопками ---
    bottom_frame = tk.Frame(root, padx=10, pady=10)
    bottom_frame.pack(fill="x", padx=10, pady=5)

    add_btn = tk.Button(
        bottom_frame,
        text="+ Добавить поиск",
        command=self.add_row,
        bg="#e0e0e0",
        font=("Arial", 10),
    )
    add_btn.pack(side="left")

    run_btn = tk.Button(
        bottom_frame,
        text="Запустить обработку",
        command=self.run_process,
        bg="#4CAF50",
        fg="white",
        font=("Arial", 10, "bold"),
        padx=10,
    )
    run_btn.pack(side="right")

  def get_application_path(self):
    if getattr(sys, "frozen", False):
      return os.path.dirname(sys.executable)
    else:
      return os.path.dirname(os.path.abspath(__file__))

  def browse_folder(self):
    folder_selected = filedialog.askdirectory(
        initialdir=self.path_entry.get()
    )
    if folder_selected:
      self.path_entry.delete(0, tk.END)
      self.path_entry.insert(0, folder_selected)

  def add_row(self, search_text="", replace_text=""):
    row_frame = tk.Frame(self.scrollable_frame, pady=3)
    row_frame.pack(fill="x", expand=True)

    row_num = len(self.entries) + 1
    lbl = tk.Label(row_frame, text=f"{row_num}.", width=3, anchor="w")
    lbl.pack(side="left")

    s_entry = tk.Entry(row_frame, width=28, font=("Arial", 10))
    s_entry.insert(0, search_text)
    s_entry.pack(side="left", padx=5, expand=True, fill="x")

    tk.Label(row_frame, text="➔", fg="gray").pack(side="left", padx=2)

    r_entry = tk.Entry(row_frame, width=28, font=("Arial", 10))
    r_entry.insert(0, replace_text)
    r_entry.pack(side="left", padx=5, expand=True, fill="x")

    self.entries.append((s_entry, r_entry))

  def make_smart_pattern(self, text):
    """Умный алгоритм: определяет, ищем ли мы адрес/фразу или отдельное слово"""
    if re.match(r"^\d{2}\.\d{2}\.\d{4}$", text):
      return text

    # Если в поисковом запросе есть знаки препинания или пробелы (сложная фраза/адрес)
    if "," in text or "." in text or " " in text:
      pattern = re.escape(text)
      pattern = pattern.replace(r"\ ", r"\s+")
      pattern = pattern.replace(r"\,", r"\s*,?")
      pattern = pattern.replace(r"\.", r"\.?")
      return pattern
    else:
      # Если это отдельное слово — ищем его как самостоятельную единицу
      # \b означает границу слова (чтобы не заменялось внутри других слов)
      return r"\b" + re.escape(text) + r"\b"

  def run_process(self):
    folder_path = self.path_entry.get().strip()
    if not folder_path or not os.path.exists(folder_path):
      messagebox.showerror(
          "Ошибка", "Укажите корректный путь к существующей папке!"
      )
      return

    raw_replacements = {}
    for s_entry, r_entry in self.entries:
      s_val = s_entry.get().strip()
      r_val = r_entry.get().strip()
      if s_val:
        raw_replacements[s_val] = r_val

    if not raw_replacements:
      messagebox.showwarning(
          "Внимание", "Заполните хотя бы одно правило поиска и замены!"
      )
      return

    try:
      updated_count = self.process_excel_files(folder_path, raw_replacements)
      messagebox.showinfo(
          "Готово!",
          f"Обработка завершена успешно!\nОбновлено файлов: {updated_count}",
      )
    except Exception as e:
      messagebox.showerror("Ошибка при обработке", f"Произошла ошибка:\n{e}")

  def process_excel_files(self, folder_path, raw_replacements):
    patterns = {
        self.make_smart_pattern(k): v for k, v in raw_replacements.items()
    }
    files = [
        f
        for f in os.listdir(folder_path)
        if f.endswith(".xlsx") and not f.startswith("~$")
    ]

    if not files:
      raise Exception("В выбранной папке не найдено файлов формата .xlsx.")

    success_count = 0

    for filename in files:
      file_path = os.path.join(folder_path, filename)
      wb = load_workbook(file_path)
      ws = wb.active
      file_changed = False

      # Обработка обычных ячеек
      for row in ws.iter_rows():
        for cell in row:
          if cell.value is not None:
            val = cell.value

            if isinstance(val, (datetime.datetime, datetime.date)):
              val_str = val.strftime("%d.%m.%Y")
              if val_str in raw_replacements:
                cell.value = raw_replacements[val_str]
                file_changed = True
              continue

            cell_str = str(val)
            new_str = cell_str

            for pattern, replacement in patterns.items():
              if pattern in raw_replacements:
                continue
              new_str = re.sub(
                  pattern, replacement, new_str, flags=re.IGNORECASE
              )

            if new_str != cell_str:
              cell.value = new_str
              file_changed = True

      # Обработка объединенных ячеек
      for merged_range in list(ws.merged_cells.ranges):
        min_col, min_row, max_col, max_row = merged_range.bounds
        top_left_cell = ws.cell(row=min_row, column=min_col)

        if top_left_cell.value is not None:
          val = top_left_cell.value
          if isinstance(val, (datetime.datetime, datetime.date)):
            val_str = val.strftime("%d.%m.%Y")
            if val_str in raw_replacements:
              top_left_cell.value = raw_replacements[val_str]
              file_changed = True
            continue

          cell_str = str(val)
          new_str = cell_str
          for pattern, replacement in patterns.items():
            if pattern in raw_replacements:
              continue
            new_str = re.sub(
                pattern, replacement, new_str, flags=1
            )  # Использовано без re.IGNORECASE по желанию

          if new_str != cell_str:
            top_left_cell.value = new_str
            file_changed = True

      if file_changed:
        wb.save(file_path)
        success_count += 1

    return success_count


if __name__ == "__main__":
  root = tk.Tk()
  app = ExcelUpdaterApp(root)
  root.mainloop()
