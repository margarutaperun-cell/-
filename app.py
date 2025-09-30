import os
import json
from docx import Document
from datetime import datetime
import tkinter as tk
from tkinter import messagebox # Залишено лише необхідні імпорти


# Визначення базової директорії
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
template_path = os.path.join(BASE_DIR, "призначення.docx")

# 1. ЗАВАНТАЖЕННЯ БАЗ ДАНИХ
# --- База препаратів (Drugs) ---
try:
    with open(os.path.join(BASE_DIR, "drugs.json"), "r", encoding="utf-8") as f:
        drugs_db = json.load(f)
except FileNotFoundError:
    drugs_db = {}
    messagebox.showerror("Помилка", "Файл drugs.json не знайдено!")
except json.JSONDecodeError as e:
    drugs_db = {}
    messagebox.showerror("Помилка", f"Помилка у файлі drugs.json: {e}")

# --- База засобів (Products) ---
try:
    with open(os.path.join(BASE_DIR, "product.json"), "r", encoding="utf-8") as f:
        products_db = json.load(f)
except FileNotFoundError:
    products_db = {}
    messagebox.showwarning("Увага", "Файл product.json не знайдено. Засоби будуть порожніми.")
except json.JSONDecodeError as e:
    products_db = {}
    messagebox.showerror("Помилка", f"Помилка у файлі product.json: {e}")


def format_paragraph_title(paragraph, title_text, content_text):
    """
    Знаходить параграф, очищує його, додає заголовок жирним курсивом
    та додає вміст звичайним шрифтом.
    """
    # Очищуємо параграф від старого тексту та прогонів
    for run in paragraph.runs:
        run.text = ""
        
    # Додаємо заголовок жирним курсивом
    run_title = paragraph.add_run(title_text)
    run_title.bold = True
    run_title.italic = True
    
    # Додаємо вміст звичайним шрифтом.
    content_clean = content_text.replace('_', '').strip()
    paragraph.add_run(f" {content_clean}")


def generate_prescription():
    """Збирає дані з GUI та генерує Word-документ (листок призначень)."""
    
    # 1. ЗБІР ДАНИХ З ОСНОВНОГО ГУІ
    patient_name = entry_name.get()
    visit_date = entry_date.get()
    diagnosis = entry_diag.get()
    complaints = entry_complaints.get("1.0", tk.END).strip()
    exams = entry_exams.get("1.0", tk.END).strip()
    procedures = entry_procedures.get("1.0", tk.END).strip()
    
    # Введення для Засобів та Препаратів
    products_input = entry_products.get().split(",")
    products = [m.strip().lower() for m in products_input if m.strip()]
    
    medicines_input = entry_meds.get().split(",")
    medicines = [m.strip().lower() for m in medicines_input if m.strip()]

    # --- 2. ФОРМУВАННЯ СПИСКУ ПРЕПАРАТІВ (З drugs.json) ---
    medicines_list = []
    for index, med_abbr in enumerate(medicines, 1):
        prefix = f"{index}. "
        if med_abbr in drugs_db:
            info = drugs_db[med_abbr]
            full_name = info.get('повна_назва', med_abbr) 
            dosage = info.get('дозування', '—')
            medicines_list.append(f"{prefix}{full_name} — {dosage}")
        else:
            medicines_list.append(f"{prefix}{med_abbr.upper()} — ❌ Немає в drugs.json!")
    
    medicines_text = "\n" + "\n".join(medicines_list) if medicines_list else " —"

    # --- 3. ФОРМУВАННЯ СПИСКУ ЗАСОБІВ (З product.json) ---
    products_list = []
    for index, prod_abbr in enumerate(products, 1):
        prefix = f"{index}. "
        if prod_abbr in products_db:
            info = products_db[prod_abbr]
            full_name = info.get('повна_назва', prod_abbr) 
            dosage = info.get('дозування', '—')
            products_list.append(f"{prefix}{full_name} — {dosage}")
        else:
            products_list.append(f"{prefix}{prod_abbr.upper()} — ❌ Немає в product.json!")
    
    products_text = "\n" + "\n".join(products_list) if products_list else " —"


    # відкриваємо шаблон
    try:
        doc = Document(template_path)
    except FileNotFoundError:
        messagebox.showerror("Помилка", f"Шаблон '{template_path}' не знайдено!")
        return

    # заповнюємо дані
    for p in doc.paragraphs:
        
        # Обробка основних даних
        if "ПІП:" in p.text:
            format_paragraph_title(p, "ПІП:", patient_name)
        elif "Дата:" in p.text:
            format_paragraph_title(p, "Дата:", visit_date)
        elif "Діагноз:" in p.text:
            format_paragraph_title(p, "Діагноз:", diagnosis)
            
        # Обробка окремих полів призначень
        elif "Скарги:" in p.text:
            format_paragraph_title(p, "Скарги:", complaints if complaints else '—')
        elif "Рекомендовані обстеження:" in p.text:
            format_paragraph_title(p, "Рекомендовані обстеження:", exams if exams else '—')
        elif "Рекомендовані процедури:" in p.text:
            format_paragraph_title(p, "Рекомендовані процедури:", procedures if procedures else '—')

        # --- ЗАПОВНЕННЯ "Призначено засоби:" (Products) ---
        elif "Призначено засоби:" in p.text:
            title = "Призначено засоби:"
            for run in p.runs: run.text = "" 
            run_title = p.add_run(title)
            run_title.bold = True
            run_title.italic = True
            p.add_run(products_text)

        # --- ЗАПОВНЕННЯ "Призначено препарати:" (Drugs) ---
        elif "Призначено препарати:" in p.text:
            title = "Призначено препарати:"
            for run in p.runs: run.text = "" 
            run_title = p.add_run(title)
            run_title.bold = True
            run_title.italic = True
            p.add_run(medicines_text)
            
        # --- ПОЛЕ "Рекомендовані препарати:" ---
        elif "Рекомендовані препарати:" in p.text:
            format_paragraph_title(p, "Рекомендовані препарати:", "—")
            
    # Збереження документа
    filename = os.path.join(BASE_DIR, f"prescription_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx")
    doc.save(filename)

    # повідомлення + відкриття документа
    messagebox.showinfo("Готово", f"Листок призначень збережено:\n{filename}")
    os.startfile(filename)

# ---------------- GUI ----------------
root = tk.Tk()
root.title("Листок призначень")
root.geometry("420x700") 

tk.Label(root, text="ПІБ пацієнта:").pack()
entry_name = tk.Entry(root, width=40)
entry_name.pack()

tk.Label(root, text="Дата візиту (дд.мм.рррр):").pack()
entry_date = tk.Entry(root, width=40)
entry_date.pack()

tk.Label(root, text="Діагноз:").pack()
entry_diag = tk.Entry(root, width=40)
entry_diag.pack()

tk.Label(root, text="Скарги:").pack()
entry_complaints = tk.Text(root, width=40, height=4)
entry_complaints.pack()

tk.Label(root, text="Рекомендовані обстеження:").pack()
entry_exams = tk.Text(root, width=40, height=4)
entry_exams.pack()

tk.Label(root, text="Рекомендовані процедури:").pack()
entry_procedures = tk.Text(root, width=40, height=4)
entry_procedures.pack()

# ПОЛЕ ДЛЯ ЗАСОБІВ (product.json)
tk.Label(root, text="Засоби (скорочення через кому):").pack()
entry_products = tk.Entry(root, width=40)
entry_products.pack()

# ПОЛЕ ДЛЯ ПРЕПАРАТІВ (drugs.json)
tk.Label(root, text="Препарати (скорочення через кому):").pack() 
entry_meds = tk.Entry(root, width=40)
entry_meds.pack()

tk.Button(root, text="Згенерувати листок", command=generate_prescription).pack(pady=10)

root.mainloop()