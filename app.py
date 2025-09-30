import os
import json
from docx import Document
from datetime import datetime
import streamlit as st # Додано Streamlit для інтерфейсу
import io # Додано для передачі Word-файлу в Streamlit

# ----------------- КОНСТАНТИ ТА БАЗИ ДАНИХ -----------------

# Визначення базової директорії (для Streamlit Cloud це коренева директорія проєкту)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
template_path = os.path.join(BASE_DIR, "призначення.docx")

def load_db(filename):
    """Функція для безпечного завантаження JSON файлів із Streamlit-повідомленнями про помилки."""
    path = os.path.join(BASE_DIR, filename)
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except FileNotFoundError:
        # Заміна messagebox на Streamlit st.error/st.warning
        if filename == "drugs.json":
            st.error(f"Файл {filename} не знайдено! Переконайтеся, що він завантажений на GitHub.")
        else: # Для product.json
            st.warning(f"Файл {filename} не знайдено. Засоби будуть порожніми.")
        return {}
    except json.JSONDecodeError as e:
        st.error(f"Помилка формату JSON у файлі {filename}: {e}")
        return {}

# Завантаження баз даних
drugs_db = load_db("drugs.json")
products_db = load_db("product.json")

# ----------------- ФУНКЦІЯ ФОРМАТУВАННЯ DOCX -----------------

def format_paragraph_title_docx(paragraph, title_text, content_text):
    """Форматує параграф для python-docx."""
    for run in paragraph.runs:
        run.text = ""
        
    run_title = paragraph.add_run(title_text)
    run_title.bold = True
    run_title.italic = True
    
    content_clean = content_text.replace('_', '').strip()
    paragraph.add_run(f" {content_clean}")


# ----------------- ОСНОВНА ФУНКЦІЯ ГЕНЕРАЦІЇ -----------------

def generate_prescription(data):
    """Генерує Word-документ на основі даних Streamlit."""
    
    # 1. ФОРМУВАННЯ СПИСКІВ
    
    # --- PRODUCTS (ЗАСОБИ) ---
    products_list = []
    products = [m.strip().lower() for m in data['products'].split(",") if m.strip()]
    for index, prod_abbr in enumerate(products, 1):
        # Логіка формування списку залишена без змін
        prefix = f"{index}. "
        if prod_abbr in products_db:
            info = products_db[prod_abbr]
            full_name = info.get('повна_назва', prod_abbr) 
            dosage = info.get('дозування', '—')
            products_list.append(f"{prefix}{full_name} — {dosage}")
        else:
            products_list.append(f"{prefix}{prod_abbr.upper()} — ❌ Немає в product.json!")
    products_text = "\n" + "\n".join(products_list) if products_list else " —"

    # --- DRUGS (ПРЕПАРАТИ) ---
    medicines_list = []
    medicines = [m.strip().lower() for m in data['medicines'].split(",") if m.strip()]
    for index, med_abbr in enumerate(medicines, 1):
        # Логіка формування списку залишена без змін
        prefix = f"{index}. "
        if med_abbr in drugs_db:
            info = drugs_db[med_abbr]
            full_name = info.get('повна_назва', med_abbr) 
            dosage = info.get('дозування', '—')
            medicines_list.append(f"{prefix}{full_name} — {dosage}")
        else:
            medicines_list.append(f"{prefix}{med_abbr.upper()} — ❌ Немає в drugs.json!")
    medicines_text = "\n" + "\n".join(medicines_list) if medicines_list else " —"

    # 2. ЗАПОВНЕННЯ ДОКУМЕНТА
    try:
        doc = Document(template_path)
    except FileNotFoundError:
        # Заміна messagebox на Streamlit st.error
        st.error(f"Шаблон '{template_path}' не знайдено! Переконайтеся, що він у корені репозиторію.")
        return None

    # Заповнення параграфів документа
    for p in doc.paragraphs:
        if "ПІП:" in p.text:
            format_paragraph_title_docx(p, "ПІП:", data['name'])
        elif "Дата:" in p.text:
            format_paragraph_title_docx(p, "Дата:", data['date'])
        elif "Діагноз:" in p.text:
            format_paragraph_title_docx(p, "Діагноз:", data['diagnosis'])
            
        # Обробка багаторядкових полів
        elif "Скарги:" in p.text:
            format_paragraph_title_docx(p, "Скарги:", data['complaints'] if data['complaints'] else '—')
        elif "Рекомендовані обстеження:" in p.text:
            format_paragraph_title_docx(p, "Рекомендовані обстеження:", data['exams'] if data['exams'] else '—')
        elif "Рекомендовані процедури:" in p.text:
            format_paragraph_title_docx(p, "Рекомендовані процедури:", data['procedures'] if data['procedures'] else '—')

        # Обробка списків (Засоби та Препарати)
        elif "Призначено засоби:" in p.text:
            p.clear() 
            p.add_run("Призначено засоби:").bold = True; p.add_run("Призначено засоби:").italic = True 
            p.add_run(products_text)

        elif "Призначено препарати:" in p.text:
            p.clear()
            p.add_run("Призначено препарати:").bold = True; p.add_run("Призначено препарати:").italic = True 
            p.add_run(medicines_text)
            
        elif "Рекомендовані препарати:" in p.text:
            format_paragraph_title_docx(p, "Рекомендовані препарати:", "—")
            
    return doc # Повертаємо об'єкт документа, а не зберігаємо на диск


# ----------------- ФУНКЦІЯ STREAMLIT GUI -----------------

def app():
    # Налаштування сторінки
    st.set_page_config(page_title="Листок призначень", layout="centered")
    st.title("📄 Генератор Листка Призначень (Веб)")
    
    st.markdown("---")
    st.header("Основна Інформація")
    
    # 1. Заміна елементів Tkinter (entry) на Streamlit (st.text_input)
    name = st.text_input("ПІБ пацієнта:", placeholder="Іванов Іван Іванович")
    date = st.text_input("Дата візиту (дд.мм.рррр):", value=datetime.now().strftime("%d.%m.%Y"))
    diagnosis = st.text_input("Діагноз:")

    st.markdown("---")
    st.header("Анамнез та Рекомендації")
    
    # 2. Заміна елементів Tkinter (Text) на Streamlit (st.text_area)
    complaints = st.text_area("Скарги:")
    exams = st.text_area("Рекомендовані обстеження:")
    procedures = st.text_area("Рекомендовані процедури:")
    
    st.markdown("---")
    st.header("Призначення (Скорочення через кому)")
    
    # 3. Призначення
    products = st.text_input("Засоби (product.json):", placeholder="calm, velour")
    medicines = st.text_input("Препарати (drugs.json):", placeholder="minox, finast")
    
    # Збір даних для передачі у функцію генерації
    data = {
        'name': name, 'date': date, 'diagnosis': diagnosis, 
        'complaints': complaints, 'exams': exams, 'procedures': procedures,
        'products': products, 'medicines': medicines
    }

    st.markdown("---")
    
    if st.button("📥 Згенерувати та Завантажити Листок", type="primary"):
        if not name or not diagnosis:
            st.error("Будь ласка, заповніть ПІБ та Діагноз.")
            return

        doc = generate_prescription(data)
        
        if doc:
            # Збереження документа у буфері пам'яті (io.BytesIO)
            # Це необхідно, тому що Streamlit Cloud не дозволяє зберігати файли на диск
            bio = io.BytesIO()
            doc.save(bio)
            
            # Надаємо кнопку для завантаження файлу користувачеві
            filename = f"Призначення_{data['name'].split()[0]}_{datetime.now().strftime('%Y%m%d')}.docx"
            
            st.download_button(
                label="✅ Клацніть, щоб Завантажити DOCX",
                data=bio.getvalue(),
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
            st.success("Файл успішно згенеровано! Завантажте його за посиланням вище.")


if __name__ == '__main__':
    app()
