import fitz
from PIL import Image
import pytesseract
from docx import Document
from docx.shared import Pt, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import io
import time
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
import sys
import threading
import os


# --- Безопасная настройка пути к Tesseract ---
def setup_tesseract():
    paths_to_try = [
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    ]
    try:
        pytesseract.get_tesseract_version()
        return True
    except Exception:
        pass
    for p in paths_to_try:
        if os.path.exists(p):
            pytesseract.pytesseract.tesseract_cmd = p
            try:
                pytesseract.get_tesseract_version()
                return True
            except Exception:
                pass
    return False


TesseractFound = setup_tesseract()


# --- Перенаправление вывода в Tkinter (потокобезопасное) ---
class TextRedirector:
    def __init__(self, widget, root):
        self.widget = widget
        self.root = root

    def write(self, string):
        self.root.after(0, lambda s=string: self._safe_append(s))

    def _safe_append(self, string):
        try:
            self.widget.insert(tk.END, string)
            self.widget.see(tk.END)
        except Exception:
            pass

    def flush(self):
        pass


# --- Глобальные переменные UI ---
last_output_dir = [None]
progress_var = None
status_label = None
btn_start = None


# --- OCR логика ---
def run_ocr(pdf_path, output_path, log_widget, root, opt1, opt2, opt3, lang_code):
    try:
        if not TesseractFound:
            raise RuntimeError("Tesseract OCR не найден. Установите его и добавьте в PATH.")

        root.after(0, lambda: btn_start.config(state=tk.DISABLED, text="⏳ Обработка..."))
        root.after(0, progress_var.set, 0)
        root.after(0, lambda: status_label.config(text="0%"))

        sys.stdout = TextRedirector(log_widget, root)
        doc = Document()

        # 📐 НОРМОКОНТРОЛЬ: Настройка полей
        section = doc.sections[0]
        section.top_margin = Mm(20)
        section.bottom_margin = Mm(20)
        section.left_margin = Mm(30)
        section.right_margin = Mm(10)

        # 📝 НОРМОКОНТРОЛЬ: Настройка стиля "Обычный" (наследуется всеми параграфами)
        style = doc.styles['Normal']
        font = style.font
        font.name = 'Times New Roman'
        font.size = Pt(14)
        font.color.rgb = RGBColor(0, 0, 0)

        pf = style.paragraph_format
        pf.line_spacing = 1.0
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.space_after = Pt(0)
        pf.first_line_indent = Mm(12.5)

        doc.add_heading("Распознанный текст из PDF", level=1)

        pdf = fitz.open(pdf_path)
        total_pages = len(pdf)
        success_count = 0
        start_time = time.time()
        print(f"\n🔍 Начата обработка {total_pages} страниц (язык: {lang_code})...\n")

        for i, page in enumerate(pdf):
            prog = ((i + 1) / total_pages) * 100
            root.after(0, progress_var.set, prog)
            root.after(0, lambda p=prog: status_label.config(text=f"{p:.0f}%"))

            print(f"📄 Страница {i + 1}/{total_pages}...", end=" ")
            try:
                pix = page.get_pixmap(dpi=300)
                image = Image.open(io.BytesIO(pix.tobytes("png")))
                raw_text = pytesseract.image_to_string(image, lang=lang_code).strip()

                if opt1:
                    paragraphs = [p.strip() for p in raw_text.replace('\r\n', '\n').split('\n\n') if p.strip()]
                else:
                    paragraphs = [raw_text.replace('\r\n', '\n')]

                if opt2:
                    paragraphs = [p.replace('\n', ' ') for p in paragraphs]

                for para_text in paragraphs:
                    if para_text:
                        doc.add_paragraph(para_text)

                print("✅")
                success_count += 1
            except Exception as e:
                print(f"❌ Ошибка: {e}")

            if opt3:
                doc.add_page_break()

        doc.save(output_path)
        total_time = round(time.time() - start_time, 2)
        print(f"\n✅ Готово! Успешно: {success_count}/{total_pages} страниц")
        print(f"⏱ Время обработки: {total_time} сек.")
        print(f"📄 Файл сохранен в: {output_path}\n")

        root.after(0, lambda: messagebox.showinfo("Готово", f"Файл сохранен:\n{output_path}"))
    except Exception as e:
        root.after(0, lambda err=str(e): messagebox.showerror("Ошибка", f"Что-то пошло не так:\n{err}"))
        root.after(0, progress_var.set, 0)
        root.after(0, lambda: status_label.config(text="Ошибка"))
    finally:
        sys.stdout = sys.__stdout__
        root.after(0, lambda: btn_start.config(state=tk.NORMAL, text="📂 Выбрать файл и начать"))


# --- Обработчик кнопки ---
def start_ocr():
    pdf_path = filedialog.askopenfilename(title="Выберите PDF-файл", filetypes=[("PDF files", "*.pdf")])
    if not pdf_path: return

    output_folder = filedialog.askdirectory(title="Выберите папку для сохранения")
    if not output_folder: return

    last_output_dir[0] = output_folder
    base_name = os.path.splitext(os.path.basename(pdf_path))[0]
    output_path = os.path.join(output_folder, f"{base_name}_OCR.docx")

    log_text.delete(1.0, tk.END)

    lang_code = lang_map[lang_var.get()]
    threading.Thread(
        target=run_ocr,
        args=(pdf_path, output_path, log_text, root,
              var_opt1.get(), var_opt2.get(), var_opt3.get(), lang_code),
        daemon=True
    ).start()


def open_folder():
    if last_output_dir[0] and os.path.exists(last_output_dir[0]):
        os.startfile(last_output_dir[0])
    else:
        messagebox.showwarning("Внимание", "Сначала сохраните документ, чтобы открыть папку.")


# --- Создание окна ---
root = tk.Tk()
root.title("PDF OCR в Word")
root.geometry("720x640")
root.minsize(680, 560)  # Гарантирует, что прогресс-бар не скроется при ресайзе

tk.Label(root, text="Распознавание текста из PDF", font=("Arial", 14, "bold")).pack(pady=10)

# Выбор языка
lang_frame = tk.Frame(root)
lang_frame.pack(pady=5)
tk.Label(lang_frame, text="Язык распознавания:", font=("Arial", 10)).pack(side=tk.LEFT, padx=(0, 5))

lang_map = {"Русский": "rus", "Английский": "eng", "Русский + Английский": "rus+eng"}
lang_var = tk.StringVar(value="Русский + Английский")
ttk.Combobox(lang_frame, textvariable=lang_var, values=list(lang_map.keys()), state="readonly", width=20).pack(
    side=tk.LEFT)

# Настройки постобработки
options_frame = tk.LabelFrame(root, text="Постобработка текста", font=("Arial", 10))
options_frame.pack(pady=5, padx=10, fill=tk.X)

var_opt1 = tk.BooleanVar(value=False)
tk.Checkbutton(options_frame, text="1. Разбивка на абзацы (^l^l → новый абзац)", variable=var_opt1).pack(anchor="w",
                                                                                                         padx=10,
                                                                                                         pady=2)

var_opt2 = tk.BooleanVar(value=False)
tk.Checkbutton(options_frame, text="2. Одиночные переносы → пробел (^l → пробел)", variable=var_opt2).pack(anchor="w",
                                                                                                           padx=10,
                                                                                                           pady=2)

var_opt3 = tk.BooleanVar(value=True)
tk.Checkbutton(options_frame, text="3. Разрыв страницы в конце каждой страницы", variable=var_opt3).pack(anchor="w",
                                                                                                         padx=10,
                                                                                                         pady=2)

# Кнопки
btn_frame = tk.Frame(root)
btn_frame.pack(pady=10)
btn_start = tk.Button(btn_frame, text="📂 Выбрать файл и начать", command=start_ocr, font=("Arial", 11), bg="#4CAF50",
                      fg="white", activebackground="#45a049")
btn_start.pack(side=tk.LEFT, padx=5, pady=5, fill=tk.X, expand=True)
tk.Button(btn_frame, text="📁 Открыть папку", command=open_folder, font=("Arial", 11)).pack(side=tk.LEFT, padx=5, pady=5,
                                                                                           fill=tk.X, expand=True)

# Лог
tk.Label(root, text="Лог выполнения:", font=("Arial", 10)).pack(anchor="w", padx=15, pady=(5, 0))
log_text = scrolledtext.ScrolledText(root, width=80, height=18, font=("Consolas", 9), bg="#f8f9fa")
log_text.pack(padx=10, pady=5, fill=tk.BOTH, expand=True)

# Прогресс-бар (всегда виден внизу)
progress_var = tk.DoubleVar(value=0)
progress_frame = tk.Frame(root)
progress_frame.pack(side=tk.BOTTOM, fill=tk.X, padx=10, pady=(5, 10))
status_label = tk.Label(progress_frame, text="0%", font=("Arial", 9, "bold"), width=5)
status_label.pack(side=tk.RIGHT)
ttk.Progressbar(progress_frame, orient="horizontal", mode="determinate", variable=progress_var).pack(side=tk.LEFT,
                                                                                                     fill=tk.X,
                                                                                                     expand=True)

root.mainloop()