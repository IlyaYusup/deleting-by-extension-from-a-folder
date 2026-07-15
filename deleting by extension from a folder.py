# -*- coding: utf-8 -*-
"""
Скрипт для сортировки файлов по содержимому.
Работает с PDF, DOCX, JPG, PNG.
"""

import os
import shutil
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import time
import json
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed

try:
    import PyPDF2
    HAS_PYPDF2 = True
except ImportError:
    HAS_PYPDF2 = False

try:
    import docx
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    import magic
    HAS_MAGIC = True
except ImportError:
    HAS_MAGIC = False

try:
    import pytesseract
    from PIL import Image
    HAS_OCR = True
except ImportError:
    HAS_OCR = False


class ToolTip:
    def __init__(self, widget, text):
        self.widget = widget
        self.text = text
        self.tip_window = None
        widget.bind('<Enter>', self.show_tip)
        widget.bind('<Leave>', self.hide_tip)

    def show_tip(self, event):
        if self.tip_window or not self.text:
            return
        x, y, cx, cy = self.widget.bbox("insert")
        x += self.widget.winfo_rootx() + 25
        y += self.widget.winfo_rooty() + 25
        self.tip_window = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        label = tk.Label(tw, text=self.text, justify=tk.LEFT,
                         background="#ffffe0", relief=tk.SOLID, borderwidth=1,
                         font=("Arial", 9, "normal"))
        label.pack()

    def hide_tip(self, event):
        tw = self.tip_window
        self.tip_window = None
        if tw:
            tw.destroy()


class FileSorter:
    def __init__(self, root):
        self.root = root
        self.root.title("FileSorter")
        self.root.geometry("1020x960")
        self.root.resizable(False, False)

        self.is_running = False
        self.is_paused = False
        self.stop_flag = False
        self.is_done = False

        self.folder_from = tk.StringVar()
        self.folder_to = tk.StringVar()
        self.extensions = tk.StringVar(value="pdf, jpg, png")
        self.min_size = tk.StringVar(value="0")
        self.max_size = tk.StringVar(value="")
        self.date_mode = tk.StringVar(value="none")
        self.date_days = tk.StringVar(value="7")
        self.date_from = tk.StringVar(value="")
        self.date_to = tk.StringVar(value="")
        self.exclude_dirs = tk.StringVar(value="PDF_Backup, temp, archive")
        self.keep_tree = tk.BooleanVar(value=True)
        self.use_mtime = tk.BooleanVar(value=True)
        self.threads = tk.StringVar(value="4")
        self.use_ocr = tk.BooleanVar(value=False)
        self.auto_del = tk.BooleanVar(value=False)

        self.sort_mode = tk.StringVar(value="by_content")
        self.rules = {}
        self.copied_files = []
        self.copied_count = 0
        self.total_files = 0

        self._load_rules()
        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _load_rules(self):
        """Загружает правила из JSON-файла. Если файла нет — создаёт с дефолтными."""
        config_path = os.path.join(os.path.dirname(__file__), "config", "rules.json")
        default_rules = {
            "договор_перевозки": ("Договоры_перевозки", "copy"),
            "договор_аренды": ("Договоры_аренды", "copy"),
            "паспорт_гражданина": ("Паспорта", "copy"),
            "паспорт_ТС": ("ПТС", "copy"),
            "доверенность": ("Доверенности", "copy"),
            "счёт_фактура": ("Счета_фактуры", "copy"),
            "акт_сверки": ("Акты_сверки", "copy"),
            "транспортная_накладная": ("Транспортные_накладные", "copy"),
            "коммерческое_предложение": ("Коммерческие_предложения", "copy"),
            "спецификация": ("Спецификации", "copy"),
            "реестр": ("Реестры", "copy"),
            "инструкция": ("Инструкции", "copy"),
            "техническое_задание": ("Технические_задания", "copy"),
            "фото_машины": ("Фото_машин", "copy"),
            "семейное_фото": ("Семейные_фото", "copy"),
            "скан_документа": ("Сканы", "copy"),
            "изображение": ("Изображения", "copy"),
            "документ": ("Документы", "copy"),
            "таблица": ("Таблицы", "copy"),
            "текстовый_файл": ("Тексты", "copy"),
            "pdf_документ": ("PDF_документы", "copy"),
            "документ_word": ("Word_документы", "copy"),
            "документ_без_категории": ("Прочие_документы", "copy"),
            "прочее": ("Прочее", "copy")
        }
        try:
            os.makedirs(os.path.dirname(config_path), exist_ok=True)
            with open(config_path, 'r', encoding='utf-8') as f:
                self.rules = json.load(f)
        except FileNotFoundError:
            self.rules = default_rules
            with open(config_path, 'w', encoding='utf-8') as f:
                json.dump(self.rules, f, ensure_ascii=False, indent=4)

    def _save_rules(self):
        config_path = os.path.join(os.path.dirname(__file__), "config", "rules.json")
        with open(config_path, 'w', encoding='utf-8') as f:
            json.dump(self.rules, f, ensure_ascii=False, indent=4)

    def _build_ui(self):
        # Верхняя панель
        top = tk.Frame(self.root, bg='white')
        top.pack(fill='x', padx=10, pady=5)
        tk.Label(top, text="Собственность И. И. Юсупов",
                 font=("Arial", 12, "bold"), fg="blue", bg='white').pack(side='right')

        # Пути
        path_frame = tk.LabelFrame(self.root, text="📂 Пути", padx=10, pady=10)
        path_frame.pack(fill="x", padx=10, pady=5)

        tk.Label(path_frame, text="Исходная папка (сетевая):").grid(row=0, column=0, sticky="w", padx=5, pady=2)
        tk.Entry(path_frame, textvariable=self.folder_from, width=55).grid(row=0, column=1, padx=5, pady=2)
        tk.Button(path_frame, text="Обзор...", command=self._browse_from).grid(row=0, column=2, padx=5)

        tk.Label(path_frame, text="Целевая папка (базовая):").grid(row=1, column=0, sticky="w", padx=5, pady=2)
        tk.Entry(path_frame, textvariable=self.folder_to, width=55).grid(row=1, column=1, padx=5, pady=2)
        tk.Button(path_frame, text="Обзор...", command=self._browse_to).grid(row=1, column=2, padx=5)

        # Фильтры
        filter_frame = tk.LabelFrame(self.root, text="🔍 Фильтры", padx=10, pady=10)
        filter_frame.pack(fill="x", padx=10, pady=5)

        row = 0
        tk.Label(filter_frame, text="Расширения (через запятую):").grid(row=row, column=0, sticky="w", padx=5, pady=2)
        tk.Entry(filter_frame, textvariable=self.extensions, width=40).grid(row=row, column=1, sticky="w", padx=5, pady=2)
        row += 1

        tk.Label(filter_frame, text="Размер (КБ): от").grid(row=row, column=0, sticky="w", padx=5, pady=2)
        tk.Entry(filter_frame, textvariable=self.min_size, width=10).grid(row=row, column=1, sticky="w", padx=(70,0), pady=2)
        tk.Label(filter_frame, text="до").grid(row=row, column=1, sticky="w", padx=(130,0))
        tk.Entry(filter_frame, textvariable=self.max_size, width=10).grid(row=row, column=1, sticky="w", padx=(160,0), pady=2)
        row += 1

        tk.Label(filter_frame, text="Фильтр по дате:").grid(row=row, column=0, sticky="w", padx=5, pady=2)
        tk.OptionMenu(filter_frame, self.date_mode, "none", "older_than", "newer_than", "range").grid(row=row, column=1, sticky="w", padx=5, pady=2)
        tk.Label(filter_frame, text="дней:").grid(row=row, column=1, sticky="w", padx=(120,0))
        tk.Entry(filter_frame, textvariable=self.date_days, width=6).grid(row=row, column=1, sticky="w", padx=(160,0), pady=2)
        row += 1

        tk.Label(filter_frame, text="Диапазон дат (ГГГГ-ММ-ДД):").grid(row=row, column=0, sticky="w", padx=5, pady=2)
        tk.Entry(filter_frame, textvariable=self.date_from, width=12).grid(row=row, column=1, sticky="w", padx=5, pady=2)
        tk.Label(filter_frame, text="до").grid(row=row, column=1, sticky="w", padx=(100,0))
        tk.Entry(filter_frame, textvariable=self.date_to, width=12).grid(row=row, column=1, sticky="w", padx=(125,0), pady=2)
        row += 1

        tk.Label(filter_frame, text="Исключить папки (через запятую):").grid(row=row, column=0, sticky="w", padx=5, pady=2)
        tk.Entry(filter_frame, textvariable=self.exclude_dirs, width=50).grid(row=row, column=1, sticky="w", padx=5, pady=2)
        row += 1

        tk.Label(filter_frame, text="Количество потоков:").grid(row=row, column=0, sticky="w", padx=5, pady=2)
        tk.Entry(filter_frame, textvariable=self.threads, width=6).grid(row=row, column=1, sticky="w", padx=5, pady=2)
        row += 1

        tk.Checkbutton(filter_frame, text="Сохранять структуру подпапок", variable=self.keep_tree).grid(row=row, column=0, columnspan=3, sticky="w", padx=5, pady=2)
        row += 1
        tk.Checkbutton(filter_frame, text="Использовать дату изменения (иначе создания)", variable=self.use_mtime).grid(row=row, column=0, columnspan=3, sticky="w", padx=5, pady=2)
        row += 1
        tk.Checkbutton(filter_frame, text="OCR для изображений (русский)", variable=self.use_ocr).grid(row=row, column=0, columnspan=3, sticky="w", padx=5, pady=2)
        row += 1
        tk.Checkbutton(filter_frame, text="Автоудаление оригиналов после копирования", variable=self.auto_del).grid(row=row, column=0, columnspan=3, sticky="w", padx=5, pady=2)

        # Классификация
        sort_frame = tk.LabelFrame(self.root, text="🧠 Классификация", padx=10, pady=10)
        sort_frame.pack(fill="x", padx=10, pady=5)

        tk.Label(sort_frame, text="Режим:").grid(row=0, column=0, sticky="w", padx=5, pady=2)
        tk.OptionMenu(sort_frame, self.sort_mode, "none", "by_extension", "by_content", "by_ai").grid(row=0, column=1, sticky="w", padx=5, pady=2)
        tk.Button(sort_frame, text="Настроить правила", command=self._edit_rules).grid(row=1, column=0, columnspan=3, pady=5)

        # Кнопки
        action_frame = tk.Frame(self.root)
        action_frame.pack(fill="x", padx=10, pady=5)

        self.btn_start = tk.Button(action_frame, text="▶ Запуск", command=self._start, width=18, bg="#4CAF50", fg="white")
        self.btn_start.pack(side="left", padx=2)

        self.btn_pause = tk.Button(action_frame, text="⏸ Пауза", command=self._pause, width=12, state="disabled", bg="#FFA500")
        self.btn_pause.pack(side="left", padx=2)

        self.btn_resume = tk.Button(action_frame, text="▶ Продолжить", command=self._resume, width=12, state="disabled", bg="#2196F3", fg="white")
        self.btn_resume.pack(side="left", padx=2)

        self.btn_stop = tk.Button(action_frame, text="⏹ Стоп", command=self._stop, width=12, state="disabled", bg="#f44336", fg="white")
        self.btn_stop.pack(side="left", padx=2)

        self.btn_delete = tk.Button(action_frame, text="🗑 Удалить оригиналы", command=self._delete_originals, width=16, state="disabled", bg="#d32f2f", fg="white")
        self.btn_delete.pack(side="left", padx=2)

        self.btn_clear = tk.Button(action_frame, text="🧹 Очистить лог", command=self._clear_log, width=12)
        self.btn_clear.pack(side="left", padx=2)

        self.btn_save_log = tk.Button(action_frame, text="💾 Сохранить лог", command=self._save_log, width=12)
        self.btn_save_log.pack(side="left", padx=2)

        self.btn_copy_log = tk.Button(action_frame, text="📋 Копировать лог", command=self._copy_log, width=12)
        self.btn_copy_log.pack(side="left", padx=2)

        self.btn_exit = tk.Button(action_frame, text="✖ Выход", command=self._on_close, width=12, bg="#9E9E9E")
        self.btn_exit.pack(side="right", padx=2)

        # Прогресс
        self.progress = ttk.Progressbar(self.root, orient="horizontal", length=980, mode="determinate")
        self.progress.pack(padx=10, pady=5)

        # Лог
        log_frame = tk.LabelFrame(self.root, text="📋 Лог", padx=5, pady=5)
        log_frame.pack(fill="both", expand=True, padx=10, pady=5)

        self.log_text = tk.Text(log_frame, wrap="word", height=15, state="disabled")
        scroll = tk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scroll.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        self.status = tk.Label(self.root, text="Готов", bd=1, relief=tk.SUNKEN, anchor=tk.W)
        self.status.pack(fill="x", padx=10, pady=5)

    def _log(self, msg):
        self.log_text.config(state="normal")
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state="disabled")

    def _set_status(self, text):
        self.status.config(text=text)

    def _browse_from(self):
        path = filedialog.askdirectory(title="Выберите исходную папку")
        if path:
            self.folder_from.set(path)
            if not self.folder_to.get():
                self.folder_to.set(os.path.join(path, "Обработанные"))

    def _browse_to(self):
        path = filedialog.askdirectory(title="Выберите целевую папку")
        if path:
            self.folder_to.set(path)

    def _clear_log(self):
        self.log_text.config(state="normal")
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state="disabled")

    def _save_log(self):
        content = self.log_text.get(1.0, tk.END).strip()
        if not content:
            return
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        fname = f"log_{ts}.txt"
        with open(fname, 'w', encoding='utf-8') as f:
            f.write(content)
        self._log(f"Лог сохранён: {fname}")

    def _copy_log(self):
        content = self.log_text.get(1.0, tk.END).strip()
        if not content:
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(content)
        self._log("Лог скопирован в буфер")

    def _edit_rules(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("Правила классификации")
        dialog.geometry("550x450")

        tk.Label(dialog, text="Правила (тип;папка;copy)").pack(pady=5)
        frame = tk.Frame(dialog)
        frame.pack(fill="both", expand=True, padx=10, pady=10)

        text = tk.Text(frame, height=15)
        scroll = tk.Scrollbar(frame, command=text.yview)
        text.configure(yscrollcommand=scroll.set)
        text.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        for k, (v, _) in self.rules.items():
            text.insert(tk.END, f"{k};{v};copy\n")

        def save():
            new_rules = {}
            for line in text.get(1.0, tk.END).strip().split('\n'):
                if not line.strip():
                    continue
                parts = line.strip().split(';')
                if len(parts) == 3:
                    new_rules[parts[0].strip()] = (parts[1].strip(), parts[2].strip())
            self.rules = new_rules
            self._save_rules()
            self._log("Правила обновлены")
            dialog.destroy()

        tk.Button(dialog, text="Сохранить", command=save).pack(pady=5)
        tk.Button(dialog, text="Закрыть", command=dialog.destroy).pack(pady=5)

    def _pause(self):
        if self.is_running and not self.is_paused:
            self.is_paused = True
            self.btn_pause.config(state="disabled")
            self.btn_resume.config(state="normal")
            self._set_status("Пауза")
            self._log("Пауза")

    def _resume(self):
        if self.is_running and self.is_paused:
            self.is_paused = False
            self.btn_pause.config(state="normal")
            self.btn_resume.config(state="disabled")
            self._set_status("Продолжение...")
            self._log("Продолжение")

    def _stop(self):
        if self.is_running:
            self.stop_flag = True
            self._log("Остановка...")

    def _on_close(self):
        if self.is_running:
            if messagebox.askyesno("Выход", "Идёт обработка. Прервать?"):
                self.stop_flag = True
                self.root.after(500, self.root.destroy)
        else:
            self.root.destroy()

    def _start(self):
        src = self.folder_from.get().strip()
        dst = self.folder_to.get().strip()
        if not src or not dst or src == dst:
            messagebox.showerror("Ошибка", "Проверьте пути.")
            return

        self.btn_start.config(state="disabled")
        self.btn_pause.config(state="normal")
        self.btn_stop.config(state="normal")
        self.btn_delete.config(state="disabled")
        self.is_running = True
        self.is_paused = False
        self.stop_flag = False
        self.is_done = False
        self.copied_files = []
        self.copied_count = 0
        self.progress["value"] = 0

        self._log("Запуск...")
        threading.Thread(target=self._run, args=(src, dst), daemon=True).start()

    def _run(self, src, dst):
        try:
            exts = [e.strip().lower() for e in self.extensions.get().split(',') if e.strip()]
            if not exts:
                self._log("Нет расширений")
                return

            exclude = [f.strip().lower() for f in self.exclude_dirs.get().split(',') if f.strip()]

            self._log("Сканирование...")
            files = []
            for root, dirs, items in os.walk(src):
                if self.stop_flag:
                    break
                try:
                    if any(excl in root.lower() for excl in exclude):
                        continue
                    if os.path.abspath(root).startswith(os.path.abspath(dst)):
                        continue
                    for item in items:
                        if self.stop_flag:
                            break
                        try:
                            path = os.path.join(root, item)
                            if not os.path.isfile(path):
                                continue
                            ext = os.path.splitext(item)[1][1:].lower()
                            if ext not in exts:
                                continue
                            size = os.path.getsize(path) / 1024
                            min_s = self.min_size.get().strip()
                            max_s = self.max_size.get().strip()
                            if min_s and size < float(min_s):
                                continue
                            if max_s and size > float(max_s):
                                continue
                            if self.use_mtime.get():
                                ftime = os.path.getmtime(path)
                            else:
                                ftime = os.path.getctime(path)
                            fdate = datetime.fromtimestamp(ftime)
                            mode = self.date_mode.get()
                            if mode == "older_than":
                                days = int(self.date_days.get() or 0)
                                cutoff = datetime.now() - timedelta(days=days)
                                if fdate > cutoff:
                                    continue
                            elif mode == "newer_than":
                                days = int(self.date_days.get() or 0)
                                cutoff = datetime.now() - timedelta(days=days)
                                if fdate < cutoff:
                                    continue
                            elif mode == "range":
                                from_str = self.date_from.get().strip()
                                to_str = self.date_to.get().strip()
                                if from_str:
                                    try:
                                        from_date = datetime.strptime(from_str, "%Y-%m-%d")
                                        if fdate < from_date:
                                            continue
                                    except:
                                        pass
                                if to_str:
                                    try:
                                        to_date = datetime.strptime(to_str, "%Y-%m-%d") + timedelta(days=1) - timedelta(seconds=1)
                                        if fdate > to_date:
                                            continue
                                    except:
                                        pass
                            files.append(path)
                        except Exception as e:
                            self._log(f"Пропущен: {item} ({e})")
                except Exception as e:
                    self._log(f"Пропущена папка: {root} ({e})")

            if self.stop_flag:
                self._log("Остановлено")
                return

            self.total_files = len(files)
            if not self.total_files:
                self._log("Нет подходящих файлов")
                return

            self._log(f"Найдено: {self.total_files}")
            self.progress["maximum"] = self.total_files

            try:
                threads = max(1, min(16, int(self.threads.get().strip() or 4)))
            except:
                threads = 4
            self._log(f"Потоков: {threads}")

            with ThreadPoolExecutor(max_workers=threads) as executor:
                futures = []
                for path in files:
                    if self.stop_flag:
                        break
                    futures.append(executor.submit(self._copy_one, path, src, dst))

                for future in as_completed(futures):
                    if self.stop_flag:
                        break
                    while self.is_paused:
                        time.sleep(0.2)
                        if self.stop_flag:
                            break
                    self.copied_count += 1
                    self.progress["value"] = self.copied_count

            if self.stop_flag:
                self._log("Остановлено")
                return

            self.is_done = True
            copied = len(self.copied_files)
            self._log(f"Готово. Скопировано: {copied}")
            self._set_status(f"Готово ({copied})")
            if self.copied_files:
                self.btn_delete.config(state="normal")

            if self.auto_del.get() and self.copied_files:
                self._log("Автоудаление...")
                self._delete_originals()

        except Exception as e:
            self._log(f"Ошибка: {e}")
        finally:
            self.is_running = False
            self.btn_start.config(state="normal")
            self.btn_pause.config(state="disabled")
            self.btn_resume.config(state="disabled")
            self.btn_stop.config(state="disabled")

    def _copy_one(self, path, src, dst):
        if self.stop_flag:
            return

        ftype = self._classify(path) or 'прочее'
        folder, _ = self.rules.get(ftype, ('Прочее', 'copy'))

        rel = os.path.relpath(path, src)
        dest_dir = os.path.join(dst, folder)
        if self.keep_tree.get():
            dest_path = os.path.join(dest_dir, rel)
        else:
            dest_path = os.path.join(dest_dir, os.path.basename(path))
            base, ext = os.path.splitext(dest_path)
            cnt = 1
            while os.path.exists(dest_path):
                dest_path = f"{base}_{cnt}{ext}"
                cnt += 1

        os.makedirs(os.path.dirname(dest_path), exist_ok=True)
        shutil.copy2(path, dest_path)
        self.copied_files.append(path)
        self._log(f"Скопирован: {os.path.basename(path)} -> {folder} [{ftype}]")

    def _classify(self, path):
        mode = self.sort_mode.get()
        if mode == "none":
            return None
        if mode in ("by_extension", "by_content", "by_ai"):
            return self._classify_by_content(path)
        return None

    def _classify_by_content(self, path):
        ext = os.path.splitext(path)[1][1:].lower()
        mime = self._get_mime(path)

        if mime and 'pdf' in mime:
            return self._classify_pdf(path)
        elif mime and 'word' in mime or ext in ['docx', 'doc']:
            return self._classify_docx(path)
        elif mime and 'text' in mime or ext in ['txt']:
            return self._classify_text(path)
        elif mime and 'image' in mime or ext in ['jpg', 'jpeg', 'png', 'bmp', 'gif']:
            return self._classify_image(path)
        else:
            if ext in ['pdf']:
                return self._classify_pdf(path)
            elif ext in ['docx', 'doc']:
                return self._classify_docx(path)
            elif ext in ['txt']:
                return self._classify_text(path)
            else:
                return 'прочее'

    def _get_mime(self, path):
        try:
            if HAS_MAGIC:
                return magic.from_file(path, mime=True)
        except:
            pass
        return None

    def _classify_pdf(self, path):
        try:
            if HAS_PYPDF2:
                with open(path, 'rb') as f:
                    reader = PyPDF2.PdfReader(f)
                    if len(reader.pages) == 0:
                        return 'прочее'
                    text = ''
                    for page in reader.pages:
                        t = page.extract_text()
                        if t:
                            text += t + ' '
                    if text.strip():
                        return self._analyze(text)
                    else:
                        return 'скан_документа'
            else:
                return 'pdf_документ'
        except:
            return 'прочее'

    def _classify_docx(self, path):
        try:
            if HAS_DOCX:
                doc = docx.Document(path)
                text = '\n'.join([p.text for p in doc.paragraphs])
                if text.strip():
                    return self._analyze(text)
                else:
                    return 'документ_без_категории'
            else:
                return 'документ_word'
        except:
            return 'прочее'

    def _classify_text(self, path):
        try:
            with open(path, 'r', encoding='utf-8', errors='ignore') as f:
                text = f.read()
                if text.strip():
                    return self._analyze(text)
                else:
                    return 'текстовый_файл'
        except:
            return 'текстовый_файл'

    def _classify_image(self, path):
        name = os.path.basename(path).lower()
        if any(w in name for w in ['car', 'auto', 'машина', 'авто', 'vehicle']):
            return 'фото_машины'
        if any(w in name for w in ['family', 'семья']):
            return 'семейное_фото'

        if self.use_ocr.get() and HAS_OCR:
            try:
                img = Image.open(path)
                text = pytesseract.image_to_string(img, lang='rus')
                if text.strip():
                    result = self._analyze(text)
                    if result not in ('документ_без_категории', 'прочее'):
                        return result
                    else:
                        return 'скан_документа'
                else:
                    return 'изображение'
            except:
                return 'изображение'
        else:
            return 'изображение'

    def _analyze(self, text):
        text = text.lower()
        keywords = {
            'договор_перевозки': ['договор перевозки', 'перевозчик', 'заказчик', 'груз', 'транспортная услуга', 'экспедитор'],
            'договор_аренды': ['аренда', 'арендодатель', 'арендатор', 'помещение', 'срок аренды'],
            'паспорт_гражданина': ['паспорт', 'серия', 'номер', 'выдан', 'код подразделения'],
            'паспорт_ТС': ['паспорт транспортного средства', 'птс', 'номер кузова', 'год выпуска'],
            'доверенность': ['доверенность', 'доверенность на получение', 'м-2', 'представитель'],
            'счёт_фактура': ['счёт-фактура', 'счет-фактура', 'ндс', 'продавец', 'покупатель'],
            'акт_сверки': ['акт сверки', 'акт сверки взаимных расчётов', 'сальдо', 'задолженность'],
            'транспортная_накладная': ['транспортная накладная', 'тн', 'ттн', 'грузоотправитель', 'грузополучатель'],
            'коммерческое_предложение': ['коммерческое предложение', 'кп', 'цена', 'условия поставки', 'стоимость'],
            'спецификация': ['спецификация', 'номенклатура', 'артикул', 'количество', 'вес'],
            'реестр': ['реестр', 'регистр', 'список', 'перечень', 'таблица'],
            'инструкция': ['инструкция', 'руководство', 'памятка', 'порядок действий'],
            'техническое_задание': ['техническое задание', 'тз', 'требования', 'объём работ']
        }
        for ftype, words in keywords.items():
            if any(w in text for w in words):
                return ftype
        return 'документ_без_категории'

    def _delete_originals(self):
        if not self.copied_files:
            return
        if not messagebox.askyesno("Удалить", f"Удалить {len(self.copied_files)} оригиналов?"):
            return
        deleted = 0
        for path in self.copied_files:
            try:
                os.remove(path)
                deleted += 1
                self._log(f"Удалён: {path}")
            except Exception as e:
                self._log(f"Ошибка удаления: {path} ({e})")
        self._log(f"Удалено: {deleted}")
        self.btn_delete.config(state="disabled")
        self.copied_files = []


if __name__ == "__main__":
    root = tk.Tk()
    app = FileSorter(root)
    root.mainloop()
