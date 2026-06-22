import os
import sys
import winreg
import time
import threading
import queue
import tkinter as tk

import customtkinter as ctk
from tkinter import filedialog, messagebox

import pythoncom
import win32com.client


# === ЦВЕТОВАЯ СХЕМА (сиренево-лиловая) ===
COLOR_BG = "#E8E0F0"
COLOR_FRAME = "#DDD0E8"
COLOR_CARD = "#F5F0FA"
COLOR_PRIMARY = "#7B5EA7"
COLOR_PRIMARY_HOVER = "#6A4E96"
COLOR_TEXT = "#3D2B4F"
COLOR_TEXT_MUTED = "#6B5B7D"
COLOR_SUCCESS = "#2E8B57"
COLOR_WARNING = "#D2691E"
COLOR_ERROR = "#C62828"
COLOR_INFO = "#1565C0"


class CdwToPdfApp:
    def __init__(self, root):
        self.root = root
        self.root.title("КОМПАС-3D: CDW → PDF")
        self.root.geometry("850x950")
        self.root.minsize(850, 950)
        self.root.configure(fg_color=COLOR_BG)
        
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")
        
        self.center_window()
        self.queue = queue.Queue()
        self.stop_flag = threading.Event()
        self.worker_thread = None
        
        self.build_ui()
        self.process_queue()
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        
        # Запуск проверки наличия КОМПАС-3D с задержкой (после отрисовки интерфейса)
        self.root.after(100, self.check_startup_kompas)
    
    def center_window(self):
        self.root.update_idletasks()
        w, h = 850, 950
        x = (self.root.winfo_screenwidth() // 2) - (w // 2)
        y = (self.root.winfo_screenheight() // 2) - (h // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    def check_kompas_installed(self):
        """Проверяет наличие КОМПАС-3D в реестре Windows или наличие dll-конвертера."""
        # 1. Поиск COM-класса КОМПАС-3D в реестре
        for root_key in [winreg.HKEY_CLASSES_ROOT, winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER]:
            for subkey in [r"KOMPAS.Application.7", r"KOMPAS.Application.5", r"SOFTWARE\ASCON\KOMPAS-3D"]:
                try:
                    with winreg.OpenKey(root_key, subkey, 0, winreg.KEY_READ) as _:
                        return True
                except OSError:
                    pass
        
        # 2. Поиск по путям к конвертеру Pdf2d.dll
        if self.get_pdf_converter_path():
            return True
            
        return False

    def check_startup_kompas(self):
        """Выполняет проверку КОМПАС-3D после прорисовки основного окна."""
        if not self.check_kompas_installed():
            self.log("Критическая ошибка: КОМПАС-3D или библиотека Pdf2d.dll не обнаружены в системе.", "error")
            messagebox.showerror(
                "Критическая ошибка: КОМПАС-3D не найден",
                "На этом компьютере не обнаружена установленная система КОМПАС-3D "
                "или библиотека конвертации Pdf2d.dll.\n\n"
                "Работа приложения будет завершена во избежание ошибок."
            )
            sys.exit(0)
    
    def build_ui(self):
        # === ЗАГОЛОВОК ===
        header = ctk.CTkFrame(self.root, fg_color=COLOR_PRIMARY, corner_radius=0, height=60)
        header.pack(fill="x")
        header.pack_propagate(False)
        
        ctk.CTkLabel(header, text="КОНВЕРТЕР CDW → PDF", 
                     font=("Segoe UI", 18, "bold"), text_color="white").pack(pady=15)
        
        # === ОСНОВНОЕ СОДЕРЖИМОЕ ===
        main_frame = ctk.CTkFrame(self.root, fg_color=COLOR_BG)
        main_frame.pack(fill="both", expand=True, padx=20, pady=15)
        
        # --- Выбор папки ---
        folder_frame = ctk.CTkFrame(main_frame, fg_color=COLOR_CARD, corner_radius=12)
        folder_frame.pack(fill="x", pady=(0, 15))
        
        ctk.CTkLabel(folder_frame, text="📁 Папка с чертежами", 
                     font=("Segoe UI", 12, "bold"), text_color=COLOR_TEXT).pack(anchor="w", padx=15, pady=(12, 5))
        
        path_row = ctk.CTkFrame(folder_frame, fg_color="transparent")
        path_row.pack(fill="x", padx=15, pady=(0, 12))
        
        self.path_var = ctk.StringVar()
        self.entry_path = ctk.CTkEntry(path_row, textvariable=self.path_var,
                                       font=("Consolas", 12), height=38,
                                       fg_color="white", text_color=COLOR_TEXT,
                                       border_color=COLOR_PRIMARY, border_width=2,
                                       corner_radius=8)
        self.entry_path.pack(side="left", fill="x", expand=True, padx=(0, 10))
        
        self.btn_browse = ctk.CTkButton(path_row, text="Обзор...", width=100, height=38,
                                          font=("Segoe UI", 12),
                                          fg_color=COLOR_PRIMARY, hover_color=COLOR_PRIMARY_HOVER,
                                          text_color="white", corner_radius=8,
                                          command=self.browse_folder)
        self.btn_browse.pack(side="right")
           
        # --- Переключатель "Включая подпапки" ---
        self.subfolders_var = ctk.BooleanVar(value=True)
        self.chk_subfolders = ctk.CTkSwitch(main_frame, text="Включая подпапки",
                                             variable=self.subfolders_var,
                                             onvalue=True, offvalue=False,
                                             font=("Segoe UI", 11),
                                             fg_color=COLOR_FRAME,
                                             progress_color=COLOR_PRIMARY,
                                             text_color=COLOR_TEXT,
                                             command=self.on_subfolder_toggle)
        self.chk_subfolders.pack(anchor="w", pady=(0, 10))

        # --- Кнопки управления ---
        ctrl_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
        ctrl_frame.pack(fill="x", pady=(0, 15))
        
        self.btn_start = ctk.CTkButton(ctrl_frame, text="▶  Начать конвертацию",
                                       width=200, height=44,
                                       font=("Segoe UI", 13, "bold"),
                                       fg_color=COLOR_PRIMARY, hover_color=COLOR_PRIMARY_HOVER,
                                       text_color="white", corner_radius=10,
                                       command=self.start_conversion)
        self.btn_start.pack(side="left", padx=(0, 10))
        
        self.btn_stop = ctk.CTkButton(ctrl_frame, text="⏹  Остановить",
                                      width=140, height=44,
                                      font=("Segoe UI", 13),
                                      fg_color=COLOR_ERROR, hover_color="#9A3A3A",
                                      text_color="white", corner_radius=10,
                                      state="disabled", command=self.stop_conversion)
        self.btn_stop.pack(side="left")
        
        # --- Статус ---
        status_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
        status_frame.pack(fill="x", pady=(0, 10))
        
        self.status_var = ctk.StringVar(value="Готово к работе")
        self.lbl_status = ctk.CTkLabel(status_frame, textvariable=self.status_var,
                                       font=("Segoe UI", 12), text_color=COLOR_TEXT_MUTED)
        self.lbl_status.pack(side="left")
        
        self.lbl_count = ctk.CTkLabel(status_frame, text="Найдено: 0",
                                      font=("Segoe UI", 12, "bold"), text_color=COLOR_PRIMARY)
        self.lbl_count.pack(side="right")
        
        # --- Прогресс-бар ---
        self.progress = ctk.CTkProgressBar(main_frame, height=14, corner_radius=7,
                                            fg_color=COLOR_FRAME, progress_color=COLOR_PRIMARY)
        self.progress.pack(fill="x", pady=(0, 15))
        self.progress.set(0)
        
        # --- Лог (журнал) ---
        log_frame = ctk.CTkFrame(main_frame, fg_color=COLOR_CARD, corner_radius=12)
        log_frame.pack(fill="both", expand=True, pady=(0, 10))
        log_frame.configure(height=20)
        

        ctk.CTkLabel(log_frame, text="📋 Журнал работы", 
                    font=("Segoe UI", 12, "bold"), text_color=COLOR_TEXT).pack(anchor="w", padx=15, pady=(10, 5))
        
        # Используем обычный tk.Text для поддержки цветных тегов
        inner_frame = ctk.CTkFrame(log_frame, fg_color="#1E1E2E", corner_radius=8)
        inner_frame.pack(fill="both", expand=True, padx=15, pady=(0, 10))
        
        self.txt_log = tk.Text(inner_frame, font=("Consolas", 11),
                               bg="#1E1E2E", fg="#D4D4E8",
                               relief="flat", wrap="word",
                               padx=10, pady=10,
                               highlightthickness=0, borderwidth=0)
        scrollbar = ctk.CTkScrollbar(inner_frame, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=scrollbar.set)
        
        self.txt_log.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Теги для цветов
        self.txt_log.tag_config("success", foreground="#4EC9B0")
        self.txt_log.tag_config("error", foreground="#F44747")
        self.txt_log.tag_config("warning", foreground="#CE9178")
        self.txt_log.tag_config("info", foreground="#569CD6")
        self.txt_log.tag_config("file", foreground="#DCDCAA")
        self.txt_log.tag_config("done", foreground="#4EC9B0", font=("Consolas", 11, "bold"))
        
        self.txt_log.configure(state="disabled")
        
        # === ПОДВАЛ (авторство) — В КОНЦЕ, ПОСЛЕ main_frame ===
        footer = ctk.CTkFrame(self.root, fg_color=COLOR_PRIMARY, corner_radius=0, height=50)
        footer.pack(fill="x")
        footer.pack_propagate(False)
        
        ctk.CTkLabel(footer, text="👩‍💻 Разработано: Кравцова Д. А.", 
                    font=("Segoe UI", 12, "bold"), text_color="white").pack(pady=12)
        
    def browse_folder(self):
        folder = filedialog.askdirectory(title="Выберите папку с чертежами CDW")
        if folder:
            self.path_var.set(folder)
            count = self.count_cdw_files(folder)
            self.lbl_count.configure(text=f"Найдено: {count}")
            self.log("Выбрана папка: " + folder, "info")
            self.log(f"Найдено чертежей: {count}", "info")
    
    def count_cdw_files(self, folder):
        """Подсчитывает количество чертежей .cdw в выбранной директории."""
        if not os.path.exists(folder):
            return 0
        if self.subfolders_var.get():
            return sum(
                1 for root, _, files in os.walk(folder)
                for f in files if f.lower().endswith('.cdw')
            )
        else:
            try:
                return sum(1 for f in os.listdir(folder) if f.lower().endswith('.cdw'))
            except OSError:
                return 0

    def on_subfolder_toggle(self):
        folder = self.path_var.get().strip()
        if folder and os.path.exists(folder):
            count = self.count_cdw_files(folder)
            self.lbl_count.configure(text=f"Найдено: {count}")    

    def log(self, message, level="normal"):
        prefixes = {
            "success": "✅ ",
            "error": "❌ ",
            "warning": "⚠️ ",
            "info": "ℹ️ ",
            "file": "📄 ",
            "done": "🎉 "
        }
        prefix = prefixes.get(level, "")
        
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", prefix + message + "\n", level)
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")
    
    def start_conversion(self):
        """Запускает процесс конвертации чертежей в фоновом потоке."""
        folder = self.path_var.get().strip()
        if not folder:
            messagebox.showwarning("Внимание", "Сначала выберите папку с чертежами!")
            return
        if not os.path.exists(folder):
            messagebox.showerror("Ошибка", "Указанная папка не существует!")
            return

        self.stop_flag.clear()
        self.btn_start.configure(state="disabled", fg_color="#9A8AB0")
        self.btn_browse.configure(state="disabled", fg_color="#9A8AB0")
        self.btn_stop.configure(state="normal", fg_color=COLOR_ERROR)
        self.progress.set(0)
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0", "end")
        self.txt_log.configure(state="disabled")
        
        self.worker_thread = threading.Thread(target=self.worker, args=(folder,), daemon=True)
        self.worker_thread.start()
    
    def stop_conversion(self):
        self.stop_flag.set()
        self.log("Остановка по запросу пользователя...", "warning")
        self.btn_stop.configure(state="disabled", fg_color="#9A3A3A")
    
    def worker(self, folder):
        """Фоновый поток для выполнения конвертации чертежей."""
        pythoncom.CoInitialize()
        app = None
        was_running = False
        try:
            self.queue.put(("log", "Подключение к КОМПАС-3D...", "info"))
            
            try:
                app = win32com.client.Dispatch("KOMPAS.Application.7")
                was_running = app.Visible
                if not was_running:
                    app.Visible = False
                self.queue.put(("log", "КОМПАС-3D успешно подключен", "success"))
            except Exception as e:
                self.queue.put(("log", f"Ошибка подключения к КОМПАС-3D: {e}", "error"))
                self.queue.put(("log", "Убедитесь, что КОМПАС-3D установлен и разрядность Python совпадает (обычно 64-bit)", "warning"))
                self.queue.put(("done", 0, 0, True))
                return
            
            converter_path = self.get_pdf_converter_path()
            if not converter_path:
                self.queue.put(("log", "Ошибка: файл Pdf2d.dll не найден. Установите встроенный конвертер PDF в КОМПАС-3D.", "error"))
                self.queue.put(("done", 0, 0, True))
                return
            
            self.queue.put(("log", f"Используется конвертер: {os.path.basename(converter_path)}", "success"))
            
            try:
                converter = app.Converter(converter_path)
                # Запрашиваем параметры конвертера для проверки его инициализации
                _ = converter.ConverterParameters(0)
                self.queue.put(("log", "Параметры конвертера успешно получены", "success"))
            except Exception as e:
                self.queue.put(("log", f"Ошибка инициализации конвертера: {e}", "error"))
                self.queue.put(("done", 0, 0, True))
                return
            
            # Поиск чертежей
            if self.subfolders_var.get():
                cdw_files = []
                for root, _, files in os.walk(folder):
                    cdw_files.extend(os.path.join(root, f) for f in files if f.lower().endswith('.cdw'))
            else:
                cdw_files = [os.path.join(folder, f) for f in os.listdir(folder) if f.lower().endswith('.cdw')]
            
            total = len(cdw_files)
            if total == 0:
                self.queue.put(("log", "Чертежи CDW в указанной директории не найдены.", "warning"))
                self.queue.put(("done", 0, 0, False))
                return
            
            self.queue.put(("log", f"Найдено чертежей для обработки: {total}", "info"))
            self.queue.put(("total", total))
            
            success = 0
            failed = 0
            
            for i, cdw_path in enumerate(cdw_files, 1):
                if self.stop_flag.is_set():
                    self.queue.put(("log", "Конвертация прервана пользователем.", "warning"))
                    self.queue.put(("done", success, failed, False))
                    return
                   
                base, _ = os.path.splitext(cdw_path)
                pdf_path = base + '.pdf'
                rel_path = os.path.relpath(cdw_path, folder)
                
                self.queue.put(("log", f"[{i}/{total}] Обработка: {rel_path}", "file"))
                self.queue.put(("progress", i, total))
                
                # Удаление старого PDF-файла перед перезаписью во избежание конфликтов блокировки
                if os.path.exists(pdf_path):
                    try:
                        os.remove(pdf_path)
                        self.queue.put(("log", "   Предыдущий файл PDF успешно удален перед перезаписью", "warning"))
                    except Exception as e:
                        self.queue.put(("log", f"   Не удалось удалить предыдущий PDF ({e}). Пропуск.", "warning"))
                        failed += 1
                        continue
                
                try:
                    # Метод Convert возвращает 1 при успехе
                    result = converter.Convert(cdw_path, pdf_path, 0, False)
                    if result == 1:
                        self.queue.put(("log", "   Успешно сохранен в PDF", "success"))
                        success += 1
                    else:
                        self.queue.put(("log", f"   Ошибка конвертера (код возврата: {result})", "error"))
                        failed += 1
                except Exception as e:
                    self.queue.put(("log", f"   Критическая ошибка при конвертации: {e}", "error"))
                    failed += 1
                
                time.sleep(0.2)
            
            self.queue.put(("log", f"\nОбработка завершена! Успешно: {success}, Ошибок: {failed}", "done"))
            self.queue.put(("done", success, failed, False))
            
        except Exception as e:
            self.queue.put(("log", f"Критическое исключение в рабочем потоке: {e}", "error"))
            self.queue.put(("done", 0, 0, True))
        finally:
            # Очищаем COM-процесс КОМПАС-3D, если он запускался фоном
            if app and not was_running:
                try:
                    app.Quit()
                    self.queue.put(("log", "Фоновый процесс КОМПАС-3D закрыт.", "info"))
                except:
                    pass
            pythoncom.CoUninitialize()
    
    def get_pdf_converter_path(self):
        """Ищет путь к Pdf2d.dll в реестре Windows и в стандартных папках установки."""
        for flag in [winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY, 0]:
            try:
                key = winreg.OpenKey(
                    winreg.HKEY_LOCAL_MACHINE,
                    r"SOFTWARE\ASCON\KOMPAS-3D\Converters\Pdf2d",
                    0, winreg.KEY_READ | flag
                )
                path, _ = winreg.QueryValueEx(key, "path")
                winreg.CloseKey(key)
                if os.path.exists(path):
                    return path
            except OSError:
                pass
        
        # Сканируем стандартные папки установки для версий от v24 до v16 в 64/32-битных Program Files
        program_folders = [
            os.environ.get("ProgramFiles", r"C:\Program Files"),
            os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
        ]
        for program_files in program_folders:
            if not program_files:
                continue
            for ver_num in range(24, 15, -1):
                path = os.path.join(program_files, f"ASCON\\KOMPAS-3D v{ver_num}\\Bin\\Pdf2d.dll")
                if os.path.exists(path):
                    return path
        return None
    
    def process_queue(self):
        try:
            while True:
                msg = self.queue.get_nowait()
                msg_type = msg[0]
                
                if msg_type == "log":
                    _, text, level = msg
                    self.log(text, level)
                
                elif msg_type == "progress":
                    _, current, total = msg
                    self.progress.set(current / total if total > 0 else 0)
                    self.status_var.set(f"Обработано: {current} из {total}")
                
                elif msg_type == "total":
                    _, total = msg
                    self.progress.set(0)
                
                elif msg_type == "done":
                    _, success, failed, error = msg
                    self.btn_start.configure(state="normal", fg_color=COLOR_PRIMARY)
                    self.btn_browse.configure(state="normal", fg_color=COLOR_PRIMARY)
                    self.btn_stop.configure(state="disabled", fg_color=COLOR_ERROR)
                    
                    if error:
                        self.status_var.set("❌ Ошибка подключения")
                    elif self.stop_flag.is_set():
                        self.status_var.set(f"⏹ Остановлено. Успешно: {success}, Ошибок: {failed}")
                        messagebox.showwarning("Остановлено", f"Конвертация прервана.\nУспешно: {success}, Ошибок: {failed}")
                    elif failed == 0:
                        self.status_var.set("✅ Все файлы сконвертированы!")
                        messagebox.showinfo("Готово", f"Все файлы успешно сконвертированы!\nВсего: {success}")
                    else:
                        self.status_var.set(f"Готово! Успешно: {success}, Ошибок: {failed}")
                        messagebox.showwarning("Готово", f"Успешно: {success}\nОшибок: {failed}")


        except queue.Empty:
            pass
        
        self.root.after(100, self.process_queue)
    
    def on_closing(self):
        if self.worker_thread and self.worker_thread.is_alive():
            if messagebox.askyesno("Подтверждение", "Конвертация идёт. Остановить и выйти?"):
                self.stop_flag.set()
                self.root.after(500, self.force_close)
            return
        self.root.destroy()
    
    def force_close(self):
        self.root.destroy()


if __name__ == "__main__":
    root = ctk.CTk()
    app = CdwToPdfApp(root)
    root.mainloop()
