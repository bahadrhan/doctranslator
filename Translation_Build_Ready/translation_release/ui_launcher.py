import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
import os
import threading
import queue
from pathlib import Path
import sys

try:
    from .translation_ui_full import run_translation_process
    from .character_counter import CharacterCounter
    from .api_key_provider import APIKeyProvider
    from .TranslationLogger import TranslationLogger
    from .cleanup_manager import CleanupManager
except ImportError:
    from translation_ui_full import run_translation_process
    from character_counter import CharacterCounter
    from api_key_provider import APIKeyProvider
    from TranslationLogger import TranslationLogger
    from cleanup_manager import CleanupManager

LOGO_PATH = str(Path(__file__).with_name("assets") / "app_logo.png")



class DarkSoftTheme:
    """
    Dark theme with soft, modern colors and clear hierarchy.
    Adjust ACCENT to rebrand; keep saturation low for a calm look.
    """
    ACCENT = "#7C9CFF"   # soft cornflower-ish blue
    BG0    = "#0E1116"   # app background (very dark slate)
    BG1    = "#131823"   # header gradient start
    BG2    = "#171D2A"   # header gradient end
    SURF   = "#141925"   # surface default
    CARD   = "#1A202E"   # cards
    TEXT   = "#E7ECF3"   # primary text
    SUBTX  = "#A6B0BE"   # secondary text
    BRDR   = "#222A39"   # subtle borders
    TROUGH = "#0F1420"   # progress trough / recessed

    def __init__(self, style: ttk.Style):
        self.s = style
        try:
            self.s.theme_use("clam")
        except Exception:
            pass
        base_font = ("Segoe UI", 10)
        self.s.configure(".", font=base_font, background=self.SURF, foreground=self.TEXT)

       
        self.s.configure("App.TFrame", background=self.SURF)
        self.s.configure("Header.TFrame", background=self.BG1)
        self.s.configure("Card.TFrame", background=self.CARD, bordercolor=self.BRDR, relief="flat")

      
        self.s.configure("TLabel", background=self.SURF, foreground=self.TEXT)
        self.s.configure("Help.TLabel", background=self.SURF, foreground=self.SUBTX)
        self.s.configure("Card.TLabel", background=self.CARD, foreground=self.TEXT)
        self.s.configure("HeaderTitle.TLabel", background=self.BG1, foreground="#FFFFFF",
                         font=("Segoe UI", 18, "bold"))
        self.s.configure("Subheader.TLabel", background=self.BG1, foreground="#C7D0DD")

        
        self.s.configure("TLabelframe", background=self.CARD, bordercolor=self.BRDR, relief="flat")
        self.s.configure("TLabelframe.Label", background=self.CARD, foreground=self.SUBTX,
                         font=("Segoe UI", 10, "bold"))

        
        self.s.configure("TButton",
                         padding=(12, 8),
                         relief="flat",
                         background=self.SURF,
                         foreground=self.TEXT,
                         bordercolor=self.BRDR)
        self.s.map("TButton",
                   background=[("active", self._shade(self.SURF, 0.06))],
                   relief=[("pressed", "sunken")],
                   foreground=[("disabled", self.SUBTX)])

        self.s.configure("Primary.TButton",
                         padding=(12, 10),
                         background=self.ACCENT,
                         foreground="#0B1220")
        self.s.map("Primary.TButton",
                   background=[("active", self._shade(self.ACCENT, -0.07))])

        self.s.configure("Accent.TButton",
                         background=self._shade(self.ACCENT, 0.08),
                         foreground="#0B1220")
        self.s.map("Accent.TButton",
                   background=[("active", self._shade(self.ACCENT, -0.05))])

       
        self.s.configure("TCombobox",
                         fieldbackground=self.SURF,
                         background=self.SURF,
                         bordercolor=self.BRDR,
                         lightcolor=self.BRDR,
                         darkcolor=self.BRDR,
                         arrowcolor=self.SUBTX,
                         foreground=self.TEXT)
        self.s.map("TCombobox",
                   fieldbackground=[("readonly", self.SURF)])
        self.s.configure(
                    "Path.TEntry",
                    fieldbackground=self.SURF,
                    foreground=self.TEXT,
                )
        self.s.map(
                    "Path.TEntry",
                    fieldbackground=[("readonly", self.SURF), ("disabled", self.SURF)],
                    foreground=[("disabled", self.SUBTX)],
                )
        
        self.s.configure("App.Horizontal.TProgressbar",
                         troughcolor=self.TROUGH,
                         background=self.ACCENT,
                         lightcolor=self.ACCENT,
                         darkcolor=self.ACCENT,
                         bordercolor=self.TROUGH,
                         thickness=12)
        
       
        self.s.configure("Status.TLabel", background=self.CARD, foreground=self.ACCENT)

    @staticmethod
    def _shade(hex_color, pct):
        
        hex_color = hex_color.lstrip("#")
        r, g, b = [int(hex_color[i:i+2], 16) for i in (0, 2, 4)]
        clamp = lambda x: max(0, min(255, x))
        r = clamp(int(r * (1 + pct)))
        g = clamp(int(g * (1 + pct)))
        b = clamp(int(b * (1 + pct)))
        return f"#{r:02x}{g:02x}{b:02x}"


class TranslatorUI:
    def __init__(self, master):
        self.master = master
        master.title("Document Translator")
        if sys.platform.startswith("win"):
            try:
                import ctypes
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Document.Translator")
            except Exception:
                pass

     
        self._icon_img = None  
        try:
            icon_ico = Path(__file__).with_name("assets") / "app_logo.ico"
            icon_png = Path(__file__).with_name("assets") / "app_logo.png"
            if icon_ico.exists():
                master.iconbitmap(default=str(icon_ico))
            elif icon_png.exists():
                self._icon_img = tk.PhotoImage(file=str(icon_png))
                master.iconphoto(True, self._icon_img)
        except Exception as _e:
          
            pass
   
        self.style = ttk.Style()
        self.theme = DarkSoftTheme(self.style)
        master.configure(background=self.theme.SURF)

       
        master.grid_columnconfigure(0, weight=1)
        master.grid_rowconfigure(2, weight=1)

   
        self.file_type = tk.StringVar(value="auto")
        self.language_var = tk.StringVar()
        self.input_files = []
        self.output_folder = ""
        self.glossary_mode = tk.StringVar(value="Technical")
        self.api_key_provider = APIKeyProvider
        self.translation_stopped = False
        self.stop_event = threading.Event()  # For signaling stop to pipeline

    
        header = ttk.Frame(master, style="Header.TFrame")
        header.grid(row=0, column=0, sticky="nsew")
        header.grid_columnconfigure(1, weight=1)

        self.logo_img = None
        try:
            self.logo_img = tk.PhotoImage(file=LOGO_PATH)
            ttk.Label(header, image=self.logo_img, background=self.theme.BG1).grid(
                row=0, column=0, rowspan=2, padx=12, pady=12
            )
        except Exception:
            pass

        ttk.Label(header, text="Document Translator", style="HeaderTitle.TLabel").grid(
            row=0, column=1, sticky="w", padx=6, pady=(12, 0)
        )
        ttk.Label(
            header,
            text="docx, docm, json document translator",
            style="Subheader.TLabel",
        ).grid(row=1, column=1, sticky="w", padx=6, pady=(0, 12))

        
        main = ttk.Frame(master, style="App.TFrame")
        main.grid(row=2, column=0, sticky="nsew", padx=16, pady=16)
        main.grid_columnconfigure(0, weight=1, uniform="col")
        main.grid_columnconfigure(1, weight=1, uniform="col")

     
        files_card = ttk.LabelFrame(main, text="Files", style="TLabelframe")
        files_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        files_card.grid_columnconfigure(1, weight=1)

        lang_card = ttk.LabelFrame(main, text="Languages", style="TLabelframe")
        lang_card.grid(row=1, column=0, sticky="nsew", padx=(0, 12), pady=(12, 0))
        lang_card.grid_columnconfigure(1, weight=1)

    
        util_card = ttk.LabelFrame(main, text="Utilities", style="TLabelframe")
        util_card.grid(row=0, column=1, sticky="nsew")

        prog_card = ttk.LabelFrame(main, text="Progress", style="TLabelframe")
        prog_card.grid(row=1, column=1, sticky="nsew", pady=(12, 0))

    
        ttk.Label(files_card, text="Input Files:").grid(row=0, column=0, sticky="w", padx=8, pady=(10, 4))
        ttk.Button(files_card, text="Choose...", command=self.select_input_files, style="Accent.TButton").grid(
            row=0, column=1, sticky="e", padx=8, pady=(10, 4)
        )
        self.input_label = ttk.Label(files_card, text="No files selected", style="Help.TLabel")
        self.input_label.grid(row=1, column=0, columnspan=2, sticky="we", padx=8)

        ttk.Separator(files_card, orient="horizontal").grid(row=2, column=0, columnspan=2,
                                                            sticky="we", padx=8, pady=8)

        ttk.Label(files_card, text="Output Folder:").grid(row=3, column=0, sticky="w", padx=8, pady=(4, 4))
        ttk.Button(files_card, text="Choose...", command=self.select_output_folder).grid(
            row=3, column=1, sticky="e", padx=8, pady=(4, 10)
        )
        self.output_label = ttk.Label(files_card, text="No folder selected", style="Help.TLabel")
        self.output_label.grid(row=4, column=0, columnspan=2, sticky="we", padx=8, pady=(0, 10))

        # Auto-clean toggle: when enabled, pipeline will delete intermediate artifacts after processing.
        self.cleanup_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(files_card, text="Auto-clean artifacts (delete intermediates)", variable=self.cleanup_var, takefocus=False).grid(row=5, column=0, columnspan=2, sticky="w", padx=8, pady=(0,10))

        
        LANG_CHOICES = [
            ("English (British)", "EN-GB"),
            ("English (American)", "EN-US"),
            ("German", "DE"),
            ("French", "FR"),
            ("Italian", "IT"),
            ("Spanish (Spain)", "ES"),
            ("Dutch", "NL"),
            ("Polish", "PL"),
            ("Portuguese (Portugal)", "PT-PT"),
            ("Russian", "RU"),
            ("Arabic", "AR"),
            ("Bulgarian", "BG"),
            ("Irish", "GA"),
            ("Croatian", "HR"),
            ("Maltese", "MT"),
            ("Chinese (Unspecified)", "ZH"),
            ("Chinese (Simplified)", "ZH-HANS"),
            ("Chinese (Traditional)", "ZH-HANT"),
            ("Czech", "CS"),
            ("Danish", "DA"),
            ("Estonian", "ET"),
            ("Finnish", "FI"),
            ("Greek", "EL"),
            ("Hebrew", "HE"),
            ("Hungarian", "HU"),
            ("Indonesian", "ID"),
            ("Japanese", "JA"),
            ("Korean", "KO"),
            ("Latvian", "LV"),
            ("Lithuanian", "LT"),
            ("Norwegian Bokmål", "NB"),
            ("Portuguese (Brazilian)", "PT-BR"),
            ("Portuguese (Unspecified)", "PT"),
            ("Romanian", "RO"),
            ("Slovak", "SK"),
            ("Slovenian", "SL"),
            ("Spanish (Latin American)", "ES-419"),
            ("Swedish", "SV"),
            ("Thai", "TH"),
            ("Turkish", "TR"),
            ("Ukrainian", "UK"),
            ("Vietnamese", "VI"),
        ]
        self.lang_name_to_code = dict(LANG_CHOICES)

        ttk.Label(lang_card, text="Source:").grid(row=0, column=0, sticky="w", padx=8, pady=(8, 4))
        self.source_lang_var = tk.StringVar(value="German")
        self.source_combo = ttk.Combobox(
            lang_card,
            state="readonly",
            values=[name for name, _ in LANG_CHOICES],
            textvariable=self.source_lang_var,
            width=28
        )
        self.source_combo.grid(row=0, column=1, sticky="w", padx=8, pady=(8, 4))
        self.source_combo.set("German")

        ttk.Label(lang_card, text="Targets (multi-select):").grid(row=1, column=0, sticky="nw", padx=8, pady=(6, 0))
        self.language_listbox = tk.Listbox(
            lang_card, selectmode="multiple", exportselection=False, height=10,
            bg=self.theme.CARD, fg=self.theme.TEXT,
            highlightbackground=self.theme.BRDR, highlightcolor=self.theme.BRDR,
            selectbackground=DarkSoftTheme._shade(self.theme.ACCENT, 0.10),
            relief="flat"
        )
        for lang_name, _ in LANG_CHOICES:
            self.language_listbox.insert(tk.END, lang_name)
        self.language_listbox.grid(row=1, column=1, sticky="nsew", padx=8, pady=(6, 8))
        lang_card.grid_rowconfigure(1, weight=1)

        ttk.Label(lang_card, text="Glossary Mode:").grid(row=2, column=0, sticky="w", padx=8, pady=(0, 8))
        gframe = ttk.Frame(lang_card, style="Card.TFrame")
        gframe.grid(row=2, column=1, sticky="w", padx=8, pady=(0, 8))
        ttk.Radiobutton(gframe, text="None",      variable=self.glossary_mode, value="None").pack(side="left", padx=(0, 10))
        ttk.Radiobutton(gframe, text="Technical", variable=self.glossary_mode, value="Technical").pack(side="left", padx=(0, 10))
        #ttk.Radiobutton(gframe, text="Marketing", variable=self.glossary_mode, value="Marketing").pack(side="left") not needed anymore
        ttk.Radiobutton(gframe, text="Custom", variable=self.glossary_mode, value="Custom", command=self._on_glossary_mode_change).pack(side="left")
        
        self.glossary_custom_path = tk.StringVar(value="")  

        custom_row = ttk.Frame(lang_card, style="Card.TFrame")  
        custom_row.grid(row=3, column=0, columnspan=2, sticky="we", padx=8, pady=(0, 8))  
        custom_row.grid_columnconfigure(0, weight=1) 

        self.custom_glossary_entry = ttk.Entry(
            custom_row,
            textvariable=self.glossary_custom_path,
            state="readonly",
            width=42,
            style="Path.TEntry"  
        )

        self.custom_glossary_entry.grid(row=0, column=0, sticky="we", padx=(0, 8))  

        self.custom_glossary_btn = ttk.Button(  
            custom_row, text="Choose...", command=self.select_custom_glossary
        )
        self.custom_glossary_btn.grid(row=0, column=1, sticky="e")  

        # initialize enable/disable state 
        self._on_glossary_mode_change()
        
      
        ttk.Button(util_card, text="Count Characters", command=self.count_characters,
               style="Accent.TButton").grid(row=0, column=0, sticky="we", padx=12, pady=12)

        self.char_output = tk.Text(util_card, height=10, width=60, wrap="none",
                                   bg=self.theme.SURF, fg=self.theme.TEXT,
                                   relief="flat", highlightbackground=self.theme.BRDR,
                                   state="disabled")
        self.char_output.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 12))
        util_card.grid_rowconfigure(1, weight=1)
        util_card.grid_columnconfigure(0, weight=1)

       
        self.progress = ttk.Progressbar(prog_card, length=300, mode='determinate',
                                        style="App.Horizontal.TProgressbar")
        self.progress.grid(row=0, column=0, sticky="we", padx=12, pady=(12, 6))
        ttk.Label(prog_card, text="Status:").grid(row=1, column=0, sticky="w", padx=12, pady=(0, 8))
        self.status_label = ttk.Label(prog_card, text="Idle", style="Status.TLabel")
        self.status_label.grid(row=1, column=0, sticky="e", padx=12, pady=(0, 8))

      
        footer = ttk.Frame(master, style="App.TFrame")
        footer.grid(row=3, column=0, sticky="we", padx=16, pady=(0, 16))
        footer.grid_columnconfigure(0, weight=1)
        footer.grid_columnconfigure(1, weight=1)

        ttk.Button(footer, text="Start Translation", command=self.run_translation,
                   style="Primary.TButton").grid(row=0, column=0, sticky="we", padx=(0, 8))
        self.stop_button = ttk.Button(footer, text="Stop", command=self.stop_translation, state="disabled")
        self.stop_button.grid(row=0, column=1, sticky="we", padx=(8, 0))

    def _on_glossary_mode_change(self):  # <-- ADD
        is_custom = (self.glossary_mode.get() == "Custom")
       
        self.custom_glossary_entry.configure(state=("readonly" if is_custom else "disabled"))
        self.custom_glossary_btn.configure(state=("normal" if is_custom else "disabled"))

    def select_custom_glossary(self):  # <-- ADD
        file_path = filedialog.askopenfilename(
            title="Select Custom Glossary",
            filetypes=[("Spreadsheet", "*.xlsx *.csv *.tsv"), ("All Files", "*.*")]
        )
        if file_path:
            self.glossary_custom_path.set(file_path)

    def stop_translation(self):
        print("🛑 Stop button pressed - signaling pipeline to stop...")
        self.stop_requested = True
        self.stop_event.set()  # Signal the pipeline to stop
        self.update_status("Stopping translation...")

    def _cleanup_on_stop(self):
        """Clean up intermediate artifacts when translation is stopped."""
        if self.translation_stopped and self.output_folder:
            if not self.cleanup_var.get():
                CleanupManager.finalize_stale_process_folders(
                    Path(self.output_folder),
                    cleanup_enabled=False,
                    verbose=True,
                )
                return
            try:
                print("🗑️  Cleaning up artifacts due to stop request...")
                self.update_status("Cleaning up artifacts...")
                
                result = CleanupManager.cleanup_on_stop(
                    output_dir=Path(self.output_folder),
                    input_paths=self.input_files,
                    verbose=True
                )
                
                if result["count"] > 0:
                    print(f"✓ Deleted {result['count']} intermediate artifacts")
                    self.update_status(f"Cleaned up {result['count']} artifacts")
                    self.master.after(1000, lambda: self.update_status("Idle"))
            except Exception as e:
                print(f"Error during cleanup: {e}")
                self.update_status("Error during cleanup")

    def get_selected_languages(self):
        selected_names = [self.language_listbox.get(i) for i in self.language_listbox.curselection()]
        return [self.lang_name_to_code[name] for name in selected_names if name in self.lang_name_to_code]

    def get_source_language_code(self):
        name = self.source_combo.get().strip()
        return self.lang_name_to_code.get(name)  # e.g. "DE", "EN-GB", ...

    def select_input_files(self):
        types = {"auto": [("Supported files", "*.docx *.docm *.json")]}
        files = filedialog.askopenfilenames(title="Select Files", filetypes=types["auto"])
        if files:
            self.input_files = list(files)
            self.input_label.config(text=", ".join(os.path.basename(f) for f in files))

    def select_output_folder(self):
        folder = filedialog.askdirectory(title="Select Output Folder")
        if folder:
            self.output_folder = folder
            self.output_label.config(text=folder)

    def count_characters(self):
        if not self.input_files:
            messagebox.showinfo("No files", "Please select input files first.")
            return
        counter = CharacterCounter(self.input_files)
        results, total = counter.count_all()
        self.char_output.config(state="normal")
        self.char_output.delete("1.0", tk.END)
        for filename, value in results:
            line = f"{filename}: {value} characters\n" if isinstance(value, int) else f"{filename}: {value}\n"
            self.char_output.insert(tk.END, line)
        self.char_output.insert(tk.END, "-" * 35 + "\n")
        self.char_output.insert(tk.END, f"Total: {total} characters\n")
        self.char_output.config(state="disabled")

    def update_progress(self, current, total):
        self.progress['maximum'] = total
        self.progress['value'] = current
        self.master.update_idletasks()

    def update_status(self, message):
        self.status_label.config(text=message)
        self.master.update_idletasks()

    def show_done_message(self):
        messagebox.showinfo("Translation Complete", "All files have been translated successfully.")
        self.progress['value'] = 0
        self.update_status("Idle")

    def run_translation(self):
        selected_langs = self.get_selected_languages()
        source_lang_code = self.get_source_language_code()
        if not all([self.input_files, self.output_folder, selected_langs]):
            messagebox.showerror("Missing Info", "Please complete all required fields (input, output, and target languages).")
            return
        if self.glossary_mode.get() == "Custom" and not self.glossary_custom_path.get().strip():
            messagebox.showerror("Missing Glossary", "Please choose a custom glossary file or switch glossary mode.")
            return
        try:
            api_key = self.api_key_provider.get_key()
        except Exception as e:
            messagebox.showerror("API Key Error", f"Could not read API key: {e}")
            return
        if not api_key:
            messagebox.showerror("API Key Missing", "The API key file is empty.")
            return

        TranslationLogger(self.output_folder)
        self.update_status("Initializing...")

        self.stop_requested = False
        self.translation_stopped = False
        self.stop_event.clear()  # Reset the stop event
        self.stop_button.config(state="normal")
        ui_queue = queue.Queue()

        def translation_worker():
            self.translation_thread = threading.current_thread()
            process_baseline = CleanupManager.snapshot_background_processes()
            try:
                for lang in selected_langs:
                    if self.stop_requested or self.stop_event.is_set():
                        self.translation_stopped = True
                        ui_queue.put(('status', "Translation stopped by user."))
                        ui_queue.put(('done', None))
                        return
                    ui_queue.put(('status', f"Translating to {lang} ..."))

                    def callback_wrapper(current, total, desc, lang=lang):
                        if self.stop_requested or self.stop_event.is_set():
                            self.translation_stopped = True
                            ui_queue.put(('status', "Translation stopped by user."))
                            ui_queue.put(('done', None))
                            return
                        ui_queue.put(('progress', current, total, f"[{lang}] {desc}"))

                    run_translation_process(
                        api_key=api_key,
                        source_lang=source_lang_code,
                        target_lang=lang,
                        input_files=self.input_files,
                        output_folder=self.output_folder,
                        file_type=self.file_type.get(),
                        glossary_mode=self.glossary_mode.get(),
                        cleanup_enabled=self.cleanup_var.get(),
                        progress_callback=callback_wrapper,
                        finish_callback=None,
                        status_callback=lambda msg, lang=lang: ui_queue.put(('status', f"[{lang}] {msg}")),
                        glossary_custom_path=self.glossary_custom_path.get(),
                        stop_flag=self.stop_event
                    )
                    if self.stop_requested or self.stop_event.is_set():
                        self.translation_stopped = True
                        ui_queue.put(('status', "Translation stopped by user."))
                        ui_queue.put(('done', None))
                        return
                ui_queue.put(('done', None))
            except Exception as e:
                CleanupManager.kill_background_processes(process_baseline, verbose=True)
                if self.cleanup_var.get():
                    try:
                        CleanupManager.cleanup_after_error(
                            output_dir=Path(self.output_folder),
                            input_paths=self.input_files,
                            verbose=True,
                        )
                    except Exception as cleanup_error:
                        print(f"Auto-clean failed after error: {cleanup_error}")
                else:
                    CleanupManager.finalize_stale_process_folders(
                        Path(self.output_folder),
                        cleanup_enabled=False,
                        verbose=True,
                    )
                ui_queue.put(('error', str(e)))
            finally:
                CleanupManager.kill_background_processes(process_baseline, verbose=True)

        def poll_queue():
            try:
                while True:
                    item = ui_queue.get_nowait()
                    if item[0] == 'progress':
                        current, total, desc = item[1:]
                        self.progress['maximum'] = total
                        self.progress['value'] = current
                        self.update_status(desc)
                    elif item[0] == 'status':
                        self.update_status(item[1])
                    elif item[0] == 'error':
                        messagebox.showerror("Translation Error", item[1])
                        self.update_status("Idle")
                        self.stop_button.config(state="disabled")
                        self.translation_thread = None
                        return
                    elif item[0] == 'done':
                        self.stop_button.config(state="disabled")
                        self.translation_thread = None
                        if self.translation_stopped:
                            # Run cleanup for stopped translation
                            self._cleanup_on_stop()
                            messagebox.showinfo("Translation Stopped", "The translation was stopped by the user.")
                            self.progress['value'] = 0
                            self.update_status("Idle")
                            self.translation_stopped = False
                        else:
                            self.show_done_message()
                        return
            except queue.Empty:
                pass
            if getattr(self, "translation_thread", None):
                self.master.after(100, poll_queue)

        self.translation_thread = threading.Thread(target=translation_worker, daemon=True)
        self.translation_thread.start()
        poll_queue()


if __name__ == "__main__":
    root = tk.Tk()
    app = TranslatorUI(root)
    root.mainloop()
