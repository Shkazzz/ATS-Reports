"""Окно выгрузки АТС для Windows."""
import os
import queue
import sys
import threading
import tkinter as tk
import traceback
from dataclasses import replace
from datetime import date, datetime, timedelta
from pathlib import Path
from time import perf_counter
from tkinter import filedialog, font, messagebox, simpledialog, ttk

import ats_core
import ats_license
import ats_month
import ats_peak
import ats_theme
import ats_workflow as workflow

APP_VERSION = "1.3.2"


class PeakCredentialsDialog(simpledialog.Dialog):
    def body(self, master):
        style = ttk.Style(self)

        def apply_background(_event=None):
            background = style.lookup("Panel.TFrame", "background")
            self.configure(background=background)
            master.configure(background=background)

        apply_background()
        master.bind("<<ThemeChanged>>", apply_background)
        self.resizable(False, False)
        content = ttk.Frame(master, style="Panel.TFrame", padding=(14, 12, 14, 0))
        content.pack(fill="both", expand=True)
        self.fields = []
        for row, title in enumerate(("Код участника", "Пользователь", "Пароль")):
            ttk.Label(content, text=title, style="Panel.TLabel").grid(
                row=row, column=0, sticky="w", padx=(0, 12), pady=4,
            )
            field = ttk.Entry(content, show="•", width=30, exportselection=False)
            field.grid(row=row, column=1, sticky="ew", pady=4)
            for event in ("<<Copy>>", "<<Cut>>"):
                field.bind(event, lambda _: "break")
            self.fields.append(field)
        self.error = tk.StringVar(master=self)
        ttk.Label(content, textvariable=self.error, style="PanelError.TLabel", wraplength=320).grid(
            row=len(self.fields), columnspan=2, sticky="w", pady=(5, 0),
        )
        return self.fields[0]

    def buttonbox(self):
        buttons = ttk.Frame(self, style="Panel.TFrame")
        buttons.pack(fill="x", padx=19, pady=(4, 16))
        ttk.Button(buttons, text="Сохранить настройки", command=self.ok,
                   style="Primary.TButton", default="active").pack(side="right")
        ttk.Button(buttons, text="Отмена", command=self.cancel).pack(side="right", padx=(0, 8))
        self.bind("<Return>", self.ok)
        self.bind("<Escape>", self.cancel)

    def validate(self):
        code, user, password = (field.get() for field in self.fields)
        values = (code.strip(), user.strip(), password)
        if not all(values):
            self.error.set("Заполните все три поля.")
            return False
        try:
            ats_peak.store_credentials(values)
        except (OSError, ValueError, ImportError) as error:
            message = str(error) if isinstance(error, ValueError) else "Не удалось сохранить реквизиты в Windows."
            self.error.set(message)
            return False
        self.result = True
        return True


class App:
    SOURCE_LABELS = {**workflow.SOURCE_NAMES, ats_month.PRICES: "Составляющие цен"}
    SOURCE_DETAIL = {
        workflow.DAILY: "Дневные отчёты по узлам первой ценовой зоны",
        ats_month.PRICES: ats_month.CATALOG_NAMES[ats_month.PRICES],
        ats_month.PEAK: "Часы пиковой нагрузки по участникам",
    }

    def __init__(self, root):
        self.root = root
        self.events = queue.Queue()
        self.stop = None
        self.invoked_button = None
        self.running_button = None
        self.link_check = None
        self.link_refresh = None
        self.file_check = None
        self.file_refresh = None
        self.result_path = self.result_folder = self.journal_path = None
        self.closing = False
        self.editable = []
        self.readonly = []
        previous = date.today().replace(day=1) - timedelta(days=1)
        self.month = tk.StringVar(value=ats_core.MONTHS[previous.month - 1])
        self.year = tk.StringVar(value=str(previous.year))
        self.start = tk.StringVar(value=previous.replace(day=1).strftime("%d.%m.%Y"))
        self.end = tk.StringVar(value=previous.strftime("%d.%m.%Y"))
        self.range_enabled = tk.BooleanVar(value=False)
        self.source_choice = tk.StringVar(value=workflow.DAILY)
        self.show_log = tk.BooleanVar(value=False)
        settings, settings_error = workflow.load_settings()
        self.source_root = tk.StringVar(value=settings.source)
        self.output_root = tk.StringVar(value=settings.output)
        self.recycle = tk.BooleanVar(value=settings.recycle)
        self.popup = tk.BooleanVar(value=settings.popup)
        self.gentle = tk.BooleanVar(value=settings.gentle)
        self.theme = tk.StringVar(value=workflow.THEMES[settings.theme])
        self.applied_theme = None
        self.job_popup = True
        self.status = tk.StringVar(value=settings_error or "Выберите отчётный месяц для общей загрузки.")
        self.source_status = {kind: tk.StringVar(value="Ожидает запуска") for kind in workflow.SOURCE_NAMES}
        self.link_status = dict.fromkeys(workflow.SOURCE_NAMES, "Ссылки ещё не проверены")
        self.month_file_count = {kind: tk.StringVar(value="На диске: —") for kind in workflow.SOURCE_NAMES}
        self.available_files = {}
        self.range_file_count = tk.StringVar(value="На диске: —")
        self.selected_link_status = tk.StringVar()
        self.chosen_detail = tk.StringVar()
        self.configure_style()
        root.title("Отчеты АТС")
        self.set_icon()
        root.geometry("965x710")
        root.minsize(800, 640)
        root.protocol("WM_DELETE_WINDOW", self.close)

        content = ttk.Frame(root, padding=(22, 17))
        content.pack(fill="both", expand=True)
        content.columnconfigure(0, weight=1)
        content.rowconfigure(0, weight=1)
        tab_surface = self.raised_surface(content, row=0, sticky="nsew")
        self.tabs = ttk.Notebook(tab_surface)
        self.tabs.pack(fill="both", expand=True)
        general = ttk.Frame(self.tabs, padding=18, style="Panel.TFrame")
        separate = ttk.Frame(self.tabs, padding=18, style="Panel.TFrame")
        settings_tab = ttk.Frame(self.tabs, padding=18, style="Panel.TFrame")
        for frame, label in ((general, "Общая загрузка"), (separate, "По источникам"), (settings_tab, "Настройки")):
            self.tabs.add(frame, text=label, padding=(4, 2))
        self.build_general(general)
        self.build_separate(separate)
        self.build_settings(settings_tab)

        stage_surface = self.raised_surface(content, row=1, sticky="ew", pady=(9, 0))
        stage = ttk.Frame(stage_surface, padding=(13, 10), style="Panel.TFrame")
        stage.pack(fill="x")
        stage.columnconfigure(0, weight=1)
        ttk.Label(stage, textvariable=self.status, wraplength=760, style="Panel.TLabel").grid(
            row=0, column=0, sticky="ew")
        self.download_count = tk.StringVar()
        self.download_counter = ttk.Label(stage, textvariable=self.download_count, style="Panel.TLabel")
        self.download_counter.grid(row=1, column=0, sticky="w", pady=(4, 0))
        self.download_counter.grid_remove()
        self.progress = ttk.Progressbar(stage, mode="indeterminate", style="Run.Horizontal.TProgressbar")
        self.progress.grid(row=2, column=0, sticky="ew", pady=(7, 8))
        self.progress_detail = tk.StringVar()
        ttk.Label(stage, textvariable=self.progress_detail, style="PanelMuted.TLabel").grid(row=3, column=0, sticky="w")
        controls = ttk.Frame(stage, style="Panel.TFrame")
        controls.grid(row=4, column=0, sticky="ew")
        self.stop_button = ttk.Button(controls, text="Остановить", command=self.request_stop, state="disabled")
        self.open_result = ttk.Button(controls, text="Посмотреть результат", command=self.show_result)
        self.open_folder_button = ttk.Button(controls, text="Папка результата", command=self.show_output_folder, state="disabled")
        self.open_journal_button = ttk.Button(controls, text="Открыть журнал", command=self.show_journal, state="disabled")
        for button in (self.stop_button, self.open_folder_button, self.open_journal_button):
            button.pack(side="left", padx=(0, 7))
        ttk.Checkbutton(controls, text="Ход работы", variable=self.show_log, command=self.toggle_log,
                        style="Panel.TCheckbutton").pack(side="right")

        self.log_frame = ttk.Frame(content, style="Panel.TFrame")
        self.log_frame.grid(row=2, column=0, sticky="nsew", pady=(7, 0))
        self.log = tk.Text(self.log_frame, height=4, wrap="word", state="disabled", padx=9, pady=6,
                           borderwidth=0)
        self.color_log()
        scrollbar = ttk.Scrollbar(self.log_frame, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.log.pack(side="left", fill="both", expand=True)
        self.log.tag_bind("log_link", "<Enter>", lambda _: self.log.configure(cursor="hand2"))
        self.log.tag_bind("log_link", "<Leave>", lambda _: self.log.configure(cursor=""))
        self.log_links = []
        self.toggle_log()
        footer = ttk.Frame(content)
        footer.grid(row=3, column=0, sticky="ew", pady=(8, 0))
        ttk.Label(footer, text='ООО "ПРОФИТ" 2026 г.', style="Muted.TLabel").pack(side="left")
        ttk.Button(footer, text="О программе", command=self.show_about).pack(side="left", padx=(12, 0))
        ttk.Button(footer, text="it4prof.ru", command=self.open_site).pack(side="right")
        self.root.after(100, self.update_events)
        self.root.after(3000, self.follow_system_theme)
        for variable in (self.month, self.year):
            variable.trace_add("write", self.schedule_link_refresh)
        for variable in (self.start, self.end, self.source_root):
            variable.trace_add("write", self.schedule_file_count)
        self.tabs.bind("<<NotebookTabChanged>>", self.schedule_file_count)
        self.schedule_file_count()

    def set_icon(self):
        assets = Path(__file__).resolve().parent
        self.icon_status = ""
        if os.name == "nt":
            try:
                self.root.iconbitmap(default=str(assets / "ats.ico"))
                self.icon_status = "Значок окна: ICO."
                return
            except tk.TclError as error:
                self.icon_status = f"Не удалось применить ICO ({error}). "
        self.window_icon = tk.PhotoImage(file=assets / "ats.png")
        self.root.iconphoto(True, self.window_icon)
        self.icon_status += "Значок окна: PNG."

    @staticmethod
    def raised_surface(parent, **position):
        surface = ttk.Frame(parent, padding=(0, 0, 2, 3), style="SoftShadow.TFrame")
        shadow = ttk.Frame(surface, padding=(0, 0, 2, 3), style="Shadow.TFrame")
        shadow.pack(fill="both", expand=True)
        surface.grid(column=0, **position)
        return shadow

    def theme_key(self):
        return next(key for key, label in workflow.THEMES.items() if label == self.theme.get())

    def follow_system_theme(self):
        if self.theme_key() == "auto":
            self.configure_style()
        self.root.after(3000, self.follow_system_theme)

    def configure_style(self):
        key = self.theme_key()
        if key == "auto":
            key = ats_theme.system_theme()
        if key == self.applied_theme:
            return
        self.applied_theme = key
        palette = ats_theme.PALETTES[key]
        style = ttk.Style(self.root)
        style.theme_use("clam")
        families = {family.casefold(): family for family in font.families(self.root)}
        family = families.get("segoe ui") or families.get("dejavu sans") or font.nametofont("TkDefaultFont").actual("family")
        self.root.option_add("*Font", (family, 10))
        self.root.configure(background=palette.window)
        style.configure(".", font=(family, 10), background=palette.window, foreground=palette.text,
                        bordercolor=palette.border, lightcolor=palette.surface, darkcolor=palette.border,
                        troughcolor=palette.surface, focuscolor=palette.accent)
        style.configure("Panel.TFrame", background=palette.panel)
        style.configure("Dialog.TFrame", background=palette.panel, borderwidth=1, relief="solid")
        style.configure("SoftShadow.TFrame", background=palette.soft_shadow)
        style.configure("Shadow.TFrame", background=palette.shadow)
        style.configure("Panel.TLabel", background=palette.panel)
        style.configure("PanelMuted.TLabel", background=palette.panel, foreground=palette.muted)
        style.configure("PanelError.TLabel", background=palette.panel,
                        foreground="#ff929d" if key == "dark" else "#ad2033")
        style.configure("Muted.TLabel", foreground=palette.muted)
        style.configure("Section.TLabel", background=palette.panel, foreground=palette.title,
                        font=(family, 14, "bold"))
        for name in ("Panel.TCheckbutton", "Panel.TRadiobutton"):
            style.configure(name, background=palette.panel, padding=(0, 5), indicatorbackground=palette.panel,
                            indicatorforeground=palette.text)
            style.map(name, background=[("active", palette.panel)], foreground=[("disabled", palette.disabled)],
                      indicatorbackground=[("selected", palette.selection), ("!selected", palette.panel)])
        style.configure("TNotebook", borderwidth=0)
        style.configure("TNotebook.Tab", padding=(18, 9), background=palette.surface)
        style.map("TNotebook.Tab", background=[("selected", palette.panel), ("active", palette.hover)])
        edge_light, edge_shadow = ats_theme.BUTTON_EDGES[key]
        style.configure("TButton", background=palette.surface, padding=(9, 5), borderwidth=2, relief="raised")
        style.map("TButton", background=[("disabled", palette.surface), ("active", palette.hover)],
                  foreground=[("disabled", palette.disabled), ("!disabled", palette.text)])
        style.configure("Primary.TButton", background=palette.accent, foreground="#ffffff", padding=(14, 8))
        style.map("Primary.TButton", background=[("disabled", palette.surface), ("active", palette.pressed)],
                  foreground=[("disabled", palette.disabled), ("!disabled", "#ffffff")])
        style.configure("DownloadBuild.TButton", background="#207346", foreground="#ffffff", padding=(14, 8))
        style.map("DownloadBuild.TButton", background=[("disabled", palette.surface), ("active", "#185c38")],
                  foreground=[("disabled", palette.disabled), ("!disabled", "#ffffff")])
        background, foreground, border = ats_theme.RUNNING_BUTTON_COLORS[key]
        style.configure("Running.TButton", background=background, foreground=foreground, bordercolor=border,
                        lightcolor=border, darkcolor=border, font=(family, 10, "bold"), padding=(9, 6))
        style.map("Running.TButton", background=[("disabled", background)], foreground=[("disabled", foreground)],
                  bordercolor=[("disabled", border)], lightcolor=[("disabled", border)], darkcolor=[("disabled", border)])
        for name in ("TButton", "Primary.TButton", "DownloadBuild.TButton"):
            style.map(name, relief=[("disabled", "flat"), ("pressed", "sunken"), ("!disabled", "raised")],
                      bordercolor=[("disabled", palette.surface), ("!disabled", palette.border)],
                      lightcolor=[("disabled", palette.surface), ("!disabled", edge_light)],
                      darkcolor=[("disabled", palette.surface), ("!disabled", edge_shadow)])
        style.map("Running.TButton", relief=[("disabled", "flat")])
        for name in ("TEntry", "TCombobox", "TSpinbox"):
            style.configure(name, fieldbackground=palette.panel, insertcolor=palette.text, arrowcolor=palette.text,
                            selectbackground=palette.selection, selectforeground=palette.text)
            style.map(name, fieldbackground=[("disabled", palette.surface), ("readonly", palette.panel)],
                      foreground=[("disabled", palette.disabled), ("readonly", palette.text)],
                      background=[("active", palette.hover), ("!active", palette.surface)])
        style.configure("TScrollbar", background=palette.surface, arrowcolor=palette.text)
        style.map("TScrollbar", background=[("active", palette.hover)])
        style.configure("Run.Horizontal.TProgressbar", thickness=5, background=palette.accent)
        self.root.option_add("*TCombobox*Listbox.background", palette.panel)
        self.root.option_add("*TCombobox*Listbox.foreground", palette.text)
        self.root.option_add("*TCombobox*Listbox.selectBackground", palette.selection)
        self.root.option_add("*TCombobox*Listbox.selectForeground", palette.text)
        if hasattr(self, "log"):
            self.color_log()

    def color_log(self):
        palette = ats_theme.PALETTES[self.applied_theme]
        self.log.configure(background=palette.panel, foreground=palette.text,
                           selectbackground=palette.selection, selectforeground=palette.text)
        self.log.tag_configure("log_error", foreground="#ff929d" if self.applied_theme == "dark" else "#ad2033")
        self.log.tag_configure("log_link", underline=True)

    def append_log(self, kind, message):
        error_tags = ("log_error",) if kind == "error" else ()
        first_error = bool(error_tags) and not self.log.tag_ranges("log_error")
        follow = self.log.yview()[1] >= 0.999
        self.log.configure(state="normal")
        target = getattr(message, "target", None)
        if target is None:
            self.log.insert("end", message, error_tags)
        else:
            text = str(target)
            self.log.insert("end", message[:-len(text)], error_tags)
            tag = f"log_target_{len(self.log_links)}"
            self.log_links.append(tag)
            self.log.insert("end", text, (*error_tags, "log_link", tag))
            self.log.tag_bind(tag, "<Button-1>", lambda _, value=target: self.open_log_target(value))
        self.log.insert("end", "\n")
        self.log.configure(state="disabled")
        if first_error:
            self.show_log.set(True)
            self.toggle_log()
            self.log.see("log_error.first")
        elif follow:
            self.log.see("end")

    def open_log_target(self, target):
        if isinstance(target, Path):
            self.open_path(target)
        elif ats_core.ats_url(target):
            import webbrowser

            webbrowser.open(target)
        return "break"

    def button(self, parent, text, command, primary=False, *, style=None):
        button = ttk.Button(parent, text=text, style=style or ("Primary.TButton" if primary else "TButton"))

        def invoke():
            previous = self.invoked_button
            self.invoked_button = button
            try:
                command()
            finally:
                self.invoked_button = previous

        button.configure(command=invoke)
        self.editable.append(button)
        return button

    def mark_running_button(self):
        button = self.invoked_button
        if button is not None:
            text = button.cget("text")
            self.running_button = (button, button.cget("style"), text)
            button.configure(text=f"{text}\nВыполняется…", style="Running.TButton", state="disabled")

    def clear_running_button(self):
        if self.running_button is not None:
            button, style, title = self.running_button
            self.running_button = None
            button.configure(text=title, style=style, state="normal" if self.stop is None else "disabled")

    def panel(self, parent):
        return ttk.Frame(parent, style="Panel.TFrame")

    def caption(self, parent, title, detail):
        ttk.Label(parent, text=title, style="Section.TLabel").pack(anchor="w")
        ttk.Label(parent, text=detail, style="PanelMuted.TLabel", wraplength=730).pack(anchor="w", pady=(3, 10))

    def month_selector(self, parent):
        row = self.panel(parent)
        row.pack(fill="x", pady=(0, 7))
        ttk.Label(row, text="Отчётный месяц", style="Panel.TLabel").pack(side="left", padx=(0, 10))
        month = ttk.Combobox(row, state="readonly", textvariable=self.month, values=ats_core.MONTHS, width=14)
        month.pack(side="left", padx=(0, 7))
        year = ttk.Spinbox(row, from_=2000, to=2099, textvariable=self.year, width=7)
        year.pack(side="left")
        self.readonly.append(month)
        self.editable.append(year)
        return row

    def build_general(self, parent):
        self.caption(parent, "Отчёты за месяц", "Скачайте все три вида отчётов и получите один XLSX за выбранный месяц.")
        period = self.month_selector(parent)
        self.button(period, "Обновить ссылки", self.schedule_link_refresh).pack(side="left", padx=(10, 0))
        self.button(period, "Сверить с АТС", lambda: self.launch_reconcile()).pack(side="left", padx=(7, 0))
        source_table = self.panel(parent)
        source_table.pack(fill="x", pady=(6, 10))
        source_table.columnconfigure(1, weight=1)
        for index, (kind, title) in enumerate(self.SOURCE_LABELS.items()):
            ttk.Label(source_table, text=title, style="Panel.TLabel").grid(row=index, column=0, padx=(0, 16), pady=6, sticky="w")
            ttk.Label(source_table, text=self.SOURCE_DETAIL[kind], style="PanelMuted.TLabel", wraplength=375).grid(
                row=index, column=1, sticky="w", padx=(0, 8))
            counts = self.panel(source_table)
            counts.grid(row=index, column=2, sticky="w", pady=5)
            ttk.Label(counts, textvariable=self.source_status[kind], style="Panel.TLabel", wraplength=200).pack(anchor="w")
            ttk.Label(counts, textvariable=self.month_file_count[kind], style="PanelMuted.TLabel").pack(anchor="w")
            ttk.Separator(source_table).grid(row=index, columnspan=3, sticky="sew")
        actions = self.panel(parent)
        actions.pack(fill="x")
        self.button(actions, "Скачать и собрать XLSX", self.launch_all, style="DownloadBuild.TButton").pack(side="left", padx=(0, 8))
        self.build_saved_all_button = self.button(actions, "Собрать сохранённое", self.build_saved_month)
        self.build_saved_all_button.pack(side="left", padx=(0, 8))
        self.button(actions, "Собрать из папки…", self.select_report_folder).pack(side="left")

    def build_separate(self, parent):
        self.caption(parent, "Работа с одним источником", "Выберите отчёт, период и нужное действие.")
        choices = self.panel(parent)
        choices.pack(fill="x", pady=(0, 4))
        for kind, title in self.SOURCE_LABELS.items():
            select = ttk.Radiobutton(choices, value=kind, variable=self.source_choice, text=title,
                                     command=self.change_source, style="Panel.TRadiobutton")
            select.pack(side="left", padx=(0, 14))
            self.editable.append(select)
        ttk.Label(parent, textvariable=self.chosen_detail, style="PanelMuted.TLabel").pack(anchor="w", pady=(0, 9))
        status_row = self.panel(parent)
        status_row.pack(anchor="w", pady=(0, 8))
        ttk.Label(status_row, textvariable=self.selected_link_status, style="Panel.TLabel").pack(side="left")
        self.selected_file_count = ttk.Label(status_row, style="PanelMuted.TLabel")
        self.selected_file_count.pack(side="left", padx=(15, 0))
        self.single_month_row = self.month_selector(parent)
        self.range_toggle = ttk.Checkbutton(parent, text="Задать диапазон дат", variable=self.range_enabled,
                                            command=self.change_source, style="Panel.TCheckbutton")
        self.range_toggle.pack(anchor="w")
        self.editable.append(self.range_toggle)
        self.range_fields = self.panel(parent)
        self.range_fields.pack(anchor="w")
        for title, variable in (("С", self.start), ("По", self.end)):
            ttk.Label(self.range_fields, text=title, style="Panel.TLabel").pack(side="left", padx=(0, 7))
            field = ttk.Entry(self.range_fields, textvariable=variable, width=14)
            field.pack(side="left", padx=(0, 10))
            self.editable.append(field)
        ttk.Label(self.range_fields, text="ДД.ММ.ГГГГ", style="PanelMuted.TLabel").pack(side="left")
        self.single_actions = self.panel(parent)
        self.single_actions.pack(anchor="w", pady=(8, 5))
        self.button(self.single_actions, "Скачать и собрать XLSX", lambda: self.launch_source("download-build"),
                    style="DownloadBuild.TButton").pack(side="left", padx=(0, 7))
        self.button(self.single_actions, "Скачать", lambda: self.launch_source("download")).pack(side="left", padx=(0, 7))
        self.build_saved_source_button = self.button(self.single_actions, "Собрать сохранённое",
                                                    lambda: self.launch_source("build"))
        self.build_saved_source_button.pack(side="left")
        ttk.Separator(parent).pack(fill="x", pady=(3, 7))
        ttk.Label(parent, text="Работа с файлами", style="Panel.TLabel").pack(anchor="w", pady=(0, 4))
        local = self.panel(parent)
        local.pack(anchor="w")
        self.button(local, "Собрать ссылки CSV", lambda: self.launch_source("links")).pack(side="left", padx=(0, 7))
        self.button(local, "Сверить с АТС", lambda: self.launch_reconcile(self.source_choice.get())).pack(
            side="left", padx=(0, 7))
        self.button(local, "Собрать из папки…", lambda: self.select_report_folder(self.source_choice.get())).pack(
            side="left", padx=(0, 7))
        self.catalog_button = self.button(local, "Скачать и собрать из HTML…", self.select_catalog)
        self.change_source()

    def build_settings(self, parent):
        self.caption(parent, "Настройки программы", "Папки месяцев и видов отчётов создаются автоматически.")
        paths = self.panel(parent)
        paths.pack(fill="x")
        paths.columnconfigure(1, weight=1)
        for row, title, variable in ((0, "Папка исходников", self.source_root), (1, "Папка сборок", self.output_root)):
            ttk.Label(paths, text=title, style="Panel.TLabel").grid(row=row, column=0, sticky="w", padx=(0, 12), pady=5)
            field = ttk.Entry(paths, textvariable=variable)
            field.grid(row=row, column=1, sticky="ew", padx=(0, 8), pady=5)
            self.editable.append(field)
            self.button(paths, "Выбрать…", lambda var=variable, name=title: self.choose_folder(var, name)).grid(
                row=row, column=2, sticky="ew", pady=5)
        ttk.Separator(parent).pack(fill="x", pady=(8, 5))
        appearance = self.panel(parent)
        appearance.pack(fill="x")
        ttk.Label(appearance, text="Тема оформления", style="Panel.TLabel").pack(side="left", padx=(0, 10))
        for label in workflow.THEMES.values():
            choice = ttk.Radiobutton(appearance, text=label, value=label, variable=self.theme,
                                     command=self.configure_style, style="Panel.TRadiobutton")
            choice.pack(side="left", padx=(0, 8))
            self.editable.append(choice)
        ttk.Separator(parent).pack(fill="x", pady=(5, 8))
        for text, var, command in (("После полной сборки переместить использованные исходники в Корзину",
                                    self.recycle, self.confirm_cleanup),
                                   ("Щадящая загрузка · интервал между запросами не менее 2 с", self.gentle, None),
                                   ("Показывать уведомления об ошибках", self.popup, None)):
            control = ttk.Checkbutton(parent, text=text, variable=var, command=command, style="Panel.TCheckbutton")
            control.pack(anchor="w", pady=2)
            self.editable.append(control)
        ttk.Separator(parent).pack(fill="x", pady=(8, 5))
        access = self.panel(parent)
        access.pack(fill="x")
        ttk.Label(access, text="Доступ к часам АТС", style="Panel.TLabel").pack(side="left", padx=(0, 10))
        self.peak_access_status = tk.StringVar()
        ttk.Label(access, textvariable=self.peak_access_status, style="PanelMuted.TLabel").pack(side="left")
        self.button(access, "Ввести реквизиты…", self.configure_peak_access).pack(side="right")
        self.update_peak_access_status()
        self.button(parent, "Сохранить настройки", self.save_settings, primary=True).pack(anchor="w", pady=(10, 0))

    def update_peak_access_status(self):
        status = "Реквизиты сохранены" if ats_peak.credential_path().is_file() else "Реквизиты не заданы"
        self.peak_access_status.set(status)

    def configure_peak_access(self):
        dialog = PeakCredentialsDialog(self.root, title="Доступ к часам АТС")
        if dialog.result:
            self.update_peak_access_status()
            self.schedule_link_refresh()

    @staticmethod
    def open_site():
        import webbrowser
        webbrowser.open("https://it4prof.ru/")

    def show_about(self):
        dialog = tk.Toplevel(self.root)
        dialog.withdraw()
        dialog.title("О программе")
        dialog.transient(self.root)
        dialog.resizable(False, False)
        content = ttk.Frame(dialog, padding=22, style="Dialog.TFrame")
        content.pack(fill="both", expand=True)
        ttk.Label(content, text="Отчеты АТС", style="Section.TLabel").pack(anchor="w")
        ttk.Label(content, text='Разработал ООО "ПРОФИТ"', style="Panel.TLabel").pack(anchor="w", pady=(6, 0))
        ttk.Label(content, text=f"Версия {APP_VERSION}", style="PanelMuted.TLabel").pack(anchor="w")
        guide = ttk.Notebook(content)
        guide.pack(fill="both", expand=True, pady=(14, 0))

        def guide_page(title, intro, actions):
            page = ttk.Frame(guide, padding=14, style="Dialog.TFrame")
            guide.add(page, text=title)
            ttk.Label(page, text=intro, style="Panel.TLabel", wraplength=575, justify="left").pack(
                anchor="w", pady=(0, 10),
            )
            if actions:
                table = ttk.Frame(page, style="Dialog.TFrame")
                table.pack(fill="x")
                table.columnconfigure(1, weight=1)
                for row, (button, description) in enumerate(actions):
                    ttk.Label(table, text=button, style="Panel.TLabel", wraplength=190, justify="left").grid(
                        row=row, column=0, sticky="nw", padx=(0, 12), pady=4,
                    )
                    ttk.Label(table, text=description, style="PanelMuted.TLabel", wraplength=385,
                              justify="left").grid(row=row, column=1, sticky="nw", pady=4)
            return page

        guide_page(
            "Общая загрузка",
            "Выберите отчётный месяц и год. Для полного цикла нажмите «Скачать и собрать XLSX». "
            "Программа скачает узловые цены первой ценовой зоны, составляющие цен и часы АТС "
            "и соберёт их в одну книгу Excel. Если по одному из направлений нет данных, "
            "программа спросит, продолжать ли сборку.",
            (
                ("Собрать сохранённое", "Собирает книгу из отчётов в папке исходников за выбранный месяц."),
                ("Собрать из папки…", "Показывает структуру папок и предлагает выбрать каталог с исходниками."),
                ("Обновить ссылки", "Повторно проверяет наличие отчётов АТС за выбранный месяц."),
                ("Сверить с АТС", "Сопоставляет ссылки АТС с файлами на диске и сохраняет результат проверки в CSV."),
            ),
        )
        guide_page(
            "По источникам",
            "Выберите один источник и месяц. Для узловых цен можно задать диапазон дат. "
            "Кнопки сборки на этой вкладке создают XLSX только по выбранному источнику.",
            (
                ("Скачать", "Сохраняет исходные Excel-файлы по папкам месяца и источника."),
                ("Скачать и собрать XLSX", "Скачивает исходники и сразу собирает книгу."),
                ("Собрать сохранённое / Собрать из папки…", "Использует файлы из настроенной или выбранной папки."),
                ("Собрать ссылки CSV", "Выгружает ссылки выбранного источника без скачивания отчётов."),
                ("Сверить с АТС", "Проверяет наличие и пригодность файлов выбранного источника."),
                ("Скачать и собрать из HTML…", "Использует ссылки из сохранённого каталога АТС и создаёт XLSX за один запуск."),
            ),
        )
        guide_page(
            "Настройки и результат",
            "В «Настройках» укажите папки исходников и сборок, выберите тему и нажмите «Сохранить настройки». "
            "Там же можно включить паузы между запросами, уведомления и перенос использованных исходников "
            "в Корзину после полной проверенной сборки.",
            (
                ("Пропустить / Перезаписать", "При повторном запуске «Пропустить» использует сохранённые файлы. "
                 "Выберите «Перезаписать», чтобы скачать их заново."),
                ("Остановить", "Прерывает текущую операцию. Уже скачанные файлы можно использовать при следующем запуске."),
                ("Посмотреть результат", "Открывает сохранённую книгу Excel или CSV."),
                ("Папка результата", "Открывает каталог с файлами текущей операции."),
                ("Ход работы / Открыть журнал", "Показывает сообщения в окне или открывает подробный файл журнала."),
            ),
        )
        guide_page(
            "Доступ к часам АТС",
            "Часы пиковой нагрузки скачиваются из личного кабинета АТС за выбранный месяц. "
            "Если отчёты ещё не опубликованы, общую книгу можно собрать из доступных данных после подтверждения.",
            (
                ("Сохранение реквизитов",
                 "Администратор вводит код участника, пользователя и пароль в «Настройки → Доступ к часам АТС → "
                 "Ввести реквизиты…» и нажимает «Сохранить настройки». Windows хранит реквизиты в зашифрованном "
                 "виде. При повторном открытии поля пустые."),
                ("Личные учётки на терминале",
                 "Лицензия выдана на терминал. Один файл лицензии можно установить в каждом профиле Windows. "
                 "Реквизиты АТС сохраняются отдельно в профиле, из которого запускается загрузка. "
                 "Если реквизитов нет, доступны открытые отчёты и сборка из сохранённых файлов."),
                ("Доступ к Excel-файлам",
                 "Сохранённые исходники и сборки можно открыть без входа в АТС. "
                 "Доступ к файлам определяется правами на папку."),
            ),
        )
        sources = guide_page(
            "Страницы АТС",
            "Для ручной проверки часов откройте «Вход в личный кабинет АТС», а после входа — «Каталог часов "
            "пиковой нагрузки». Если месяц отсутствует в каталоге, проверьте его позже после публикации. "
            "Подробности загрузки смотрите в журнале программы.",
            (),
        )
        for title, url in (
            ("Узловые цены · первая ценовая зона", ats_core.page_url()),
            (ats_month.CATALOG_NAMES[ats_month.PRICES], ats_month.ROOT + ats_month.PRICES),
            ("Вход в личный кабинет АТС", ats_peak.LOGIN_URL),
            ("Каталог часов пиковой нагрузки", ats_month.catalog_url(ats_month.PEAK)),
        ):
            ttk.Button(sources, text=title, cursor="hand2", command=lambda target=url: self.open_log_target(target)).pack(
                fill="x", pady=(0, 4)
            )
        close = ttk.Button(content, text="Закрыть", command=dialog.destroy, style="Primary.TButton")
        close.pack(anchor="e", pady=(18, 0))
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.update_idletasks()
        x = self.root.winfo_rootx() + max(0, (self.root.winfo_width() - dialog.winfo_reqwidth()) // 2)
        y = self.root.winfo_rooty() + max(0, (self.root.winfo_height() - dialog.winfo_reqheight()) // 2)
        dialog.geometry(f"+{x}+{y}")
        dialog.deiconify()
        dialog.wait_visibility()
        dialog.grab_set()
        close.focus_set()

    def toggle_log(self):
        if self.show_log.get():
            self.log_frame.grid()
            self.root.minsize(800, 720)
        else:
            self.log_frame.grid_remove()
            self.root.minsize(800, 625)

    def change_source(self):
        kind = self.source_choice.get()
        self.chosen_detail.set(self.SOURCE_DETAIL[kind])
        self.show_link_status()
        file_count = self.range_file_count if kind == workflow.DAILY and self.range_enabled.get() else self.month_file_count[kind]
        self.selected_file_count.configure(textvariable=file_count)
        self.range_fields.pack_forget()
        self.range_toggle.pack_forget()
        self.single_month_row.pack_forget()
        self.catalog_button.pack_forget()
        if kind == workflow.DAILY:
            self.range_toggle.pack(anchor="w", before=self.single_actions)
            if self.range_enabled.get():
                self.range_fields.pack(anchor="w", before=self.single_actions)
            else:
                self.single_month_row.pack(fill="x", pady=(0, 7), before=self.range_toggle)
        else:
            self.single_month_row.pack(fill="x", pady=(0, 7), before=self.single_actions)
            self.catalog_button.pack(side="left")
        self.schedule_file_count()

    def dates(self, allow_range=False):
        if allow_range and self.range_enabled.get():
            try:
                first, last = (datetime.strptime(value.get().strip(), "%d.%m.%Y").date()
                               for value in (self.start, self.end))
            except ValueError as error:
                raise ValueError("Введите даты в формате ДД.ММ.ГГГГ.") from error
            if first > last:
                raise ValueError("Дата начала позже даты окончания.")
            return first, last
        try:
            year = int(self.year.get())
            month = ats_core.MONTHS.index(self.month.get()) + 1
        except ValueError as error:
            raise ValueError("Выберите месяц и укажите год числом.") from error
        if not 2000 <= year <= 2099:
            raise ValueError("Укажите год между 2000 и 2099.")
        return ats_core.month_range(year, month)

    def show_link_status(self):
        kind = self.source_choice.get()
        if kind == workflow.DAILY and self.range_enabled.get():
            text = "Для диапазона дат используйте «Собрать ссылки CSV»."
        else:
            text = self.link_status[kind]
        self.selected_link_status.set(text)

    def cancel_file_count(self):
        if self.file_refresh is not None:
            self.root.after_cancel(self.file_refresh)
            self.file_refresh = None
        if self.file_check is not None:
            self.file_check.set()
            self.file_check = None

    def schedule_file_count(self, *_):
        self.cancel_file_count()
        self.available_files.clear()
        self.update_saved_buttons()
        for label in (*self.month_file_count.values(), self.range_file_count):
            label.set("На диске: —")
        source = Path(self.source_root.get().strip()).expanduser()
        if not source.is_absolute():
            return
        periods = {}
        try:
            period = self.dates()
            periods.update({kind: (kind, *period) for kind in self.month_file_count})
        except ValueError:
            pass
        if self.source_choice.get() == workflow.DAILY and self.range_enabled.get():
            try:
                periods["range"] = (workflow.DAILY, *self.dates(allow_range=True))
            except ValueError:
                pass
        if periods:
            self.file_refresh = self.root.after(250, self.start_file_count, source, periods)

    def start_file_count(self, source, periods):
        self.file_refresh = None
        self.file_check = stop = threading.Event()
        threading.Thread(target=self.check_file_counts, args=(source, periods, stop), daemon=True).start()

    def check_file_counts(self, source, periods, stop):
        counts = {}
        for key, (kind, first, last) in periods.items():
            try:
                count = workflow.count_saved_files(kind, first, last, source, stop)
                counts[key] = count
            except ats_core.Stopped:
                return
            except OSError:
                counts[key] = None
        if not stop.is_set():
            self.events.put(("file_check", (stop, counts)))

    def cancel_link_check(self):
        was_checking = self.link_refresh is not None or self.link_check is not None
        if self.link_refresh is not None:
            self.root.after_cancel(self.link_refresh)
            self.link_refresh = None
        if self.link_check is not None:
            self.link_check.set()
            self.link_check = None
        if was_checking:
            self.clear_running_button()

    def schedule_link_refresh(self, *change):
        self.cancel_link_check()
        if self.stop is not None:
            return
        self.schedule_file_count()
        if change:
            self.result_path = self.result_folder = self.journal_path = None
            self.set_controls(False)
        for kind, label in self.source_status.items():
            self.link_status[kind] = "Ссылки ещё не проверены"
            label.set(self.link_status[kind])
        self.show_link_status()
        try:
            first, last = self.dates()
        except ValueError:
            self.status.set("Укажите отчётный месяц и год.")
            return
        self.status.set("Проверяю наличие отчётов за выбранный месяц.")
        self.link_refresh = self.root.after(650, self.start_link_check, first, last)
        self.mark_running_button()

    def start_link_check(self, first, last):
        self.link_refresh = None
        self.link_check = stop = threading.Event()
        for kind, label in self.source_status.items():
            self.link_status[kind] = "Ищу ссылки…"
            label.set(self.link_status[kind])
            threading.Thread(target=self.check_links, args=(kind, first, last, stop, self.gentle.get()), daemon=True).start()
        self.show_link_status()

    def check_links(self, kind, first, last, stop, gentle):
        try:
            with ats_core.paced_requests(gentle):
                text = workflow.preview_links(kind, first, last, stop)
        except ats_core.Stopped:
            return
        except ats_core.ServiceLimited as error:
            text = str(error)
        except (OSError, ValueError, ats_core.NetworkError) as error:
            text = str(error) if kind == ats_month.PEAK else "Ссылки недоступны"
        if not stop.is_set():
            self.events.put(("link_check", (stop, kind, text)))

    def choose_folder(self, variable, title):
        current = Path(variable.get())
        initial = current if current.is_dir() and current.is_absolute() else Path.home()
        chosen = filedialog.askdirectory(parent=self.root, initialdir=initial, title=title)
        if chosen:
            variable.set(str(Path(chosen)))
            self.status.set(f"{title} изменена. Настройки сохранятся при запуске операции.")

    def get_settings(self):
        return workflow.Settings(self.source_root.get().strip(), self.output_root.get().strip(),
                                 self.recycle.get(), self.popup.get(), self.theme_key(), self.gentle.get())

    def save_settings(self):
        try:
            settings = self.get_settings()
            workflow.check_roots(settings)
            workflow.store_settings(settings)
            self.status.set("Настройки сохранены.")
        except (ValueError, OSError) as error:
            messagebox.showerror("Не удалось сохранить настройки", str(error), parent=self.root)

    def confirm_cleanup(self):
        if self.recycle.get() and not messagebox.askyesno(
            "Хранение исходников",
            "После полной проверенной сборки использованные исходники будут перемещены в Корзину. Включить?",
            parent=self.root,
        ):
            self.recycle.set(False)

    def launch_all(self):
        try:
            first, last = self.dates()
        except ValueError as error:
            messagebox.showerror("Период", str(error), parent=self.root)
            return
        self.run_download(first, last, True, tuple(ats_month.SOURCES), assemble=True)

    def build_saved_month(self):
        try:
            first, last = self.dates()
        except ValueError as error:
            messagebox.showerror("Период", str(error), parent=self.root)
            return
        self.run_job(first, last, lambda settings, source, output, stop, notify:
                     workflow.build_saved_month(first, last, source, output, settings, stop, notify,
                                                choose_duplicate=self.duplicate_choice(stop),
                                                confirm_missing=self.missing_source_choice(stop, first)),
                     active=tuple(workflow.SOURCE_NAMES), verify_source=False)

    def launch_reconcile(self, kind=None):
        try:
            first, last = self.dates(allow_range=kind == workflow.DAILY)
        except ValueError as error:
            messagebox.showerror("Период", str(error), parent=self.root)
            return
        kinds = (kind,) if kind else tuple(workflow.SOURCE_NAMES)
        self.run_job(first, last, lambda settings, source, output, stop, notify:
                     workflow.reconcile(first, last, kinds, source, output, stop, notify),
                     active=kinds, verify_source=False)

    def launch_source(self, operation):
        kind = self.source_choice.get()
        daily = kind == workflow.DAILY
        try:
            first, last = self.dates(allow_range=daily)
        except ValueError as error:
            messagebox.showerror("Период", str(error), parent=self.root)
            return
        if operation == "build":
            return self.run_job(first, last, lambda settings, source, output, stop, notify:
                                workflow.build_saved_source(kind, first, last, source, output, settings, stop, notify,
                                                            choose_duplicate=self.duplicate_choice(stop)),
                                active=(kind,), verify_source=False)
        self.run_download(first, last, daily, () if daily else (kind,),
                          assemble=operation == "download-build", links_only=operation == "links", source_kind=kind)

    def initial_folder(self):
        path = Path(self.source_root.get()).expanduser()
        return path if path.is_dir() and path.is_absolute() else Path.home()

    def select_catalog(self):
        kind = self.source_choice.get()
        try:
            first, last = self.dates()
        except ValueError as error:
            messagebox.showerror("Период", str(error), parent=self.root)
            return
        catalogs = self.ask_catalog(kind, first)
        if catalogs:
            self.run_download(first, last, False, (kind,), assemble=True, catalogs=catalogs, source_kind=kind)

    def ask_catalog(self, kind, month, error=None):
        source = workflow.SOURCE_NAMES[kind]
        if error and not messagebox.askyesno(
            "Каталог АТС недоступен",
            f"{source} · {month:%m.%Y}\n{error}\n\nВыбрать сохранённый HTML и продолжить сборку?",
            parent=self.root,
        ):
            return ()
        names = filedialog.askopenfilenames(
            parent=self.root, title=f"Сохранённая страница АТС · {source} · {month:%m.%Y}",
            filetypes=[("Страница HTML", "*.html *.htm")],
        )
        return tuple(map(Path, names))

    def run_download(self, first, last, daily, monthly, *, assemble=False, links_only=False, catalogs=(), source_kind=None):
        active = ((workflow.DAILY,) if daily else ()) + monthly

        def action(settings, source, output, stop, notify):
            choice = None

            def on_existing(path):
                nonlocal choice
                if choice is None:
                    choice = self.request_job_choice(stop, self.ask_existing, path)
                    labels = {"replace": "Перезаписывать", "skip": "Пропускать", None: "Отменить загрузку"}
                    notify("log", f"Решение для существующих файлов · {labels[choice]}.")
                return choice

            if not links_only:
                for kind in active:
                    paths = workflow.saved_source_files(kind, first, last, source, stop)
                    existing = next(iter(paths), None)
                    if existing is not None:
                        if on_existing(existing) is None:
                            stop.set()
                        ats_core.ensure_running(stop)
                        break
            def pick_catalog(kind, month, error):
                if kind == ats_month.PEAK and source_kind is None:
                    return ()
                return self.request_job_choice(stop, self.ask_catalog, kind, month, error)

            return workflow.download(
                first, last, daily, monthly, assemble, links_only, catalogs,
                settings, source, output, stop, notify, source_kind=source_kind,
                on_existing=None if links_only else on_existing,
                choose_duplicate=self.duplicate_choice(stop),
                on_missing_catalog=pick_catalog if assemble and not catalogs else None,
                confirm_missing=self.missing_source_choice(stop, first) if assemble and source_kind is None else None,
            )

        self.run_job(first, last, action, active=active, verify_source=not links_only)

    def request_job_choice(self, stop, prompt, *args):
        reply = queue.Queue(maxsize=1)
        self.events.put(("job_choice", (stop, reply, prompt, args)))
        while not stop.is_set():
            try:
                return reply.get(timeout=0.1)
            except queue.Empty:
                continue
        return None

    def missing_source_choice(self, stop, month):
        return lambda sources: self.request_job_choice(stop, self.ask_missing_sources, month, sources)

    def ask_missing_sources(self, month, sources):
        listing = "\n".join(f"• {source}" for source in sources)
        return messagebox.askyesno(
            "Неполная сборка",
            f"За {month:%m.%Y} нет данных по направлениям:\n\n{listing}\n\n"
            "Пропустить эти направления и продолжить сборку из доступных данных?",
            default=messagebox.NO, parent=self.root,
        )

    def duplicate_choice(self, stop):
        return lambda day, paths: self.request_job_choice(stop, self.ask_duplicate, day, paths)

    def ask_duplicate(self, day, paths):
        listing = "\n\n".join(f"{index}. {path}" for index, path in enumerate(paths, 1))
        index = simpledialog.askinteger(
            "Разные отчёты за одну дату",
            f"За {day:%d.%m.%Y} найдены разные файлы. Введите номер исходника для сборки.\n\n{listing}",
            minvalue=1, maxvalue=len(paths), parent=self.root,
        )
        return paths[index - 1] if index is not None else None

    def ask_existing(self, path):
        dialog = tk.Toplevel(self.root)
        dialog.title("Повторная загрузка")
        dialog.transient(self.root)
        dialog.resizable(False, False)
        panel = ttk.Frame(dialog, padding=18, style="Dialog.TFrame")
        panel.pack(fill="both", expand=True)
        ttk.Label(panel, text="Файл уже есть в папке", style="Section.TLabel").pack(anchor="w")
        ttk.Label(panel, text=path.name, wraplength=450, style="Panel.TLabel").pack(anchor="w", pady=(8, 0))
        ttk.Label(panel, text="Выбор действует на всю загрузку. Если пропустить существующие файлы, "
                              "программа продолжит скачивать только отсутствующие.",
                  style="PanelMuted.TLabel", wraplength=450).pack(anchor="w", pady=(8, 12))
        buttons = self.panel(panel)
        buttons.pack(anchor="e")
        choice = None

        def finish(value):
            nonlocal choice
            choice = value
            dialog.destroy()

        for text, value in (("Перезаписать", "replace"), ("Пропустить", "skip"), ("Отмена", None)):
            button = ttk.Button(buttons, text=text, command=lambda decision=value: finish(decision))
            button.pack(side="left", padx=(4, 0))
            if value == "skip":
                button.focus_set()
        dialog.bind("<Escape>", lambda _: finish(None))
        dialog.wait_visibility()
        dialog.grab_set()
        dialog.wait_window()
        return choice

    def select_report_folder(self, kind=None):
        try:
            first, last = self.dates(allow_range=kind == workflow.DAILY)
        except ValueError as error:
            messagebox.showerror("Период", str(error), parent=self.root)
            return
        active = (kind,) if kind else tuple(workflow.SOURCE_NAMES)
        month = ats_core.month_folder(first)
        examples = {
            workflow.DAILY: f"{first:%Y%m%d}_eur_big_nodes_prices_pub.xls",
            ats_month.PRICES: f"…_{first:%m%Y}_gtp_1st_stage.xls",
            ats_month.PEAK: f"{first:%Y%m%d}_УЧАСТНИК_01_calcfacthour.xlsx",
        }
        structure = "\n".join(f"    {workflow.SOURCE_NAMES[key]} / {examples[key]}" for key in active)
        choices = f"Выберите папку «Исходники» или «{month}»."
        if kind:
            choices += f" Можно выбрать и папку «{workflow.SOURCE_NAMES[kind]}»."
        if first.replace(day=1) != last.replace(day=1):
            choices += " Для нескольких месяцев выберите «Исходники» с папками каждого месяца."
        accepted = messagebox.askokcancel(
            "Собрать из папки",
            f"{choices}\n\nИсходники / {month} /\n{structure}\n\n"
            "Нужны исходные отчёты АТС в XLS или XLSX с оригинальными именами. "
            "Готовый XLSX будет сохранён в папку сборок из настроек.",
            parent=self.root,
        )
        if not accepted:
            return
        folder = filedialog.askdirectory(parent=self.root, initialdir=self.initial_folder(),
                                         title="Выберите папку с отчётами АТС", mustexist=True)
        if not folder:
            return
        selected = Path(folder)

        def action(settings, source, output, stop, notify):
            notify("log", f"Папка для сборки: {selected}")
            settings = replace(settings, recycle=False)
            if kind:
                return workflow.build_saved_source(kind, first, last, selected, output, settings, stop, notify,
                                                   selected_folder=True, choose_duplicate=self.duplicate_choice(stop))
            return workflow.build_saved_month(first, last, selected, output, settings, stop, notify,
                                              selected_folder=True, choose_duplicate=self.duplicate_choice(stop),
                                              confirm_missing=self.missing_source_choice(stop, first))

        self.run_job(first, last, action, active=active, verify_source=False)

    def run_job(self, first, last, action, active=(), verify_source=True):
        if self.stop is not None:
            return
        self.cancel_link_check()
        for kind, label in self.link_status.items():
            if label == "Ищу ссылки…":
                self.link_status[kind] = "Ссылки ещё не проверены"
        self.show_link_status()
        settings = self.get_settings()
        self.job_popup = settings.popup
        self.stop = threading.Event()
        self.result_path = self.result_folder = self.journal_path = None
        try:
            self.job_uses_selected_month = (first, last) == self.dates()
        except ValueError:
            self.job_uses_selected_month = False
        self.running_sources = tuple(active) if self.job_uses_selected_month else ()
        for kind, label in self.source_status.items():
            label.set("В очереди" if kind in self.running_sources else self.link_status[kind])
        self.set_controls(True)
        self.mark_running_button()
        self.progress_started = perf_counter()
        self.progress_phase = None
        self.progress.configure(mode="indeterminate", value=0)
        self.progress.start(13)
        self.progress_detail.set("Оцениваю время выполнения…")
        self.log.configure(state="normal")
        for tag in self.log_links:
            self.log.tag_delete(tag)
        self.log_links.clear()
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self.status.set("Проверяю рабочие папки…")
        threading.Thread(target=self.work, args=(first, last, action, settings, self.stop, verify_source), daemon=True).start()

    @staticmethod
    def elapsed_text(seconds):
        minutes, remainder = divmod(round(seconds, 1), 60)
        duration = f"{int(minutes)} мин " if minutes else ""
        return f"Время выполнения: {duration}{remainder:.1f} с."

    def work(self, first, last, action, settings, stop, verify_source=True):
        started = perf_counter()

        def emit(kind, message):
            self.events.put((kind, message))

        try:
            source, target = workflow.check_roots(settings, verify_source=verify_source)
            workflow.store_settings(settings)
            output = workflow.scope_folder(target, first, last)
            with workflow.open_journal(output) as journal:
                emit("journal", Path(journal.name))
                def notify(kind, message):
                    if kind in ("progress_units", "download_units"):
                        emit(kind, message)
                        return
                    event_message = message
                    label = {"progress": "ШАГ", "source": "ИСТОЧНИК", "detail": "ДЕТАЛИ",
                             "log": "СОБЫТИЕ", "error": "ОШИБКА"}.get(kind, kind)
                    if kind == "source":
                        key, _, state = message.partition("|")
                        message = f"{workflow.SOURCE_NAMES.get(key, key)} · {state}"
                    journal.write(f"{datetime.now():%Y-%m-%d %H:%M:%S.%f}"[:-3]
                                  + f" · {label} · {message}\n")
                    if kind != "detail":
                        emit(kind, event_message)
                notify("log", f"Журнал: {journal.name}")
                notify("log", f"Период {first:%d.%m.%Y}–{last:%d.%m.%Y}. Исходники: {source}. Сборки: {output}.")
                notify("detail", f"Версия {APP_VERSION}. Запуск: {sys.executable}. {self.icon_status} "
                       f"Уведомления об ошибках: {settings.popup}. "
                       f"Перемещение в Корзину после полной сборки: {settings.recycle}. "
                       f"Щадящая загрузка: {settings.gentle}.")

                try:
                    with ats_core.paced_requests(settings.gentle):
                        result = action(settings, source, output, stop, notify)
                except ats_core.Stopped:
                    elapsed = perf_counter() - started
                    notify("log", f"Операция остановлена. {self.elapsed_text(elapsed)}")
                    emit("stopped", f"Операция остановлена. См. журнал. {self.elapsed_text(elapsed)}")
                except Exception as error:
                    notify("error", f"Ошибка через {perf_counter() - started:.1f} с · {type(error).__name__}: {error}")
                    if not isinstance(error, (ValueError, OSError, ats_core.NetworkError, ats_core.ServiceLimited)):
                        notify("detail", traceback.format_exc().rstrip())
                    emit("fatal", f"{error}\n{self.elapsed_text(perf_counter() - started)}")
                else:
                    result["journal"] = Path(journal.name)
                    result["elapsed"] = perf_counter() - started
                    final = result.get("path") or result.get("csv")
                    outcome = ("Остановлено" if result.get("stopped") or result.get("limited") else "Готово с замечаниями"
                               if result.get("partial") or result.get("errors") or result.get("cleanup_errors") else "Готово")
                    notify("log", f"{outcome} · время {perf_counter() - started:.1f} с · "
                           f"результат: {final or result.get('folder') or 'см. журнал'}.")
                    emit("done", result)
        except (ValueError, OSError) as error:
            emit("error", f"Ошибка подготовки: {error}")
            emit("fatal", f"{error}\n{self.elapsed_text(perf_counter() - started)}")

    def set_controls(self, running):
        for widget in self.editable:
            widget.configure(state="disabled" if running else "normal")
        for widget in self.readonly:
            widget.configure(state="disabled" if running else "readonly")
        self.stop_button.configure(state="normal" if running else "disabled")
        self.update_saved_buttons()
        if self.running_button is not None:
            self.running_button[0].configure(state="disabled")
        if not running and self.result_path and self.result_path.is_file():
            self.open_result.pack(side="left", before=self.open_folder_button, padx=(0, 7))
        else:
            self.open_result.pack_forget()
        self.open_folder_button.configure(state="normal" if self.result_folder else "disabled")
        self.open_journal_button.configure(state="normal" if self.journal_path else "disabled")

    def update_saved_buttons(self):
        key = self.source_choice.get()
        if key == workflow.DAILY and self.range_enabled.get():
            key = "range"
        has_month = any(self.available_files.get(kind) for kind in workflow.SOURCE_NAMES)
        self.build_saved_all_button.configure(state="normal" if self.stop is None and has_month else "disabled")
        has_source = self.available_files.get(key)
        self.build_saved_source_button.configure(state="normal" if self.stop is None and has_source else "disabled")

    def request_stop(self):
        if self.stop is not None:
            self.stop.set()
            self.stop_button.configure(state="disabled")
            self.status.set("Останавливаю…")

    def set_progress_units(self, phase, done, total, *, downloaded=None, downloaded_bytes=0, first_seconds=None):
        if self.progress_phase != phase or done == 0:
            self.progress_phase = phase
            self.progress_phase_started = perf_counter()
            self.progress.stop()
            self.progress.configure(mode="determinate" if total else "indeterminate", maximum=total or 100, value=0)
            if not total:
                self.progress.start(13)
        self.progress_units = (done, total)
        self.progress_downloading = downloaded is not None
        if self.progress_downloading:
            size = f"{downloaded_bytes / 1_000_000:.1f}".replace(".", ",")
            self.download_count.set(f"Скачано всего: {size} МБ · файлов: {downloaded}/{total}")
            self.download_counter.grid()
        else:
            self.download_counter.grid_remove()
        self.download_eta = None
        if self.progress_downloading and first_seconds is not None and done < total:
            self.download_eta = datetime.now() + timedelta(seconds=first_seconds * (total - done))
        if total:
            self.progress.configure(value=done)
        self.refresh_progress_text()

    def refresh_progress_text(self):
        elapsed = perf_counter() - self.progress_started
        if self.progress_phase is None:
            self.progress_detail.set(f"Подготовка · {self.elapsed_text(elapsed)}")
            return
        done, total = self.progress_units
        text = f"{self.progress_phase} · {100 * done / total:.0f}% этапа" if total else self.progress_phase
        eta = self.download_eta
        now = datetime.now()
        if not self.progress_downloading and 0 < done < total:
            seconds = (perf_counter() - self.progress_phase_started) * (total - done) / done
            if seconds < 86400:
                eta = now + timedelta(seconds=seconds)
        if eta is not None and eta >= now:
            clock = "%d.%m %H:%M" if eta.date() != now.date() else "%H:%M:%S"
            text += f" · окончание этапа ≈ {eta:{clock}}"
        elif self.progress_downloading and done < total:
            text += " · ожидаю первый файл для оценки" if eta is None else " · оценка уточняется"
        self.progress_detail.set(f"{text} · {self.elapsed_text(elapsed)}")

    def close(self):
        self.cancel_link_check()
        self.cancel_file_count()
        if self.stop is not None:
            self.closing = True
            self.request_stop()
        else:
            self.root.destroy()

    def open_path(self, path):
        try:
            os.startfile(str(path))
        except OSError as error:
            messagebox.showerror("Не удалось открыть", str(error), parent=self.root)

    def show_result(self):
        self.open_path(self.result_path)

    def show_output_folder(self):
        self.open_path(self.result_folder)

    def show_journal(self):
        self.open_path(self.journal_path)

    def update_events(self):
        for _ in range(150):
            try:
                kind, value = self.events.get_nowait()
            except queue.Empty:
                break
            if kind == "progress" and self.stop and not self.stop.is_set():
                self.status.set(value)
            elif kind == "progress_units" and self.stop and not self.stop.is_set():
                self.set_progress_units(*value)
            elif kind == "download_units" and self.stop and not self.stop.is_set():
                phase, done, total, first_seconds, downloaded, downloaded_bytes = value
                self.set_progress_units(phase, done, total, downloaded=downloaded,
                                        downloaded_bytes=downloaded_bytes, first_seconds=first_seconds)
            elif kind == "job_choice":
                request, reply, prompt, args = value
                if request is self.stop and not request.is_set():
                    reply.put(prompt(*args))
            elif kind == "link_check":
                request, key, text = value
                if request is self.link_check:
                    self.link_status[key] = text
                    self.source_status[key].set(text)
                    self.show_link_status()
                    if all(label != "Ищу ссылки…" for label in self.link_status.values()):
                        self.status.set("Проверка ссылок завершена. Результат показан по источникам.")
                        self.link_check = None
                        self.clear_running_button()
            elif kind == "file_check":
                request, counts = value
                if request is self.file_check:
                    self.file_check = None
                    self.available_files = counts
                    for key, count in counts.items():
                        label = self.range_file_count if key == "range" else self.month_file_count[key]
                        label.set(f"На диске: {count}" if count is not None else "Папка недоступна")
                    self.update_saved_buttons()
            elif kind == "source":
                key, _, text = value.partition("|")
                if key in self.source_status and self.job_uses_selected_month:
                    self.source_status[key].set(text)
                    if text.startswith(("Ссылок:", "Список недоступен")):
                        self.link_status[key] = text
                        self.show_link_status()
            elif kind == "journal":
                self.journal_path = value
                self.open_journal_button.configure(state="normal")
            elif kind in ("log", "error"):
                self.append_log(kind, value)
            elif kind in ("done", "fatal", "stopped"):
                self.stop = None
                self.clear_running_button()
                self.progress.stop()
                completed = kind == "done" and not (value.get("stopped") or value.get("limited"))
                self.progress.configure(mode="determinate", maximum=100, value=100 if completed else 0)
                self.progress_detail.set("")
                self.download_counter.grid_remove()
                if kind == "done" and "path" in value:
                    self.result_path = value["path"]
                    summary = "XLSX собран."
                    if value.get("partial"):
                        summary = "XLSX собран частично. См. журнал."
                    if value.get("errors"):
                        summary += f" Ошибок загрузки: {value['errors']}."
                    if value.get("skipped_reports"):
                        summary += f" Файлов вне сводной книги: {value['skipped_reports']}."
                    if value.get("missing"):
                        summary += f" Отсутствующих часов в исходниках: {value['missing']}."
                    if value.get("missing_points"):
                        summary += f" Пропусков в месячных данных: {value['missing_points']}."
                    if value.get("omitted_sources"):
                        summary += " Без листов по источникам: " + ", ".join(value["omitted_sources"]) + "."
                    if value.get("cleanup_errors"):
                        summary += f" Не удалось переместить в Корзину: {value['cleanup_errors']}. См. журнал."
                    if value.get("cleanup_stopped"):
                        summary += " Перемещение в Корзину остановлено."
                    self.status.set(summary)
                elif kind == "done" and value.get("limited"):
                    self.result_path = value["csv"]
                    summary = value["limited"]
                    if "ready_count" in value:
                        summary += f"\nФайлов готово: {value['ready_count']}."
                    if value.get("ready_count"):
                        summary += " При повторном запуске выберите «Пропустить»."
                    self.status.set(f"{summary}\nCSV: {self.result_path.name}")
                elif kind == "done" and "message" in value:
                    self.result_path = value.get("csv")
                    self.status.set(value["message"])
                elif kind == "done":
                    self.result_path = value["csv"]
                    if value["stopped"]:
                        heading = "Остановлено."
                    elif value["network_stopped"]:
                        heading = "Выгрузка прервана из-за ошибок АТС или соединения."
                    else:
                        heading = "Готово."
                    self.status.set(f"{heading} Ссылок {value['links']} из {value['total']}, "
                                    f"скачано {value['saved']}, перезаписано {value.get('replaced', 0)}, "
                                    f"использовано из папки {value['existing']}."
                                    + (f" Ошибок: {value['errors']}." if value['errors'] else "")
                                    + f"\nCSV: {self.result_path.name}")
                elif kind == "stopped":
                    self.status.set(value)
                else:
                    self.status.set("Ошибка: " + value)
                if kind == "done":
                    self.status.set(f"{self.status.get()}\n{self.elapsed_text(value['elapsed'])}")
                    self.result_folder = value.get("folder") or (
                        self.result_path.parent if self.result_path else
                        self.journal_path.parent.parent if self.journal_path else None
                    )
                elif self.journal_path:
                    self.result_folder = self.journal_path.parent.parent
                for key in self.running_sources:
                    self.source_status[key].set(self.link_status[key])
                self.set_controls(False)
                if self.closing:
                    self.root.destroy()
                    return
                self.schedule_file_count()
                warning = kind == "fatal" or (kind == "done" and any(value.get(key) for key in
                    ("partial", "errors", "network_stopped", "cleanup_errors")))
                if warning:
                    self.show_log.set(True)
                    self.toggle_log()
                    if self.log.tag_ranges("log_error"):
                        self.log.see("log_error.first")
                if self.job_popup and warning:
                    if self.open_result.winfo_manager():
                        self.show_result_dialog(warning)
                    else:
                        messagebox.showwarning("Результат АТС", self.status.get(), parent=self.root)
        if self.stop and not self.stop.is_set():
            self.refresh_progress_text()
        self.root.after(100, self.update_events)

    def show_result_dialog(self, warning):
        dialog = tk.Toplevel(self.root)
        dialog.title("Результат АТС")
        dialog.transient(self.root)
        dialog.resizable(False, False)
        panel = ttk.Frame(dialog, padding=18, style="Dialog.TFrame")
        panel.pack(fill="both", expand=True)
        title = "Операция завершена с замечаниями" if warning else "Результат сохранён"
        ttk.Label(panel, text=title, style="Section.TLabel").pack(anchor="w")
        ttk.Label(panel, text=self.status.get(), wraplength=450, style="Panel.TLabel").pack(anchor="w", pady=(9, 12))
        actions = self.panel(panel)
        actions.pack(anchor="e")
        ttk.Button(actions, text="Посмотреть результат", command=self.show_result, style="Primary.TButton").pack(side="left")
        close = ttk.Button(actions, text="Закрыть", command=dialog.destroy)
        close.pack(side="left", padx=(7, 0))
        dialog.bind("<Escape>", lambda _: dialog.destroy())
        dialog.wait_visibility()
        dialog.grab_set()
        close.focus_set()


def start_with_license(root):
    root.withdraw()
    try:
        public_key = ats_license.load_public_key()
        computer = ats_license.windows_code()
        destination = ats_license.installed_license_path()
    except ats_license.LicenseError as error:
        messagebox.showerror("Активация «Отчётов АТС»", str(error), parent=root)
        root.destroy()
        return False

    def open_app():
        App(root)
        root.deiconify()

    try:
        ats_license.verify_license(ats_license.read_license(destination), computer, public_key)
    except FileNotFoundError:
        initial_status = "Лицензия для этого компьютера ещё не установлена."
    except ats_license.LicenseError as error:
        initial_status = str(error)
    except OSError:
        initial_status = "Не удалось прочитать установленную лицензию."
    else:
        open_app()
        return True

    root.title("Активация «Отчётов АТС»")
    root.resizable(False, False)
    panel = ttk.Frame(root, padding=20)
    panel.pack(fill="both", expand=True)
    ttk.Label(panel, text="Активация «Отчётов АТС»", font="TkHeadingFont").pack(anchor="w")
    ttk.Label(panel, text="Передайте код компьютера администратору ООО «ПРОФИТ». "
              "Затем выберите полученный файл лицензии.", wraplength=560, justify="left").pack(
        anchor="w", pady=(8, 12),
    )
    display = ats_license.display_code(computer)
    code = tk.StringVar(root, value=display)
    ttk.Entry(panel, textvariable=code, state="readonly", font="TkFixedFont", width=len(display) + 2).pack(fill="x")
    status = tk.StringVar(root, value=initial_status)
    ttk.Label(panel, textvariable=status, wraplength=560, justify="left").pack(anchor="w", pady=(10, 0))

    def copy_code():
        root.clipboard_clear()
        root.clipboard_append(display)
        status.set("Код скопирован.")

    def select_license():
        filename = filedialog.askopenfilename(parent=root, title="Выберите лицензию",
                                              filetypes=[("Лицензия АТС", "*.atslic")])
        if not filename:
            return
        try:
            ats_license.install_license(Path(filename), destination, computer, public_key)
        except (OSError, ats_license.LicenseError) as error:
            status.set(f"Лицензия не установлена. {error}")
            return
        panel.destroy()
        root.resizable(True, True)
        open_app()

    actions = ttk.Frame(panel)
    actions.pack(fill="x", pady=(16, 0))
    ttk.Button(actions, text="Скопировать код", command=copy_code).pack(side="left", padx=(0, 8))
    ttk.Button(actions, text="Выбрать лицензию…", command=select_license).pack(side="left")
    ttk.Button(actions, text="Закрыть", command=root.destroy).pack(side="right")
    root.deiconify()
    return True


def main():
    if os.name == "nt":
        import ctypes

        app_id = ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID
        app_id.argtypes = (ctypes.c_wchar_p,)
        app_id.restype = ctypes.c_long
        app_id("Profit.ATS.Reports")
    root = tk.Tk()
    if start_with_license(root):
        root.mainloop()


if __name__ == "__main__":
    main()
