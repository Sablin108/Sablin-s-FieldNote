import sqlite3
import tkinter as tk
from tkinter import ttk
from pathlib import Path
import ctypes


WINDOW_WIDTH = 1280
WINDOW_HEIGHT = 800

COLORS = {
    "window": "#111827",
    "sidebar": "#0B1220",
    "sidebar_text": "#F8FAFC",
    "sidebar_muted": "#94A3B8",
    "surface": "#1A2435",
    "surface_alt": "#202B3D",
    "border": "#334155",
    "text": "#F1F5F9",
    "muted": "#A6B0C0",
    "accent": "#7C9CF5",
    "accent_hover": "#94ACF7",
}

DB_PATH = Path(__file__).resolve().parent / "fieldnote.db"


class FieldHint(tk.Label):
    def __init__(self, parent, text, hint, **kwargs):
        super().__init__(
            parent,
            text=text,
            background=COLORS["surface"],
            foreground=COLORS["text"],
            font=("Segoe UI", 10),
            **kwargs,
        )
        self.hint = hint
        self.bind("<Enter>", self._show_hint)
        self.bind("<Leave>", self._hide_hint)
        self.tooltip = None

    def _show_hint(self, _event):
        if self.tooltip:
            return
        x = self.winfo_rootx() + 24
        y = self.winfo_rooty() + 24
        self.tooltip = tk.Toplevel(self)
        self.tooltip.wm_overrideredirect(True)
        self.tooltip.configure(background=COLORS["border"])
        tk.Label(
            self.tooltip,
            text=self.hint,
            background=COLORS["border"],
            foreground=COLORS["text"],
            font=("Segoe UI", 9),
            padx=10,
            pady=7,
            justify="left",
        ).pack()
        self.tooltip.geometry(f"+{x}+{y}")

    def _hide_hint(self, _event):
        if self.tooltip:
            self.tooltip.destroy()
            self.tooltip = None


class FieldNoteApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Sablin's FieldNote")
        self.geometry(f"{WINDOW_WIDTH}x{WINDOW_HEIGHT}")
        self.minsize(980, 680)
        self.configure(background=COLORS["window"])

        try:
            self.tk.call("tk", "scaling", 1.25)
        except tk.TclError:
            pass

        self._configure_styles()
        self._init_database()
        self._build_layout()
        self.bind_all("<Control-KeyPress>", self._paste_from_keyboard)
        self.bind_all("<Control-KeyRelease>", lambda _event: None)
        self.bind_all("<Shift-KeyPress-Insert>", self._paste_from_keyboard)
        self.bind_all("<MouseWheel>", self._on_mousewheel)
        self.bind_all("<Button-4>", self._on_mousewheel)
        self.bind_all("<Button-5>", self._on_mousewheel)
        self.after(100, self._darken_system_title_bar)

    def _paste_from_keyboard(self, event):
        if event.keysym == "Insert" or event.keycode == 86:
            widget = self.focus_get()
            callback = getattr(widget, "_fieldnote_paste_callback", None)
            if callback:
                callback()
                return "break"
        return None

    def _on_mousewheel(self, event):
        widget = event.widget
        while widget is not None and widget is not self.object_canvas:
            widget = getattr(widget, "master", None)
        if widget is None:
            return None

        if getattr(event, "num", None) == 4:
            scroll_units = -1
        elif getattr(event, "num", None) == 5:
            scroll_units = 1
        else:
            scroll_units = int(-event.delta / 120)
            if scroll_units == 0 and event.delta:
                scroll_units = -1 if event.delta > 0 else 1
        self.object_canvas.yview_scroll(scroll_units, "units")
        return "break"

    def _configure_styles(self):
        style = ttk.Style(self)
        style.theme_use("clam")

        style.configure("App.TFrame", background=COLORS["window"])
        style.configure("Sidebar.TFrame", background=COLORS["sidebar"])
        style.configure("Surface.TFrame", background=COLORS["surface"])
        style.configure("Brand.TLabel",
                        background=COLORS["sidebar"],
                        foreground=COLORS["sidebar_text"],
                        font=("Segoe UI", 14, "bold"))
        style.configure("PageTitle.TLabel",
                        background=COLORS["window"],
                        foreground=COLORS["text"],
                        font=("Segoe UI", 24, "bold"))
        style.configure("PageSubtitle.TLabel",
                        background=COLORS["window"],
                        foreground=COLORS["muted"],
                        font=("Segoe UI", 10))
        style.configure("Section.TLabel",
                        background=COLORS["surface"],
                        foreground=COLORS["text"],
                        font=("Segoe UI", 12, "bold"))
        style.configure("EmptyTitle.TLabel",
                        background=COLORS["surface"],
                        foreground=COLORS["text"],
                        font=("Segoe UI", 15, "bold"))
        style.configure("EmptyText.TLabel",
                        background=COLORS["surface"],
                        foreground=COLORS["muted"],
                        font=("Segoe UI", 10),
                        justify="center")
        style.configure("Dark.TEntry",
                        fieldbackground=COLORS["surface_alt"],
                        foreground=COLORS["text"],
                        background=COLORS["surface_alt"],
                        bordercolor=COLORS["border"],
                        lightcolor=COLORS["border"],
                        darkcolor=COLORS["border"],
                        insertcolor=COLORS["text"],
                        padding=(10, 8))
        style.map("Dark.TEntry",
                  bordercolor=[("focus", COLORS["accent"])],
                  lightcolor=[("focus", COLORS["accent"])])
        style.configure(
            "FieldNote.Vertical.TScrollbar",
            background=COLORS["surface_alt"],
            troughcolor=COLORS["window"],
            bordercolor=COLORS["border"],
            arrowcolor=COLORS["muted"],
            darkcolor=COLORS["surface_alt"],
            lightcolor=COLORS["surface_alt"],
            relief="flat",
            width=12,
        )
        style.map(
            "FieldNote.Vertical.TScrollbar",
            background=[
                ("pressed", COLORS["accent_hover"]),
                ("active", COLORS["accent"]),
            ],
            arrowcolor=[("active", COLORS["text"])],
        )

    def _darken_system_title_bar(self):
        if not hasattr(ctypes, "windll"):
            return
        hwnd = ctypes.windll.user32.GetParent(self.winfo_id())
        value = ctypes.c_int(1)
        for attribute in (20, 19):
            ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd,
                attribute,
                ctypes.byref(value),
                ctypes.sizeof(value),
            )
        WM_SETICON = 0x0080
        ICON_BIG = 1
        ICON_SMALL = 0
        ctypes.windll.user32.SendMessageW(hwnd, WM_SETICON, ICON_BIG, 0)
        ctypes.windll.user32.SendMessageW(hwnd, WM_SETICON, ICON_SMALL, 0)

    def _init_database(self):
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS object_settings (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL
                )
                """
            )
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS responsible_persons (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    position TEXT NOT NULL,
                    organization TEXT NOT NULL,
                    full_name TEXT NOT NULL,
                    sort_order INTEGER NOT NULL
                )
                """
            )

    def _load_setting(self, key):
        with sqlite3.connect(DB_PATH) as connection:
            row = connection.execute(
                "SELECT value FROM object_settings WHERE key = ?",
                (key,),
            ).fetchone()
        return row[0] if row else ""

    def _save_setting(self, key, value):
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                """
                INSERT INTO object_settings (key, value) VALUES (?, ?)
                ON CONFLICT(key) DO UPDATE SET value = excluded.value
                """,
                (key, value),
            )

    def _build_layout(self):
        self.columnconfigure(1, weight=1)
        self.rowconfigure(0, weight=1)

        sidebar = ttk.Frame(self, style="Sidebar.TFrame", width=248)
        sidebar.grid(row=0, column=0, sticky="ns")
        sidebar.grid_propagate(False)

        brand = ttk.Frame(sidebar, style="Sidebar.TFrame")
        brand.pack(fill="x", padx=24, pady=(28, 36))
        ttk.Label(
            brand,
            text="Sablin's FieldNote",
            style="Brand.TLabel",
        ).pack(anchor="w")
        tk.Frame(sidebar, height=1, bg=COLORS["border"]).pack(fill="x", padx=20)

        nav = ttk.Frame(sidebar, style="Sidebar.TFrame")
        nav.pack(fill="x", padx=12, pady=18)
        nav_button = tk.Frame(
            nav,
            background="#2A3857",
            highlightthickness=0,
            padx=12,
            pady=11,
        )
        nav_button.pack(fill="x")
        tk.Label(
            nav_button,
            text="Справочник",
            background="#2A3857",
            foreground="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
        ).pack(side="left")

        main = ttk.Frame(self, style="App.TFrame")
        main.grid(row=0, column=1, sticky="nsew")
        main.columnconfigure(0, weight=1)
        main.rowconfigure(2, weight=1)

        header = ttk.Frame(main, style="App.TFrame")
        header.grid(row=0, column=0, sticky="ew", padx=32, pady=(26, 18))
        ttk.Label(header, text="Справочник", style="PageTitle.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="Базовые данные для подготовки протоколов",
            style="PageSubtitle.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        tabs = ttk.Frame(main, style="App.TFrame")
        tabs.grid(row=1, column=0, sticky="ew", padx=32)

        self.object_tab = tk.Frame(tabs, background=COLORS["window"])
        self.contractors_tab = tk.Frame(tabs, background=COLORS["window"])
        self.object_tab.pack(side="left")
        self.contractors_tab.pack(side="left", padx=(24, 0))

        self.object_tab_label = tk.Label(
            self.object_tab,
            text="Общие данные по объекту",
            background=COLORS["window"],
            foreground=COLORS["accent"],
            font=("Segoe UI", 10, "bold"),
            padx=4,
            pady=9,
            cursor="hand2",
        )
        self.object_tab_label.pack(side="left")
        self.object_tab_underline = tk.Frame(
            self.object_tab,
            height=3,
            background=COLORS["accent"],
        )
        self.object_tab_underline.pack(fill="x")

        self.contractors_tab_label = tk.Label(
            self.contractors_tab,
            text="Список подрядчиков",
            background=COLORS["window"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 10, "bold"),
            padx=4,
            pady=9,
            cursor="hand2",
        )
        self.contractors_tab_label.pack(side="left")
        self.contractors_tab_underline = tk.Frame(
            self.contractors_tab,
            height=3,
            background=COLORS["window"],
        )
        self.contractors_tab_underline.pack(fill="x")

        content = ttk.Frame(main, style="App.TFrame")
        content.grid(row=2, column=0, sticky="nsew", padx=32, pady=(14, 32))

        card = tk.Frame(
            content,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        card.pack(fill="both", expand=True)
        card.columnconfigure(0, weight=1)
        card.rowconfigure(0, weight=1)

        self.object_page = ttk.Frame(card, style="Surface.TFrame")
        self.contractors_page = ttk.Frame(card, style="Surface.TFrame")

        self._build_object_page()
        self._build_contractors_page()

        self.object_tab_label.bind("<Button-1>", lambda _event: self._show_tab("object"))
        self.object_tab.bind("<Button-1>", lambda _event: self._show_tab("object"))
        self.contractors_tab_label.bind("<Button-1>", lambda _event: self._show_tab("contractors"))
        self.contractors_tab.bind("<Button-1>", lambda _event: self._show_tab("contractors"))
        self._show_tab("object")

    def _build_object_page(self):
        canvas = tk.Canvas(
            self.object_page,
            background=COLORS["surface"],
            highlightthickness=0,
            borderwidth=0,
        )
        self.object_canvas = canvas
        scrollbar = ttk.Scrollbar(
            self.object_page,
            orient="vertical",
            command=canvas.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        form = ttk.Frame(canvas, style="Surface.TFrame")
        form.bind(
            "<Configure>",
            lambda _event: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        form_window = canvas.create_window((0, 0), window=form, anchor="nw")
        canvas.bind(
            "<Configure>",
            lambda event: canvas.itemconfigure(form_window, width=event.width),
        )
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        form.columnconfigure(0, weight=1)

        inner = ttk.Frame(form, style="Surface.TFrame")
        inner.pack(fill="x", padx=24, pady=24)
        inner.columnconfigure(1, weight=1)

        self._create_labeled_entry(
            inner,
            0,
            "Наименование объекта",
            "object_name",
            "В соответствии с разрешением на строительство",
            auto_grow=True,
        )
        self._create_labeled_entry(
            inner,
            2,
            "МВЗ",
            "mvz",
            "Место возникновения затрат",
        )

        ttk.Separator(inner, orient="horizontal").grid(
            row=4,
            column=0,
            columnspan=2,
            sticky="ew",
            pady=(18, 14),
        )

        responsible_header = ttk.Frame(inner, style="Surface.TFrame")
        responsible_header.grid(row=5, column=0, columnspan=2, sticky="ew")
        ttk.Label(
            responsible_header,
            text="Ответственные лица организации",
            style="Section.TLabel",
        ).pack(side="left")

        add_button = tk.Button(
            responsible_header,
            text="+ Добавить",
            command=self._add_responsible,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=6,
            cursor="hand2",
        )
        add_button.pack(side="right")

        columns = ttk.Frame(inner, style="Surface.TFrame")
        columns.grid(row=6, column=0, columnspan=2, sticky="ew", pady=(12, 6))
        columns.columnconfigure(0, weight=1)
        columns.columnconfigure(1, weight=1)
        columns.columnconfigure(2, weight=1)

        for column, text in enumerate(
            ("Должность сотрудника", "Организация", "ФИО")
        ):
            tk.Label(
                columns,
                text=text,
                background=COLORS["surface"],
                foreground=COLORS["muted"],
                font=("Segoe UI", 9),
                anchor="w",
            ).grid(row=0, column=column, sticky="ew", padx=(0, 10))

        self.responsible_rows = ttk.Frame(inner, style="Surface.TFrame")
        self.responsible_rows.grid(row=7, column=0, columnspan=2, sticky="ew")

        ttk.Separator(inner, orient="horizontal").grid(
            row=8,
            column=0,
            columnspan=2,
            sticky="ew",
            pady=(18, 14),
        )

        self._create_labeled_entry(
            inner,
            9,
            "Размер штрафа за просрочку по задаче (руб.)",
            "fine_task_delay",
            numeric=True,
            correction_fields=True,
        )
        self._create_labeled_entry(
            inner,
            11,
            "Размер штрафа за непосещение совещания (руб.)",
            "fine_meeting_absence",
            numeric=True,
            correction_fields=True,
        )
        self._create_labeled_entry(
            inner,
            13,
            "Размер штрафа за непредоставление исполнительной документации (руб.)",
            "fine_executive_docs",
            numeric=True,
            correction_fields=True,
        )

        self._render_responsible_rows()

    def _create_labeled_entry(
        self,
        parent,
        row,
        label,
        key,
        hint=None,
        auto_grow=False,
        numeric=False,
        correction_fields=False,
        compact=False,
        entry_width=20,
        placeholder=None,
        show_label=True,
        entry_column=0,
        expand=False,
        entry_padx=0,
    ):
        label_frame = None
        title_row = None
        fields_frame = None
        if correction_fields:
            label_frame = ttk.Frame(parent, style="Surface.TFrame")
            label_frame.grid(
                row=row,
                column=0,
                columnspan=2,
                sticky="ew" if correction_fields else "w",
                pady=7,
            )
            label_frame.columnconfigure(0, weight=1)
            title_row = ttk.Frame(label_frame, style="Surface.TFrame")
            title_row.grid(row=0, column=0, sticky="ew")
            title_row.columnconfigure(0, weight=1)
            fields_frame = ttk.Frame(label_frame, style="Surface.TFrame")
            fields_frame.grid(row=1, column=0, sticky="ew", pady=(8, 0))
            fields_frame.columnconfigure(0, weight=1)
        elif show_label:
            label_frame = ttk.Frame(parent, style="Surface.TFrame")
            label_frame.grid(row=row, column=0, columnspan=2, sticky="w", pady=7)

        label_parent = title_row if correction_fields else label_frame
        if show_label and label_parent is not None:
            label_widget = tk.Label(
                label_parent,
                text=label,
                background=COLORS["surface"],
                foreground=COLORS["text"],
                font=("Segoe UI", 10),
            )
            if correction_fields:
                label_widget.pack(side="left")
            else:
                label_widget.grid(row=0, column=0, sticky="w")

        if hint and label_parent is not None:
            hint_label = tk.Label(
                label_parent,
                text="?",
                background=COLORS["surface_alt"],
                foreground=COLORS["accent"],
                font=("Segoe UI", 9, "bold"),
                width=2,
                padx=2,
                pady=1,
                cursor="hand2",
            )
            if correction_fields:
                hint_label.pack(side="left", padx=(8, 0))
            else:
                hint_label.grid(row=0, column=1, sticky="w", padx=(8, 0))
            tooltip = [None]

            def show_hint(event, hint_text=hint):
                if tooltip[0]:
                    return
                tooltip[0] = tk.Toplevel(hint_label)
                tooltip[0].wm_overrideredirect(True)
                tooltip[0].configure(background=COLORS["border"])
                tk.Label(
                    tooltip[0],
                    text=hint_text,
                    background=COLORS["border"],
                    foreground=COLORS["text"],
                    font=("Segoe UI", 9),
                    padx=10,
                    pady=7,
                ).pack()
                tooltip[0].geometry(
                    f"+{event.x_root + 12}+{event.y_root + 12}"
                )

            def hide_hint(_event):
                if tooltip[0]:
                    tooltip[0].destroy()
                    tooltip[0] = None

            hint_label.bind("<Enter>", show_hint)
            hint_label.bind("<Leave>", hide_hint)

        entry_parent = fields_frame if correction_fields else parent
        if correction_fields:
            fields_frame.columnconfigure(1, weight=0)
            fields_frame.columnconfigure(2, weight=0)

        if auto_grow:
            entry = tk.Text(
                entry_parent,
                height=1,
                width=1,
                wrap="word",
                background=COLORS["surface_alt"],
                foreground=COLORS["text"],
                insertbackground=COLORS["text"],
                selectbackground=COLORS["accent"],
                selectforeground=COLORS["sidebar"],
                highlightbackground=COLORS["border"],
                highlightcolor=COLORS["accent"],
                highlightthickness=1,
                borderwidth=0,
                padx=10,
                pady=8,
                font=("Segoe UI", 10),
            )
        else:
            entry = ttk.Entry(
                entry_parent,
                style="Dark.TEntry",
                width=entry_width,
            )
        if correction_fields:
            entry.grid(row=1, column=0, sticky="ew", padx=(0, 8))
            current_header = tk.Label(
                fields_frame,
                text="Текущий размер (руб.)",
                background=COLORS["surface"],
                foreground=COLORS["muted"],
                font=("Segoe UI", 10),
            )
            current_header.grid(row=0, column=0, sticky="w", padx=(0, 8))
            date_header = tk.Label(
                fields_frame,
                text="Дата начала действия",
                background=COLORS["surface"],
                foreground=COLORS["muted"],
                font=("Segoe UI", 10),
            )
            date_header.grid(row=0, column=1, sticky="w", padx=8)
            previous_header = tk.Label(
                fields_frame,
                text="Прошлый размер (руб.)",
                background=COLORS["surface"],
                foreground=COLORS["muted"],
                font=("Segoe UI", 10),
            )
            previous_header.grid(row=0, column=2, sticky="w", padx=(8, 0))
            date_entry = self._create_labeled_entry(
                fields_frame,
                1,
                "",
                f"{key}_effective_date",
                compact=True,
                entry_width=12,
                placeholder="ДД/ММ/ГГГГ",
                show_label=False,
                entry_column=1,
                expand=True,
                entry_padx=8,
            )
            previous_entry = self._create_labeled_entry(
                fields_frame,
                1,
                "",
                f"{key}_previous",
                numeric=True,
                compact=True,
                entry_width=16,
                show_label=False,
                entry_column=2,
                expand=True,
                entry_padx=(8, 0),
            )
            was_adjusted = self._load_setting(f"{key}_adjusted") == "1"
            adjusted = tk.BooleanVar(value=was_adjusted)

            def toggle_correction_fields(
                setting_key=key,
                variable=adjusted,
                date_field=date_entry,
                previous_field=previous_entry,
                fields=fields_frame,
                date_label=date_header,
                previous_label=previous_header,
            ):
                is_adjusted = variable.get()
                self._save_setting(
                    f"{setting_key}_adjusted",
                    "1" if is_adjusted else "0",
                )
                if is_adjusted:
                    fields.columnconfigure(0, weight=2)
                    fields.columnconfigure(1, weight=1)
                    fields.columnconfigure(2, weight=1)
                    date_field.grid()
                    previous_field.grid()
                    date_label.grid()
                    previous_label.grid()
                else:
                    fields.columnconfigure(0, weight=1)
                    fields.columnconfigure(1, weight=0)
                    fields.columnconfigure(2, weight=0)
                    date_field.grid_remove()
                    previous_field.grid_remove()
                    date_label.grid_remove()
                    previous_label.grid_remove()

            tk.Checkbutton(
                title_row,
                text="Размер штрафа корректировался",
                variable=adjusted,
                command=toggle_correction_fields,
                background=COLORS["surface"],
                foreground=COLORS["text"],
                activebackground=COLORS["surface"],
                activeforeground=COLORS["text"],
                selectcolor=COLORS["surface_alt"],
                font=("Segoe UI", 9),
                cursor="hand2",
            ).pack(side="right")
            if not was_adjusted:
                date_entry.grid_remove()
                previous_entry.grid_remove()
                date_header.grid_remove()
                previous_header.grid_remove()
            else:
                fields_frame.columnconfigure(0, weight=2)
                fields_frame.columnconfigure(1, weight=1)
                fields_frame.columnconfigure(2, weight=1)
        else:
            entry.grid(
                row=row + (1 if show_label else 0),
                column=entry_column,
                columnspan=1 if compact else 2,
                sticky="ew" if expand or not compact else "w",
                pady=0 if compact else (0, 7),
                padx=entry_padx,
            )
        value = self._load_setting(key)
        if numeric:
            value = self._format_number(value)
        placeholder_active = [False]
        if isinstance(entry, tk.Text):
            entry.insert("1.0", value)
            entry.bind(
                "<KeyRelease>",
                lambda _event, setting_key=key, widget=entry:
                self._save_setting(
                    setting_key,
                    self._get_widget_value(widget),
                ),
            )
            entry.bind(
                "<KeyRelease>",
                lambda _event, widget=entry: self._schedule_text_resize(widget),
                add="+",
            )
            entry.bind(
                "<Configure>",
                lambda _event, widget=entry:
                self._schedule_text_resize(widget),
                add="+",
            )
        else:
            if placeholder and not value:
                entry.insert(0, placeholder)
                entry.configure(foreground=COLORS["muted"])
                placeholder_active[0] = True
            else:
                entry.insert(0, value)

        if placeholder and not isinstance(entry, tk.Text):
            def clear_placeholder(_event=None):
                if placeholder_active[0]:
                    entry.delete(0, tk.END)
                    entry.configure(foreground=COLORS["text"])
                    placeholder_active[0] = False

            entry._fieldnote_clear_placeholder = clear_placeholder
            entry.bind("<FocusIn>", clear_placeholder)

        if numeric:
            entry.bind(
                "<FocusOut>",
                lambda _event, widget=entry, setting_key=key:
                self._format_and_save_number(widget, setting_key),
            )
        else:
            if placeholder:
                def save_text_setting(
                    _event=None,
                    setting_key=key,
                    widget=entry,
                    placeholder_text=placeholder,
                    placeholder_state=placeholder_active,
                ):
                    value_to_save = (
                        "" if placeholder_state[0]
                        else self._get_widget_value(widget)
                    )
                    self._save_setting(setting_key, value_to_save)
                    if not value_to_save:
                        widget.delete(0, tk.END)
                        widget.insert(0, placeholder_text)
                        widget.configure(foreground=COLORS["muted"])
                        placeholder_state[0] = True

                entry.bind("<FocusOut>", save_text_setting)
            else:
                entry.bind(
                    "<FocusOut>",
                    lambda _event, setting_key=key, widget=entry:
                    self._save_setting(
                        setting_key,
                        self._get_widget_value(widget),
                    ),
                )
        self._bind_paste(
            entry,
            lambda widget: self._save_setting(
                key,
                self._get_widget_value(widget),
            ),
            value_formatter=self._format_number_entry if numeric else None,
        )
        if numeric:
            entry.bind(
                "<KeyRelease>",
                lambda _event, widget=entry, setting_key=key:
                self._format_and_save_number(widget, setting_key),
                add="+",
            )
        if isinstance(entry, tk.Text):
                self._schedule_text_resize(entry)
        return entry

    def _get_widget_value(self, widget):
        if isinstance(widget, tk.Text):
            return widget.get("1.0", "end-1c")
        return widget.get()

    def _resize_text_widget(self, widget):
        if not widget.winfo_exists():
            return
        line_count = widget.count("1.0", "end", "displaylines")
        height = max(1, line_count[0] if line_count else 1)
        if int(widget.cget("height")) != height:
            widget.configure(height=height)

    def _schedule_text_resize(self, widget):
        self.after_idle(lambda: self._resize_text_widget(widget))

    @staticmethod
    def _format_number(value):
        value = value.strip()
        compact = "".join(
            character
            for character in value
            if character not in " \u00a0\u202f"
        )
        if not compact:
            return ""

        sign = ""
        if compact[0] in "+-":
            sign, compact = compact[0], compact[1:]
        if not compact:
            return sign

        separators = [
            separator for separator in ".,"
            if separator in compact
        ]
        if len(separators) > 1 or (
            separators and compact.count(separators[0]) > 1
        ):
            return value

        decimal_separator = separators[0] if separators else ""
        if decimal_separator:
            integer, fraction = compact.split(decimal_separator, 1)
            if not integer:
                integer = "0"
            if not integer.isdigit() or (
                fraction and not fraction.isdigit()
            ):
                return value
        else:
            integer, fraction = compact, ""
            if not integer.isdigit():
                return value

        groups = []
        while integer:
            groups.insert(0, integer[-3:])
            integer = integer[:-3]
        formatted = sign + " ".join(groups)
        if decimal_separator:
            formatted += decimal_separator + fraction
        return formatted

    def _format_number_entry(self, entry):
        value = entry.get()
        cursor = entry.index(tk.INSERT)
        compact_left = "".join(
            character
            for character in value[:cursor]
            if character not in " \u00a0\u202f"
        )
        formatted = self._format_number(value)
        if formatted == value:
            return formatted

        entry.delete(0, tk.END)
        entry.insert(0, formatted)
        digit_count = sum(character.isdigit() for character in compact_left)
        if any(character in compact_left for character in ".,"):
            separator = next(
                character for character in compact_left if character in ".,"
            )
            fraction_count = sum(
                character.isdigit()
                for character in compact_left.split(separator, 1)[1]
            )
            position = formatted.find(separator) + 1
            while (
                position < len(formatted)
                and fraction_count
                and formatted[position].isdigit()
            ):
                position += 1
                fraction_count -= 1
        else:
            position = 1 if compact_left.startswith(("+", "-")) else 0
            digits_seen = 0
            while position < len(formatted) and digits_seen < digit_count:
                if formatted[position].isdigit():
                    digits_seen += 1
                position += 1
        entry.icursor(position)
        return formatted

    def _format_and_save_number(self, entry, key):
        value = self._format_number_entry(entry)
        self._save_setting(key, value)

    def _bind_paste(self, entry, save_callback, value_formatter=None):
        def paste(_event=None):
            text = self._get_clipboard_text()
            if text is None:
                return "break"

            clear_placeholder = getattr(
                entry,
                "_fieldnote_clear_placeholder",
                None,
            )
            if clear_placeholder:
                clear_placeholder()

            if isinstance(entry, tk.Text):
                selection = entry.tag_ranges("sel")
                if selection:
                    entry.delete(selection[0], selection[1])
                entry.insert("insert", text)
                self._schedule_text_resize(entry)
            else:
                if entry.selection_present():
                    entry.delete("sel.first", "sel.last")
                entry.insert("insert", text)
            if value_formatter:
                value_formatter(entry)
            save_callback(entry)
            return "break"

        entry._fieldnote_paste_callback = paste
        entry.bind("<Control-KeyPress-v>", paste)
        entry.bind("<Control-KeyPress-V>", paste)
        entry.bind("<Control-KeyPress-м>", paste)
        entry.bind("<Control-KeyPress-М>", paste)
        entry.bind("<Control-Shift-KeyPress-v>", paste)
        entry.bind("<Control-Shift-KeyPress-V>", paste)
        entry.bind("<Shift-KeyPress-Insert>", paste)
        entry.bind(
            "<<Paste>>",
            lambda _event: paste(),
        )

        context_menu = tk.Menu(
            entry,
            tearoff=0,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["accent"],
            activeforeground="#0B1220",
            borderwidth=0,
        )
        context_menu.add_command(label="Вставить", command=paste)

        def open_context_menu(event):
            try:
                context_menu.tk_popup(event.x_root, event.y_root)
            finally:
                context_menu.grab_release()

        entry.bind("<Button-3>", open_context_menu)

    def _get_clipboard_text(self):
        try:
            text = self.clipboard_get()
            if text is not None:
                return str(text).replace("\r\n", "\n")
        except (tk.TclError, RuntimeError):
            pass

        if not hasattr(ctypes, "windll"):
            return None

        try:
            user32 = ctypes.windll.user32
            kernel32 = ctypes.windll.kernel32
            CF_UNICODETEXT = 13

            if not user32.OpenClipboard(None):
                return None
            try:
                handle = user32.GetClipboardData(CF_UNICODETEXT)
                if not handle:
                    return None
                pointer = kernel32.GlobalLock(handle)
                if not pointer:
                    return None
                try:
                    size = kernel32.GlobalSize(handle)
                    if size <= 0:
                        return None
                    buffer = ctypes.create_string_buffer(size)
                    ctypes.memmove(buffer, pointer, size)
                    text = buffer.raw.decode("utf-16-le").split("\x00", 1)[0]
                    return text.replace("\r\n", "\n")
                finally:
                    kernel32.GlobalUnlock(handle)
            finally:
                user32.CloseClipboard()
        except (OSError, UnicodeDecodeError, AttributeError):
            return None

    def _render_responsible_rows(self):
        for widget in self.responsible_rows.winfo_children():
            widget.destroy()

        with sqlite3.connect(DB_PATH) as connection:
            rows = connection.execute(
                """
                SELECT id, position, organization, full_name
                FROM responsible_persons
                ORDER BY sort_order, id
                """
            ).fetchall()

        if not rows:
            rows = [(None, "", "", "")]

        self.responsible_rows.columnconfigure(0, weight=1)
        self.responsible_rows.columnconfigure(1, weight=1)
        self.responsible_rows.columnconfigure(2, weight=1)

        for index, (person_id, position, organization, full_name) in enumerate(rows):
            row = ttk.Frame(self.responsible_rows, style="Surface.TFrame")
            row.grid(row=index, column=0, columnspan=4, sticky="ew", pady=(0, 8))
            row.columnconfigure(0, weight=1)
            row.columnconfigure(1, weight=1)
            row.columnconfigure(2, weight=1)

            values = []
            for column, value in enumerate((position, organization, full_name)):
                entry = ttk.Entry(row, style="Dark.TEntry")
                entry.grid(row=0, column=column, sticky="ew", padx=(0, 10))
                entry.insert(0, value)
                values.append(entry)

            person_id_ref = [person_id]

            def remove_row(current_id=person_id_ref):
                if current_id[0] is not None:
                    self._remove_responsible(current_id[0])

            remove = tk.Button(
                row,
                text="Удалить",
                command=remove_row,
                background=COLORS["surface_alt"],
                foreground="#FCA5A5",
                activebackground=COLORS["border"],
                activeforeground="#FECACA",
                borderwidth=0,
                relief="flat",
                font=("Segoe UI", 9),
                padx=8,
                pady=5,
                cursor="hand2",
            )
            if person_id is not None:
                remove.grid(row=0, column=3)

            fields = ("position", "organization", "full_name")
            for field_name, entry in zip(fields, values):
                def save_responsible(
                    _event=None,
                    widget=entry,
                    current_field=field_name,
                    current_id=person_id_ref,
                    row_values=values,
                    remove_button=remove,
                ):
                    if current_id[0] is None:
                        current_values = [
                            self._get_widget_value(field) for field in row_values
                        ]
                        if not any(current_values):
                            return
                        current_id[0] = self._insert_responsible(
                            *current_values
                        )
                        remove_button.grid(row=0, column=3)
                    self._update_responsible(
                        current_id[0],
                        current_field,
                        self._get_widget_value(widget),
                    )

                entry.bind("<KeyRelease>", save_responsible)
                entry.bind("<FocusOut>", save_responsible, add="+")
                self._bind_paste(
                    entry,
                    lambda widget, save=save_responsible:
                    save(widget=widget),
                )

    def _insert_responsible(self, position, organization, full_name):
        with sqlite3.connect(DB_PATH) as connection:
            sort_order = connection.execute(
                "SELECT COALESCE(MAX(sort_order), -1) + 1 FROM responsible_persons"
            ).fetchone()[0]
            cursor = connection.execute(
                """
                INSERT INTO responsible_persons
                    (position, organization, full_name, sort_order)
                VALUES (?, ?, ?, ?)
                """,
                (position, organization, full_name, sort_order),
            )
            person_id = cursor.lastrowid
        return person_id

    def _add_responsible(self):
        self._insert_responsible("", "", "")
        self._render_responsible_rows()

    def _update_responsible(self, person_id, field_name, value):
        allowed_fields = {
            "position": "position",
            "organization": "organization",
            "full_name": "full_name",
        }
        column = allowed_fields.get(field_name)
        if not column:
            return
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                f"UPDATE responsible_persons SET {column} = ? WHERE id = ?",
                (value, person_id),
            )

    def _remove_responsible(self, person_id):
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                "DELETE FROM responsible_persons WHERE id = ?",
                (person_id,),
            )
        self._render_responsible_rows()

    def _build_contractors_page(self):
        self.contractors_empty = ttk.Frame(
            self.contractors_page,
            style="Surface.TFrame",
        )
        ttk.Label(
            self.contractors_empty,
            text="Список подрядчиков пуст",
            style="EmptyTitle.TLabel",
        ).pack(pady=(0, 8))
        ttk.Label(
            self.contractors_empty,
            text="Здесь появятся организации-подрядчики и их\nконтактные данные.",
            style="EmptyText.TLabel",
        ).pack()

    def _show_tab(self, tab_name):
        if tab_name == "object":
            self.contractors_page.grid_remove()
            self.object_page.grid(row=0, column=0, sticky="nsew")
            self.object_tab_label.configure(foreground=COLORS["accent"])
            self.object_tab_underline.configure(background=COLORS["accent"])
            self.contractors_tab_label.configure(foreground=COLORS["muted"])
            self.contractors_tab_underline.configure(background=COLORS["window"])
        else:
            self.object_page.grid_remove()
            self.contractors_page.grid(row=0, column=0, sticky="nsew")
            self.contractors_empty.place(relx=0.5, rely=0.5, anchor="center")
            self.contractors_tab_label.configure(foreground=COLORS["accent"])
            self.contractors_tab_underline.configure(background=COLORS["accent"])
            self.object_tab_label.configure(foreground=COLORS["muted"])
            self.object_tab_underline.configure(background=COLORS["window"])


if __name__ == "__main__":
    app = FieldNoteApp()
    app.mainloop()
