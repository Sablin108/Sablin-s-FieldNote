import sqlite3
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime, date
from pathlib import Path

import openpyxl


BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "fieldnote.db"
SOURCE_XLSX = BASE_DIR / "table.xlsx"


def db():
    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    return connection


def init_db():
    with db() as connection:
        connection.executescript(
            """
            CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY,
                value TEXT
            );
            CREATE TABLE IF NOT EXISTS contractors (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                representative TEXT,
                inn TEXT,
                email TEXT,
                contract TEXT,
                address TEXT,
                responsible TEXT,
                responsible_name TEXT,
                mvz TEXT,
                object_name TEXT
            );
            CREATE TABLE IF NOT EXISTS tasks (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                protocol_number TEXT,
                meeting_date TEXT,
                content TEXT NOT NULL,
                contractor TEXT,
                contract TEXT,
                due_date TEXT,
                status TEXT DEFAULT 'В работе',
                new_due_date TEXT
            );
            CREATE TABLE IF NOT EXISTS meetings (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                protocol_number TEXT,
                meeting_date TEXT,
                next_meeting_date TEXT,
                next_meeting_time TEXT
            );
            """
        )


def parse_excel_date(value):
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.date().isoformat() if isinstance(value, datetime) else value.isoformat()
    if isinstance(value, str):
        return value.strip()
    return str(value)


def import_from_excel():
    if not SOURCE_XLSX.exists():
        return

    workbook = openpyxl.load_workbook(SOURCE_XLSX, data_only=True)
    with db() as connection:
        has_contractors = connection.execute("SELECT COUNT(*) FROM contractors").fetchone()[0]
        if has_contractors == 0:
            sheet = workbook["Справочники"]
            for row in sheet.iter_rows(min_row=2, values_only=True):
                if not any(row):
                    continue
                connection.execute(
                    """
                    INSERT INTO contractors
                    (name, representative, inn, email, contract, address,
                     responsible, responsible_name, mvz, object_name)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        row[0] or "",
                        row[1] or "",
                        str(row[2]).replace(".0", "") if row[2] is not None else "",
                        row[3] or "",
                        row[4] or "",
                        row[5] or "",
                        row[6] or "",
                        row[7] or "",
                        str(row[9]) if row[9] is not None else "",
                        row[10] or "",
                    ),
                )

        has_tasks = connection.execute("SELECT COUNT(*) FROM tasks").fetchone()[0]
        if has_tasks == 0:
            sheet = workbook["База_Задач"]
            for row in sheet.iter_rows(min_row=2, values_only=True):
                if not any(row):
                    continue
                connection.execute(
                    """
                    INSERT INTO tasks
                    (protocol_number, meeting_date, content, contractor, due_date,
                     status, new_due_date, contract)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        str(row[0]).replace(".0", "") if row[0] is not None else "",
                        parse_excel_date(row[1]),
                        row[2] or "",
                        row[3] or "",
                        parse_excel_date(row[4]),
                        row[5] or "В работе",
                        parse_excel_date(row[6]),
                        row[7] or "",
                    ),
                )

        panel = workbook["Панель"]
        protocol_number = str(panel["B2"].value or "").replace(".0", "")
        meeting_date = parse_excel_date(panel["B3"].value)
        next_date = parse_excel_date(panel["G2"].value)
        next_time = str(panel["G3"].value or "")
        if isinstance(panel["G3"].value, datetime):
            next_time = panel["G3"].value.strftime("%H:%M")

        connection.execute(
            "DELETE FROM meetings"
        )
        connection.execute(
            """
            INSERT INTO meetings
            (protocol_number, meeting_date, next_meeting_date, next_meeting_time)
            VALUES (?, ?, ?, ?)
            """,
            (protocol_number, meeting_date, next_date, next_time),
        )


class FieldNoteApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Саблин’s FieldNote")
        self.geometry("1240x760")
        self.minsize(980, 650)

        style = ttk.Style(self)
        if "vista" in style.theme_names():
            style.theme_use("vista")
        style.configure("TNotebook.Tab", padding=(12, 7))
        style.configure("Title.TLabel", font=("Segoe UI", 18, "bold"))
        style.configure("Kpi.TLabel", font=("Segoe UI", 12, "bold"))

        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=8, pady=8)

        self.dashboard_tab = ttk.Frame(notebook)
        self.panel_tab = ttk.Frame(notebook)
        self.tasks_tab = ttk.Frame(notebook)
        self.contractors_tab = ttk.Frame(notebook)
        self.protocol_tab = ttk.Frame(notebook)
        self.analytics_tab = ttk.Frame(notebook)

        notebook.add(self.dashboard_tab, text="Панель")
        notebook.add(self.tasks_tab, text="Задачи")
        notebook.add(self.contractors_tab, text="Справочники")
        notebook.add(self.protocol_tab, text="Протокол")
        notebook.add(self.analytics_tab, text="Аналитика")

        notebook.bind("<<NotebookTabChanged>>", lambda _event: self.refresh_all())
        self.build_dashboard()
        self.build_panel()
        self.build_tasks()
        self.build_contractors()
        self.build_protocol()
        self.build_analytics()
        self.refresh_all()

    def build_dashboard(self):
        dashboard = ttk.Frame(self.dashboard_tab)
        dashboard.pack(fill="both", expand=True, padx=12, pady=12)
        ttk.Label(dashboard, text="Сводка", style="Title.TLabel").pack(anchor="w")

        kpi_frame = ttk.Frame(dashboard)
        kpi_frame.pack(fill="x", pady=(12, 18))
        self.kpis = {}
        for label in ("Всего задач", "В работе", "Не выполнено", "Просрочено"):
            card = ttk.LabelFrame(kpi_frame, text=label)
            card.pack(side="left", fill="x", expand=True, padx=5)
            value = ttk.Label(card, text="0", style="Kpi.TLabel")
            value.pack(padx=12, pady=10)
            self.kpis[label] = value

        meeting_frame = ttk.LabelFrame(dashboard, text="Ближайшее совещание")
        meeting_frame.pack(fill="x", pady=(0, 12))
        self.meeting_info = ttk.Label(meeting_frame, text="")
        self.meeting_info.pack(anchor="w", padx=12, pady=10)

        upcoming_frame = ttk.LabelFrame(dashboard, text="Ближайшие задачи")
        upcoming_frame.pack(fill="both", expand=True)
        self.upcoming_tree = ttk.Treeview(
            upcoming_frame,
            columns=("date", "contractor", "content", "status"),
            show="headings",
            height=12,
        )
        for column, title, width in (
            ("date", "Срок", 110),
            ("contractor", "Исполнитель", 220),
            ("content", "Задача", 560),
            ("status", "Статус", 150),
        ):
            self.upcoming_tree.heading(column, text=title)
            self.upcoming_tree.column(column, width=width, anchor="w")
        self.upcoming_tree.pack(fill="both", expand=True, padx=8, pady=8)

    def build_panel(self):
        panel = ttk.Frame(self.panel_tab)
        panel.pack(fill="both", expand=True, padx=12, pady=12)
        ttk.Label(panel, text="Совещание", style="Title.TLabel").grid(
            row=0, column=0, columnspan=4, sticky="w", pady=(0, 12)
        )

        labels = (
            ("Номер протокола", "protocol_number"),
            ("Дата совещания", "meeting_date"),
            ("Следующее совещание", "next_meeting_date"),
            ("Время", "next_meeting_time"),
        )
        self.panel_fields = {}
        for index, (label, key) in enumerate(labels):
            row = index // 2
            column = (index % 2) * 2
            ttk.Label(panel, text=label).grid(row=row + 1, column=column, sticky="w", padx=(0, 8), pady=5)
            entry = ttk.Entry(panel, width=25)
            entry.grid(row=row + 1, column=column + 1, sticky="w", pady=5)
            self.panel_fields[key] = entry

        ttk.Button(panel, text="Сохранить", command=self.save_panel).grid(
            row=3, column=3, sticky="e", pady=10
        )

    def build_tasks(self):
        toolbar = ttk.Frame(self.tasks_tab)
        toolbar.pack(fill="x", padx=10, pady=8)
        ttk.Label(toolbar, text="Статус:").pack(side="left")
        self.task_status_filter = ttk.Combobox(
            toolbar,
            values=["Все", "В работе", "Выполнено", "Не выполнено", "На проверке", "Перенесена"],
            width=18,
            state="readonly",
        )
        self.task_status_filter.set("Все")
        self.task_status_filter.pack(side="left", padx=(5, 12))
        ttk.Label(toolbar, text="Поиск:").pack(side="left")
        self.task_search = ttk.Entry(toolbar, width=32)
        self.task_search.pack(side="left", padx=5)
        ttk.Button(toolbar, text="Обновить", command=self.refresh_tasks).pack(side="left", padx=5)
        ttk.Button(toolbar, text="Добавить", command=self.add_task).pack(side="left", padx=5)
        ttk.Button(toolbar, text="Изменить", command=self.edit_task).pack(side="left", padx=5)
        ttk.Button(toolbar, text="Удалить", command=self.delete_task).pack(side="left", padx=5)

        frame = ttk.Frame(self.tasks_tab)
        frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        columns = ("id", "protocol", "date", "content", "contractor", "due", "status", "new_due")
        self.tasks_tree = ttk.Treeview(frame, columns=columns, show="headings")
        headings = (
            ("id", "ID", 50),
            ("protocol", "Протокол", 90),
            ("date", "Дата", 100),
            ("content", "Содержание", 430),
            ("contractor", "Исполнитель", 180),
            ("due", "Срок", 100),
            ("status", "Статус", 130),
            ("new_due", "Новый срок", 100),
        )
        for column, title, width in headings:
            self.tasks_tree.heading(column, text=title)
            self.tasks_tree.column(column, width=width, anchor="w")
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=self.tasks_tree.yview)
        self.tasks_tree.configure(yscrollcommand=scrollbar.set)
        self.tasks_tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        self.tasks_tree.bind("<Double-1>", lambda _event: self.edit_task())

    def build_contractors(self):
        toolbar = ttk.Frame(self.contractors_tab)
        toolbar.pack(fill="x", padx=10, pady=8)
        ttk.Label(toolbar, text="Поиск:").pack(side="left")
        self.contractor_search = ttk.Entry(toolbar, width=35)
        self.contractor_search.pack(side="left", padx=5)
        ttk.Button(toolbar, text="Найти", command=self.refresh_contractors).pack(side="left", padx=5)
        ttk.Button(toolbar, text="Добавить", command=self.add_contractor).pack(side="left", padx=5)
        ttk.Button(toolbar, text="Изменить", command=self.edit_contractor).pack(side="left", padx=5)

        frame = ttk.Frame(self.contractors_tab)
        frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        columns = ("id", "name", "representative", "inn", "email", "contract", "address")
        self.contractors_tree = ttk.Treeview(frame, columns=columns, show="headings")
        for column, title, width in (
            ("id", "ID", 50),
            ("name", "Организация", 230),
            ("representative", "Представитель", 150),
            ("inn", "ИНН", 130),
            ("email", "Email", 180),
            ("contract", "Договор", 240),
            ("address", "Адрес", 300),
        ):
            self.contractors_tree.heading(column, text=title)
            self.contractors_tree.column(column, width=width, anchor="w")
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=self.contractors_tree.yview)
        self.contractors_tree.configure(yscrollcommand=scrollbar.set)
        self.contractors_tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

    def build_protocol(self):
        frame = ttk.Frame(self.protocol_tab)
        frame.pack(fill="both", expand=True, padx=12, pady=12)
        ttk.Label(frame, text="Формирование протокола", style="Title.TLabel").pack(anchor="w")
        self.protocol_preview = tk.Text(frame, height=28, wrap="word")
        self.protocol_preview.pack(fill="both", expand=True, pady=12)
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x")
        ttk.Button(buttons, text="Обновить превью", command=self.refresh_protocol).pack(side="left")
        ttk.Button(buttons, text="Экспорт в Excel", command=self.export_protocol_excel).pack(
            side="left", padx=8
        )

    def build_analytics(self):
        frame = ttk.Frame(self.analytics_tab)
        frame.pack(fill="both", expand=True, padx=12, pady=12)
        ttk.Label(frame, text="Аналитика", style="Title.TLabel").pack(anchor="w")

        self.analytics_status = ttk.Treeview(
            frame, columns=("status", "count"), show="headings", height=8
        )
        self.analytics_status.heading("status", text="Статус")
        self.analytics_status.heading("count", text="Количество")
        self.analytics_status.column("status", width=260)
        self.analytics_status.column("count", width=120)
        self.analytics_status.pack(fill="x", pady=(12, 16))

        ttk.Label(frame, text="Просроченные задачи по подрядчикам").pack(anchor="w")
        self.analytics_contractors = ttk.Treeview(
            frame, columns=("contractor", "count"), show="headings", height=12
        )
        self.analytics_contractors.heading("contractor", text="Подрядчик")
        self.analytics_contractors.heading("count", text="Просрочено")
        self.analytics_contractors.column("contractor", width=500)
        self.analytics_contractors.column("count", width=120)
        self.analytics_contractors.pack(fill="both", expand=True, pady=8)

    def refresh_all(self):
        self.refresh_panel()
        self.refresh_tasks()
        self.refresh_contractors()
        self.refresh_protocol()
        self.refresh_analytics()
        self.refresh_dashboard()

    def refresh_panel(self):
        with db() as connection:
            meeting = connection.execute(
                "SELECT * FROM meetings ORDER BY id DESC LIMIT 1"
            ).fetchone()
        if meeting:
            values = {
                "protocol_number": meeting["protocol_number"] or "",
                "meeting_date": meeting["meeting_date"] or "",
                "next_meeting_date": meeting["next_meeting_date"] or "",
                "next_meeting_time": meeting["next_meeting_time"] or "",
            }
            for key, entry in self.panel_fields.items():
                entry.delete(0, "end")
                entry.insert(0, values[key])

    def save_panel(self):
        values = {key: entry.get().strip() for key, entry in self.panel_fields.items()}
        with db() as connection:
            connection.execute("DELETE FROM meetings")
            connection.execute(
                """
                INSERT INTO meetings
                (protocol_number, meeting_date, next_meeting_date, next_meeting_time)
                VALUES (?, ?, ?, ?)
                """,
                (
                    values["protocol_number"],
                    values["meeting_date"],
                    values["next_meeting_date"],
                    values["next_meeting_time"],
                ),
            )
        self.refresh_all()
        messagebox.showinfo("Сохранено", "Данные совещания сохранены.")

    def refresh_dashboard(self):
        with db() as connection:
            total = connection.execute("SELECT COUNT(*) FROM tasks").fetchone()[0]
            in_work = connection.execute(
                "SELECT COUNT(*) FROM tasks WHERE status='В работе'"
            ).fetchone()[0]
            failed = connection.execute(
                "SELECT COUNT(*) FROM tasks WHERE status='Не выполнено'"
            ).fetchone()[0]
            today = date.today().isoformat()
            overdue = connection.execute(
                """
                SELECT COUNT(*) FROM tasks
                WHERE status != 'Выполнено'
                  AND COALESCE(new_due_date, due_date, '') != ''
                  AND COALESCE(new_due_date, due_date) < ?
                """,
                (today,),
            ).fetchone()[0]
            meeting = connection.execute(
                "SELECT * FROM meetings ORDER BY id DESC LIMIT 1"
            ).fetchone()
            upcoming = connection.execute(
                """
                SELECT protocol_number, due_date, new_due_date, contractor, content, status
                FROM tasks
                WHERE status != 'Выполнено'
                  AND COALESCE(new_due_date, due_date, '') != ''
                ORDER BY COALESCE(new_due_date, due_date)
                LIMIT 20
                """
            ).fetchall()

        self.kpis["Всего задач"].configure(text=str(total))
        self.kpis["В работе"].configure(text=str(in_work))
        self.kpis["Не выполнено"].configure(text=str(failed))
        self.kpis["Просрочено"].configure(text=str(overdue))
        if meeting:
            self.meeting_info.configure(
                text=(
                    f"Протокол № {meeting['protocol_number']} от {meeting['meeting_date'] or '—'}  "
                    f"| Следующее: {meeting['next_meeting_date'] or '—'} "
                    f"{meeting['next_meeting_time'] or ''}"
                )
            )
        for item in self.upcoming_tree.get_children():
            self.upcoming_tree.delete(item)
        for row in upcoming:
            due = row["new_due_date"] or row["due_date"] or ""
            self.upcoming_tree.insert(
                "", "end",
                values=(due, row["contractor"], row["content"], row["status"]),
            )

    def refresh_tasks(self):
        status = self.task_status_filter.get()
        search = self.task_search.get().strip()
        clauses = []
        params = []
        if status != "Все":
            clauses.append("status LIKE ?")
            params.append(f"%{status}%")
        if search:
            clauses.append("(content LIKE ? OR contractor LIKE ?)")
            params.extend([f"%{search}%", f"%{search}%"])
        query = "SELECT * FROM tasks"
        if clauses:
            query += " WHERE " + " AND ".join(clauses)
        query += " ORDER BY id DESC"
        with db() as connection:
            rows = connection.execute(query, params).fetchall()
        for item in self.tasks_tree.get_children():
            self.tasks_tree.delete(item)
        for row in rows:
            self.tasks_tree.insert(
                "",
                "end",
                values=(
                    row["id"],
                    row["protocol_number"],
                    row["meeting_date"],
                    row["content"],
                    row["contractor"],
                    row["due_date"],
                    row["status"],
                    row["new_due_date"],
                ),
            )

    def selected_task_id(self):
        selection = self.tasks_tree.selection()
        if not selection:
            return None
        return self.tasks_tree.item(selection[0], "values")[0]

    def add_task(self):
        self.open_task_dialog()

    def edit_task(self):
        task_id = self.selected_task_id()
        if task_id is None:
            messagebox.showwarning("Выберите задачу", "Выберите строку в таблице задач.")
            return
        self.open_task_dialog(task_id)

    def open_task_dialog(self, task_id=None):
        values = None
        if task_id:
            with db() as connection:
                values = connection.execute(
                    "SELECT * FROM tasks WHERE id=?", (task_id,)
                ).fetchone()

        dialog = tk.Toplevel(self)
        dialog.title("Изменить задачу" if task_id else "Новая задача")
        dialog.geometry("620x520")
        dialog.transient(self)

        fields = {}
        labels = (
            ("protocol_number", "Номер протокола"),
            ("meeting_date", "Дата совещания"),
            ("content", "Содержание поручения"),
            ("contractor", "Исполнитель / организация"),
            ("contract", "Договор"),
            ("due_date", "Срок выполнения"),
            ("status", "Статус"),
            ("new_due_date", "Новый срок"),
        )
        for index, (key, label) in enumerate(labels):
            ttk.Label(dialog, text=label).grid(
                row=index, column=0, sticky="nw", padx=10, pady=6
            )
            if key == "content":
                widget = tk.Text(dialog, width=58, height=7, wrap="word")
                widget.grid(row=index, column=1, sticky="ew", padx=10, pady=6)
                if values:
                    widget.insert("1.0", values[key] or "")
            elif key == "status":
                widget = ttk.Combobox(
                    dialog,
                    values=["В работе", "Выполнено", "Не выполнено", "На проверке", "Перенесена"],
                    state="readonly",
                    width=43,
                )
                widget.grid(row=index, column=1, sticky="w", padx=10, pady=6)
                widget.set((values[key] if values else "В работе") or "В работе")
            else:
                widget = ttk.Entry(dialog, width=46)
                widget.grid(row=index, column=1, sticky="w", padx=10, pady=6)
                if values:
                    widget.insert(0, values[key] or "")
            fields[key] = widget

        def save():
            data = {}
            for key, widget in fields.items():
                data[key] = (
                    widget.get("1.0", "end-1c").strip()
                    if isinstance(widget, tk.Text)
                    else widget.get().strip()
                )
            if not data["content"]:
                messagebox.showwarning("Заполните поле", "Введите содержание поручения.")
                return
            with db() as connection:
                if task_id:
                    connection.execute(
                        """
                        UPDATE tasks SET
                            protocol_number=?, meeting_date=?, content=?, contractor=?,
                            contract=?, due_date=?, status=?, new_due_date=?
                        WHERE id=?
                        """,
                        (
                            data["protocol_number"], data["meeting_date"], data["content"],
                            data["contractor"], data["contract"], data["due_date"],
                            data["status"], data["new_due_date"], task_id,
                        ),
                    )
                else:
                    connection.execute(
                        """
                        INSERT INTO tasks
                        (protocol_number, meeting_date, content, contractor, contract,
                         due_date, status, new_due_date)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            data["protocol_number"], data["meeting_date"], data["content"],
                            data["contractor"], data["contract"], data["due_date"],
                            data["status"], data["new_due_date"],
                        ),
                    )
            dialog.destroy()
            self.refresh_all()

        ttk.Button(dialog, text="Сохранить", command=save).grid(
            row=len(labels), column=1, sticky="e", padx=10, pady=12
        )

    def delete_task(self):
        task_id = self.selected_task_id()
        if task_id is None:
            messagebox.showwarning("Выберите задачу", "Выберите строку в таблице задач.")
            return
        if not messagebox.askyesno("Удалить задачу", "Удалить выбранную задачу?"):
            return
        with db() as connection:
            connection.execute("DELETE FROM tasks WHERE id=?", (task_id,))
        self.refresh_all()

    def refresh_contractors(self):
        search = self.contractor_search.get().strip()
        query = "SELECT * FROM contractors"
        params = []
        if search:
            query += " WHERE name LIKE ? OR representative LIKE ? OR inn LIKE ?"
            params = [f"%{search}%"] * 3
        query += " ORDER BY name"
        with db() as connection:
            rows = connection.execute(query, params).fetchall()
        for item in self.contractors_tree.get_children():
            self.contractors_tree.delete(item)
        for row in rows:
            self.contractors_tree.insert(
                "",
                "end",
                values=(
                    row["id"], row["name"], row["representative"], row["inn"],
                    row["email"], row["contract"], row["address"],
                ),
            )

    def selected_contractor_id(self):
        selection = self.contractors_tree.selection()
        if not selection:
            return None
        return self.contractors_tree.item(selection[0], "values")[0]

    def add_contractor(self):
        self.open_contractor_dialog()

    def edit_contractor(self):
        contractor_id = self.selected_contractor_id()
        if contractor_id is None:
            messagebox.showwarning("Выберите организацию", "Выберите строку в справочнике.")
            return
        self.open_contractor_dialog(contractor_id)

    def open_contractor_dialog(self, contractor_id=None):
        values = None
        if contractor_id:
            with db() as connection:
                values = connection.execute(
                    "SELECT * FROM contractors WHERE id=?", (contractor_id,)
                ).fetchone()

        dialog = tk.Toplevel(self)
        dialog.title("Организация")
        dialog.geometry("620x470")
        dialog.transient(self)
        fields = {}
        labels = (
            ("name", "Организация"),
            ("representative", "ФИО представителя"),
            ("inn", "ИНН"),
            ("email", "Email"),
            ("contract", "Номер и дата договора"),
            ("address", "Юридический адрес"),
            ("responsible", "Ответственное лицо / должность"),
            ("responsible_name", "ФИО ответственного"),
            ("mvz", "МВЗ"),
            ("object_name", "Наименование объекта"),
        )
        for index, (key, label) in enumerate(labels):
            ttk.Label(dialog, text=label).grid(
                row=index, column=0, sticky="w", padx=10, pady=5
            )
            widget = ttk.Entry(dialog, width=52)
            widget.grid(row=index, column=1, sticky="w", padx=10, pady=5)
            if values:
                widget.insert(0, values[key] or "")
            fields[key] = widget

        def save():
            data = {key: widget.get().strip() for key, widget in fields.items()}
            if not data["name"]:
                messagebox.showwarning("Заполните поле", "Введите название организации.")
                return
            with db() as connection:
                if contractor_id:
                    connection.execute(
                        """
                        UPDATE contractors SET
                            name=?, representative=?, inn=?, email=?, contract=?,
                            address=?, responsible=?, responsible_name=?, mvz=?, object_name=?
                        WHERE id=?
                        """,
                        (
                            data["name"], data["representative"], data["inn"],
                            data["email"], data["contract"], data["address"],
                            data["responsible"], data["responsible_name"],
                            data["mvz"], data["object_name"], contractor_id,
                        ),
                    )
                else:
                    connection.execute(
                        """
                        INSERT INTO contractors
                        (name, representative, inn, email, contract, address,
                         responsible, responsible_name, mvz, object_name)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        tuple(data[key] for key in
                              ("name", "representative", "inn", "email", "contract",
                               "address", "responsible", "responsible_name", "mvz",
                               "object_name")),
                    )
            dialog.destroy()
            self.refresh_contractors()

        ttk.Button(dialog, text="Сохранить", command=save).grid(
            row=len(labels), column=1, sticky="e", padx=10, pady=10
        )

    def refresh_protocol(self):
        with db() as connection:
            meeting = connection.execute(
                "SELECT * FROM meetings ORDER BY id DESC LIMIT 1"
            ).fetchone()
            tasks = connection.execute(
                """
                SELECT content, contractor, due_date, new_due_date, status
                FROM tasks
                WHERE status != 'Выполнено'
                ORDER BY id
                LIMIT 200
                """
            ).fetchall()

        number = meeting["protocol_number"] if meeting else ""
        meeting_date = meeting["meeting_date"] if meeting else ""
        text = [
            "ООО СК «Континент»",
            "ПРОТОКОЛ",
            f"производственного совещания № {number} от {meeting_date}",
            "",
            "ЗАДАЧИ ПО ПРОТОКОЛУ:",
            "",
        ]
        for index, row in enumerate(tasks, start=1):
            due = row["new_due_date"] or row["due_date"] or ""
            text.append(
                f"{index}. {row['content']}\n"
                f"Ответственный: {row['contractor'] or '—'}\n"
                f"Срок: {due}    Статус: {row['status'] or '—'}\n"
            )
        self.protocol_preview.delete("1.0", "end")
        self.protocol_preview.insert("1.0", "\n".join(text))

    def export_protocol_excel(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
            initialfile="Протокол.xlsx",
        )
        if not path:
            return

        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "Протокол"
        sheet.sheet_view.showGridLines = False

        with db() as connection:
            meeting = connection.execute(
                "SELECT * FROM meetings ORDER BY id DESC LIMIT 1"
            ).fetchone()
            tasks = connection.execute(
                """
                SELECT content, contractor, contract, due_date, new_due_date, status
                FROM tasks
                WHERE status != 'Выполнено'
                ORDER BY id
                """
            ).fetchall()

        sheet["A1"] = "ООО СК «Континент»"
        sheet["A2"] = "ПРОТОКОЛ"
        sheet["A3"] = (
            f"производственного совещания № {meeting['protocol_number'] if meeting else ''} "
            f"от {meeting['meeting_date'] if meeting else ''}"
        )
        sheet["A5"] = "№ п.п."
        sheet["B5"] = "Содержание поручения"
        sheet["C5"] = "Ответственный"
        sheet["D5"] = "Договор"
        sheet["E5"] = "Срок"
        sheet["F5"] = "Статус"
        for index, row in enumerate(tasks, start=6):
            sheet.cell(index, 1, index - 5)
            sheet.cell(index, 2, row["content"])
            sheet.cell(index, 3, row["contractor"])
            sheet.cell(index, 4, row["contract"])
            sheet.cell(index, 5, row["new_due_date"] or row["due_date"])
            sheet.cell(index, 6, row["status"])

        for cell in sheet[5]:
            cell.font = openpyxl.styles.Font(bold=True)
            cell.fill = openpyxl.styles.PatternFill("solid", fgColor="D9EAF7")
        sheet.column_dimensions["A"].width = 10
        sheet.column_dimensions["B"].width = 70
        sheet.column_dimensions["C"].width = 28
        sheet.column_dimensions["D"].width = 42
        sheet.column_dimensions["E"].width = 16
        sheet.column_dimensions["F"].width = 18
        sheet.freeze_panes = "A6"
        workbook.save(path)
        messagebox.showinfo("Экспорт завершён", f"Протокол сохранён:\n{path}")

    def refresh_analytics(self):
        with db() as connection:
            statuses = connection.execute(
                """
                SELECT COALESCE(status, 'Не указан') AS status, COUNT(*) AS count
                FROM tasks GROUP BY status ORDER BY count DESC
                """
            ).fetchall()
            contractors = connection.execute(
                """
                SELECT contractor, COUNT(*) AS count
                FROM tasks
                WHERE status='Не выполнено'
                GROUP BY contractor
                ORDER BY count DESC
                """
            ).fetchall()

        for item in self.analytics_status.get_children():
            self.analytics_status.delete(item)
        for row in statuses:
            self.analytics_status.insert("", "end", values=(row["status"], row["count"]))

        for item in self.analytics_contractors.get_children():
            self.analytics_contractors.delete(item)
        for row in contractors:
            self.analytics_contractors.insert(
                "", "end", values=(row["contractor"] or "Не указан", row["count"])
            )


if __name__ == "__main__":
    init_db()
    import_from_excel()
    app = FieldNoteApp()
    app.mainloop()
