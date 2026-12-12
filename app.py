import os
import sys
from datetime import date
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import database
import policy_catalog


DATABASE_FILENAME = "student_violations.csv"

COLORS = {
    "navy": "#163252",
    "navy_hover": "#23466A",
    "gold": "#D9B34C",
    "gold_hover": "#E8C968",
    "white": "#FFFFFF",
    "background": "#F3F6F9",
    "text": "#172B43",
    "muted": "#52657B",
    "border": "#D7E0E9",
    "soft_blue": "#E8EEF4",
}

MODULES = (
    (
        "violations",
        "Violation Management",
        "Review existing records and add a new student violation entry.",
    ),
    (
        "students",
        "Student Management",
        "Search college student records and review individual student histories.",
    ),
    (
        "reports",
        "Report Management",
        "Reporting tools are not implemented yet.",
    ),
    (
        "data",
        "Data Management",
        "Back up local files, view edit history, and import or export data.",
    ),
)


def application_directory() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


class ViolationApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Student Violation Database")
        self.geometry("1180x760")
        self.minsize(980, 640)
        self.configure(background=COLORS["background"])
        self.database_root = application_directory()
        self.database_path = self.database_root / DATABASE_FILENAME
        self.setup_surface: ttk.Frame | None = None
        self.shell: ttk.Frame | None = None
        self.main_area: ttk.Frame | None = None
        self.page_area: ttk.Frame | None = None
        self.page_header: ttk.Frame | None = None
        self.navigation_buttons: dict[str, ttk.Button] = {}
        self._configure_styles()

        if database.database_exists(self.database_root):
            self._enter_workspace()
        else:
            self.show_setup()

    def _configure_styles(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")

        style.configure("App.TFrame", background=COLORS["background"])
        style.configure("Card.TFrame", background=COLORS["white"])
        style.configure("Hero.TFrame", background=COLORS["navy"])
        style.configure("GoldDivider.TFrame", background=COLORS["gold"])
        style.configure(
            "TLabel",
            background=COLORS["background"],
            foreground=COLORS["text"],
            font=("Segoe UI", 11),
        )
        style.configure(
            "Muted.TLabel",
            background=COLORS["background"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 10),
        )
        style.configure(
            "CardTitle.TLabel",
            background=COLORS["white"],
            foreground=COLORS["text"],
            font=("Segoe UI", 15, "bold"),
        )
        style.configure(
            "CardBody.TLabel",
            background=COLORS["white"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 11),
        )
        style.configure(
            "CardMuted.TLabel",
            background=COLORS["white"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 10),
        )
        style.configure(
            "SetupTitle.TLabel",
            background=COLORS["white"],
            foreground=COLORS["text"],
            font=("Segoe UI", 22, "bold"),
        )
        style.configure(
            "HeroKicker.TLabel",
            background=COLORS["navy"],
            foreground=COLORS["gold"],
            font=("Segoe UI", 10, "bold"),
        )
        style.configure(
            "HeroTitle.TLabel",
            background=COLORS["navy"],
            foreground=COLORS["white"],
            font=("Segoe UI", 21, "bold"),
        )
        style.configure(
            "HeroBody.TLabel",
            background=COLORS["navy"],
            foreground=COLORS["white"],
            font=("Segoe UI", 11),
        )
        style.configure(
            "Sidebar.TFrame",
            background=COLORS["navy"],
        )
        style.configure(
            "Brand.TLabel",
            background=COLORS["navy"],
            foreground=COLORS["white"],
            font=("Segoe UI", 15, "bold"),
        )
        style.configure(
            "SidebarNote.TLabel",
            background=COLORS["navy"],
            foreground="#DCE6F0",
            font=("Segoe UI", 10),
        )
        style.configure(
            "Nav.TButton",
            background=COLORS["navy"],
            foreground=COLORS["white"],
            font=("Segoe UI", 11, "bold"),
            anchor="w",
            padding=(16, 13),
            borderwidth=0,
            focuscolor=COLORS["gold"],
        )
        style.map(
            "Nav.TButton",
            background=[("active", COLORS["navy_hover"])],
            foreground=[("active", COLORS["white"])],
        )
        style.configure(
            "NavActive.TButton",
            background=COLORS["gold"],
            foreground=COLORS["navy"],
            font=("Segoe UI", 11, "bold"),
            anchor="w",
            padding=(16, 13),
            borderwidth=0,
            focuscolor=COLORS["white"],
        )
        style.map(
            "NavActive.TButton",
            background=[("active", COLORS["gold_hover"])],
            foreground=[("active", COLORS["navy"])],
        )
        style.configure(
            "Primary.TButton",
            background=COLORS["gold"],
            foreground=COLORS["navy"],
            font=("Segoe UI", 11, "bold"),
            padding=(16, 10),
            borderwidth=0,
            focuscolor=COLORS["navy"],
        )
        style.map(
            "Primary.TButton",
            background=[("active", COLORS["gold_hover"])],
            foreground=[("active", COLORS["navy"])],
        )
        style.configure(
            "Secondary.TButton",
            background=COLORS["white"],
            foreground=COLORS["navy"],
            font=("Segoe UI", 11, "bold"),
            padding=(16, 10),
            borderwidth=1,
            relief="solid",
            focuscolor=COLORS["gold"],
        )
        style.map(
            "Secondary.TButton",
            background=[("active", COLORS["soft_blue"])],
        )
        style.configure(
            "PageTitle.TLabel",
            background=COLORS["background"],
            foreground=COLORS["text"],
            font=("Segoe UI", 22, "bold"),
        )
        style.configure(
            "Pill.TLabel",
            background=COLORS["soft_blue"],
            foreground=COLORS["navy"],
            font=("Segoe UI", 9, "bold"),
            padding=(10, 6),
        )
        style.configure(
            "TEntry",
            fieldbackground=COLORS["white"],
            foreground=COLORS["text"],
            padding=9,
            font=("Segoe UI", 11),
        )
        style.configure(
            "TLabelFrame",
            background=COLORS["white"],
            bordercolor=COLORS["border"],
            relief="solid",
        )
        style.configure(
            "TLabelFrame.Label",
            background=COLORS["white"],
            foreground=COLORS["text"],
            font=("Segoe UI", 12, "bold"),
        )
        style.configure(
            "Treeview",
            background=COLORS["white"],
            fieldbackground=COLORS["white"],
            foreground=COLORS["text"],
            rowheight=32,
            font=("Segoe UI", 10),
            borderwidth=0,
        )
        style.map(
            "Treeview",
            background=[("selected", COLORS["navy"])],
            foreground=[("selected", COLORS["white"])],
        )
        style.configure(
            "Treeview.Heading",
            background=COLORS["navy"],
            foreground=COLORS["white"],
            font=("Segoe UI", 10, "bold"),
            padding=(8, 8),
        )
        style.map(
            "Treeview.Heading",
            background=[("active", COLORS["navy_hover"])],
            foreground=[("active", COLORS["white"])],
        )

    def show_setup(self) -> None:
        self.setup_surface = ttk.Frame(self, style="App.TFrame", padding=32)
        self.setup_surface.pack(fill="both", expand=True)
        self.setup_surface.columnconfigure(0, weight=1)
        self.setup_surface.rowconfigure(0, weight=1)

        card = ttk.Frame(self.setup_surface, style="Card.TFrame", padding=32)
        card.grid(row=0, column=0)
        ttk.Label(
            card,
            text="Welcome to your local workspace",
            style="SetupTitle.TLabel",
            wraplength=560,
        ).pack(anchor="w", pady=(0, 10))
        ttk.Label(
            card,
            text=(
                "Your database file has not been set up yet. Create a fresh file "
                "or import existing student violation records to get started."
            ),
            style="CardBody.TLabel",
            wraplength=560,
            justify="left",
        ).pack(anchor="w", pady=(0, 16))
        ttk.Label(
            card,
            text=f"Database location: {self.database_path}",
            style="CardMuted.TLabel",
            wraplength=560,
            justify="left",
        ).pack(anchor="w", pady=(0, 24))

        actions = ttk.Frame(card, style="Card.TFrame")
        actions.pack(anchor="w")
        ttk.Button(
            actions,
            text="Create blank database",
            style="Primary.TButton",
            command=self.create_database,
        ).grid(row=0, column=0, padx=(0, 10), pady=4)
        ttk.Button(
            actions,
            text="Import CSV or Excel",
            style="Secondary.TButton",
            command=self.import_database,
        ).grid(row=0, column=1, padx=(0, 10), pady=4)
        ttk.Button(
            actions,
            text="Cancel",
            style="Secondary.TButton",
            command=self.destroy,
        ).grid(row=0, column=2, pady=4)

    def create_database(self) -> None:
        try:
            database.create_database(self.database_path)
        except OSError as error:
            messagebox.showerror("Could not create database", str(error), parent=self)
            return
        self._enter_workspace()

    def import_database(self) -> None:
        source = filedialog.askopenfilename(
            parent=self,
            title="Import violation records",
            filetypes=(
                ("CSV and Excel workbooks", "*.csv *.xlsx"),
                ("CSV files", "*.csv"),
                ("Excel workbooks", "*.xlsx"),
            ),
        )
        if not source:
            return

        try:
            count = database.import_database(Path(source), self.database_path)
        except (database.ImportValidationError, database.DataIntegrityError, OSError) as error:
            messagebox.showerror(
                "Could not import database",
                f"{error}\n\nChoose another file or cancel setup.",
                parent=self,
            )
            return

        messagebox.showinfo(
            "Import complete",
            f"Imported {count} record{'s' if count != 1 else ''}.",
            parent=self,
        )
        self._enter_workspace()

    def _enter_workspace(self) -> None:
        try:
            database.initialize_store(self.database_root)
        except (database.ImportValidationError, database.DataIntegrityError, OSError) as error:
            messagebox.showerror(
                "Could not open database",
                f"The local database could not be read:\n{error}",
                parent=self,
            )
            self.destroy()
            return

        if self.setup_surface is not None:
            self.setup_surface.destroy()
            self.setup_surface = None
        if self.shell is None:
            self._build_shell()
        self.show_home()

    def _build_shell(self) -> None:
        self.shell = ttk.Frame(self, style="App.TFrame")
        self.shell.pack(fill="both", expand=True)
        self.shell.columnconfigure(1, weight=1)
        self.shell.rowconfigure(0, weight=1)

        sidebar = ttk.Frame(self.shell, style="Sidebar.TFrame", width=250, padding=(16, 24))
        sidebar.grid(row=0, column=0, sticky="ns")
        sidebar.grid_propagate(False)
        sidebar.rowconfigure(7, weight=1)

        ttk.Label(sidebar, text="STUDENT\nRECORDS", style="Brand.TLabel").grid(
            row=0, column=0, sticky="w", padx=8
        )
        ttk.Frame(sidebar, style="GoldDivider.TFrame", height=3).grid(
            row=1, column=0, sticky="ew", padx=8, pady=(14, 18)
        )

        navigation = (
            ("home", "Home"),
            *((route, label) for route, label, _ in MODULES),
        )
        self.navigation_buttons = {}
        for row, (route, label) in enumerate(navigation, start=2):
            button = ttk.Button(
                sidebar,
                text=label,
                style="Nav.TButton",
                command=lambda selected=route: self.navigate(selected),
            )
            button.grid(row=row, column=0, sticky="ew", pady=3)
            self.navigation_buttons[route] = button

        ttk.Label(
            sidebar,
            text="Local CSV database\nStored on this device",
            style="SidebarNote.TLabel",
            justify="left",
        ).grid(row=8, column=0, sticky="sw", padx=8, pady=(20, 0))

        main = ttk.Frame(self.shell, style="App.TFrame", padding=(30, 24, 30, 28))
        main.grid(row=0, column=1, sticky="nsew")
        main.columnconfigure(0, weight=1)
        main.rowconfigure(1, weight=1)
        self.main_area = main
        self.page_area = ttk.Frame(main, style="App.TFrame")
        self.page_area.grid(row=1, column=0, sticky="nsew")
        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(0, weight=1)

    def navigate(self, route: str) -> None:
        routes = {
            "home": self.show_home,
            "violations": self.show_violations,
            "students": self.show_students,
            "reports": self.show_reports,
            "data": self.show_data_management,
        }
        page = routes.get(route)
        if page is not None:
            page()

    def _prepare_page(self, route: str, title: str, description: str) -> None:
        if self.page_area is None or self.main_area is None:
            return
        for child in self.page_area.winfo_children():
            child.destroy()
        if self.page_header is not None:
            self.page_header.destroy()

        for row in range(3):
            self.page_area.rowconfigure(row, weight=0)
        for column in range(2):
            self.page_area.columnconfigure(column, weight=0)
        self.page_area.columnconfigure(0, weight=1)

        for key, button in self.navigation_buttons.items():
            button.configure(style="NavActive.TButton" if key == route else "Nav.TButton")

        header = ttk.Frame(self.main_area, style="App.TFrame")
        self.page_header = header
        header.grid(row=0, column=0, sticky="ew", pady=(0, 22))
        header.columnconfigure(0, weight=1)
        ttk.Label(header, text=title, style="PageTitle.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        ttk.Label(header, text=description, style="Muted.TLabel", wraplength=650).grid(
            row=1, column=0, sticky="w", pady=(4, 0)
        )
        ttk.Label(header, text="LOCAL DATABASE", style="Pill.TLabel").grid(
            row=0, column=1, rowspan=2, sticky="e", padx=(16, 0)
        )

    def show_home(self) -> None:
        self._prepare_page("home", "Home", "Your student records workspace")
        if self.page_area is None:
            return
        counts = database.dashboard_counts(self.database_root)
        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(1, weight=1)

        hero = ttk.Frame(self.page_area, style="Hero.TFrame", padding=(24, 16))
        hero.grid(row=0, column=0, sticky="ew", pady=(0, 20))
        ttk.Label(hero, text="STUDENT RECORDS", style="HeroKicker.TLabel").pack(
            anchor="w", pady=(0, 6)
        )
        ttk.Label(
            hero,
            text="Welcome to your workspace",
            style="HeroTitle.TLabel",
        ).pack(anchor="w")
        ttk.Label(
            hero,
            text="Choose a section to continue. Your records stay in a local CSV file.",
            style="HeroBody.TLabel",
            wraplength=760,
        ).pack(anchor="w", pady=(6, 0))

        summary = ttk.Frame(self.page_area, style="App.TFrame")
        summary.grid(row=1, column=0, sticky="nsew")
        for column in range(3):
            summary.columnconfigure(column, weight=1)
        for index, (label, key) in enumerate(
            (
                ("Student records", "students"),
                ("Violation entries", "violations"),
                ("Clearance / graduation history entries", "clearance_history"),
            )
        ):
            card = ttk.Frame(summary, style="Card.TFrame", padding=12)
            card.grid(row=0, column=index, sticky="ew", padx=(0 if index == 0 else 8, 8))
            ttk.Label(card, text=label, style="CardBody.TLabel").pack(anchor="w")
            ttk.Label(
                card,
                text=str(counts[key]),
                style="CardTitle.TLabel",
                font=("Segoe UI", 24, "bold"),
            ).pack(anchor="w", pady=(4, 0))

        modules = ttk.Frame(summary, style="App.TFrame")
        modules.grid(row=1, column=0, columnspan=3, sticky="nsew", pady=(18, 0))
        modules.columnconfigure(0, weight=1)
        modules.columnconfigure(1, weight=1)
        modules.rowconfigure(0, weight=1)
        modules.rowconfigure(1, weight=1)
        for index, (route, title, description) in enumerate(MODULES):
            self._create_module_card(
                modules,
                route,
                title,
                description,
                row=index // 2,
                column=index % 2,
            )

    def _create_module_card(
        self,
        parent: ttk.Frame,
        route: str,
        title: str,
        description: str,
        *,
        row: int,
        column: int,
    ) -> None:
        card = ttk.Frame(parent, style="Card.TFrame", padding=14)
        card.grid(row=row, column=column, sticky="nsew", padx=8, pady=8)
        card.columnconfigure(0, weight=1)
        ttk.Label(card, text=title, style="CardTitle.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        ttk.Label(
            card,
            text=description,
            style="CardBody.TLabel",
            wraplength=340,
            justify="left",
        ).grid(row=1, column=0, sticky="nw", pady=(6, 8))
        ttk.Button(
            card,
            text="Open section",
            style="Primary.TButton",
            command=lambda selected=route: self.navigate(selected),
        ).grid(row=2, column=0, sticky="w")

    def show_violations(self) -> None:
        self._show_violations()

    def _show_violations(self, student_id: str | None = None) -> None:
        self._prepare_page(
            "violations",
            "Violation Management",
            "Manually record and review student-linked incident entries.",
        )
        if self.page_area is None:
            return
        try:
            records = database.list_violations(self.database_root, student_id)
            students = database.list_students(self.database_root)
        except (database.ImportValidationError, OSError) as error:
            messagebox.showerror("Could not open records", str(error), parent=self)
            self.show_home()
            return

        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(1, weight=1)

        tools = ttk.Frame(self.page_area, style="App.TFrame")
        tools.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        tools.columnconfigure(1, weight=1)
        ttk.Label(
            tools,
            text="Tap/type student ID or card ID, then press Enter",
            style="Muted.TLabel",
        ).grid(
            row=0, column=0, sticky="w", padx=(0, 8)
        )
        students_by_label = {
            f'{student["student_id"]} | {student["full_name"]}': student["student_id"]
            for student in students
        }
        selected_label = tk.StringVar(
            self,
            value=next(
                (
                    label
                    for label, identifier in students_by_label.items()
                    if identifier == student_id
                ),
                "",
            ),
        )
        lookup = ttk.Combobox(
            tools,
            textvariable=selected_label,
            values=tuple(students_by_label),
            state="normal",
        )
        lookup.grid(row=0, column=1, sticky="ew", padx=(0, 8))

        def find_violation_student(_event: object = None) -> None:
            scanned = selected_label.get().strip()
            try:
                match = database.lookup_student_scan(self.database_root, scanned)
            except database.DataIntegrityError as error:
                messagebox.showerror("Duplicate card assignment", str(error), parent=self)
                return
            if match is None:
                messagebox.showinfo(
                    "Student not found",
                    "No matching card ID or exact student ID was found. "
                    "Search the student directory or add the student first.",
                    parent=self,
                )
                return
            selected_label.set(
                f'{match["student_id"]} | {match["full_name"]}'
                + (f' · card {match["rfid_id"]}' if match.get("rfid_id") else "")
            )
            students_by_label[selected_label.get()] = match["student_id"]

        ttk.Button(
            tools,
            text="Find card / ID",
            style="Secondary.TButton",
            command=find_violation_student,
        ).grid(row=0, column=2, padx=(0, 8))
        ttk.Button(
            tools,
            text="Show student history",
            style="Secondary.TButton",
            command=lambda: self._open_selected_student(students_by_label, selected_label),
        ).grid(row=0, column=3, padx=(0, 8))
        ttk.Button(
            tools,
            text="Add violation entry",
            style="Primary.TButton",
            command=lambda: self._violation_dialog(
                selected_student_id=students_by_label.get(selected_label.get())
            ),
        ).grid(row=0, column=4)
        lookup.bind(
            "<Return>",
            find_violation_student,
        )

        if student_id:
            ttk.Label(
                self.page_area,
                text=f"Showing entries for student {student_id}",
                style="Muted.TLabel",
            ).grid(row=0, column=0, sticky="e")

        table_card = ttk.Frame(self.page_area, style="Card.TFrame", padding=14)
        table_card.grid(row=1, column=0, sticky="nsew")
        table_card.columnconfigure(0, weight=1)
        table_card.rowconfigure(1, weight=1)
        table_header = ttk.Frame(table_card, style="Card.TFrame")
        table_header.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 10))
        table_header.columnconfigure(0, weight=1)
        ttk.Label(table_header, text="Violation entries", style="CardTitle.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        ttk.Label(
            table_header,
            text=f"{len(records)} entries · counts are informational only",
            style="CardMuted.TLabel",
        ).grid(row=0, column=1, sticky="e")
        columns = (
            "date",
            "student_id",
            "student_name",
            "violation_name",
            "selected_class",
            "term",
            "school_year",
        )
        headings = (
            "Date",
            "Student ID",
            "Student name",
            "Violation name",
            "Class selected",
            "Term",
            "School year",
        )
        table = ttk.Treeview(table_card, columns=columns, show="headings", height=12)
        widths = (105, 110, 150, 280, 100, 95, 105)
        for column, heading, width in zip(columns, headings, widths):
            table.heading(column, text=heading)
            table.column(column, width=width, minwidth=80, stretch=True)
        names = {student["student_id"]: student["full_name"] for student in students}
        for record in records:
            table.insert(
                "",
                "end",
                iid=record["record_id"],
                values=(
                    record["date"],
                    record["student_id"],
                    names.get(record["student_id"], ""),
                    record["violation_name"],
                    record["selected_class"],
                    record["term"],
                    record["school_year"],
                ),
            )
        table.grid(row=1, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(table_card, orient="vertical", command=table.yview)
        scrollbar.grid(row=1, column=1, sticky="ns")
        table.configure(yscrollcommand=scrollbar.set)
        table.bind("<Double-1>", lambda _event: self._edit_selected_violation(table))

        actions = ttk.Frame(table_card, style="Card.TFrame")
        actions.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(12, 0))
        ttk.Button(
            actions,
            text="Edit selected",
            style="Secondary.TButton",
            command=lambda: self._edit_selected_violation(table),
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            actions,
            text="Delete selected",
            style="Secondary.TButton",
            command=lambda: self._delete_selected_violation(table),
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            actions,
            text="Add attachment",
            style="Secondary.TButton",
            command=lambda: self._add_violation_attachments(table),
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            actions,
            text="View attachments",
            style="Secondary.TButton",
            command=lambda: self._view_violation_attachments(table),
        ).pack(side="left")

    def _open_selected_student(
        self,
        students_by_label: dict[str, str],
        selected_label: tk.StringVar,
    ) -> None:
        student_id = students_by_label.get(selected_label.get())
        if student_id is None:
            messagebox.showinfo(
                "Choose a student",
                "Select a student from the list before opening their history.",
                parent=self,
            )
            return
        self.show_student_profile(student_id)

    def show_students(self, query: str = "") -> None:
        self._prepare_page(
            "students",
            "Student Management",
            "College student directory and profile history.",
        )
        if self.page_area is None:
            return
        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(1, weight=1)
        search_area = ttk.Frame(self.page_area, style="App.TFrame")
        search_area.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        search_area.columnconfigure(1, weight=1)

        search_var = tk.StringVar(self, value=query)
        ttk.Label(
            search_area,
            text="Find by ID, name, program, or card ID",
            style="Muted.TLabel",
        ).grid(
            row=0, column=0, sticky="w", padx=(0, 8)
        )
        search = ttk.Entry(search_area, textvariable=search_var)
        search.grid(row=0, column=1, sticky="ew", padx=(0, 8))
        ttk.Button(
            search_area,
            text="Search",
            style="Secondary.TButton",
            command=lambda: self.show_students(search_var.get()),
        ).grid(row=0, column=2, padx=(0, 8))
        ttk.Button(
            search_area,
            text="Add student",
            style="Primary.TButton",
            command=lambda: self._student_dialog(),
        ).grid(row=0, column=3)

        reader_entry_var = tk.StringVar(self)

        def find_reader_id(_event: object = None) -> None:
            entered_id = reader_entry_var.get().strip()
            try:
                match = database.lookup_student_scan(self.database_root, entered_id)
            except database.DataIntegrityError as error:
                messagebox.showerror("Duplicate card assignment", str(error), parent=self)
                return
            if match is None:
                messagebox.showinfo(
                    "Student not found",
                    "No matching card ID or exact student ID was found. "
                    "Use manual search or add the student.",
                    parent=self,
                )
                return
            self.show_student_profile(match["student_id"])

        reader_bar = ttk.Frame(search_area, style="App.TFrame")
        reader_bar.grid(row=1, column=0, columnspan=4, sticky="ew", pady=(8, 0))
        reader_bar.columnconfigure(1, weight=1)
        ttk.Label(
            reader_bar,
            text="Keyboard-emulating reader: tap card or type card/student ID",
            style="Muted.TLabel",
        ).grid(row=0, column=0, sticky="w", padx=(0, 8))
        reader_entry = ttk.Entry(reader_bar, textvariable=reader_entry_var)
        reader_entry.grid(row=0, column=1, sticky="ew", padx=(0, 8))
        ttk.Button(
            reader_bar,
            text="Find exact ID",
            style="Secondary.TButton",
            command=find_reader_id,
        ).grid(row=0, column=2)
        reader_entry.bind("<Return>", find_reader_id)

        lookup = ttk.Frame(self.page_area, style="Card.TFrame", padding=12)
        lookup.grid(row=1, column=0, sticky="nsew")
        lookup.columnconfigure(0, weight=1)
        lookup.rowconfigure(1, weight=1)
        ttk.Label(lookup, text="Student records", style="CardTitle.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        ttk.Label(
            lookup,
            text="Manual search and student-number lookup remain available.",
            style="CardMuted.TLabel",
            wraplength=800,
        ).grid(row=0, column=1, sticky="e")

        students = database.list_students(self.database_root, search_var.get())
        columns = ("student_id", "rfid_id", "full_name", "college", "program", "year_level")
        table = ttk.Treeview(lookup, columns=columns, show="headings", height=13)
        for column, heading, width in (
            ("student_id", "Student ID", 140),
            ("rfid_id", "RFID / card ID", 160),
            ("full_name", "Full name", 230),
            ("college", "College", 180),
            ("program", "Program", 220),
            ("year_level", "Year level", 110),
        ):
            table.heading(column, text=heading)
            table.column(column, width=width, minwidth=90, stretch=True)
        for student in students:
            table.insert(
                "",
                "end",
                values=tuple(student[field] for field in columns),
            )
        table.grid(row=1, column=0, sticky="nsew")
        reader_scroll = ttk.Scrollbar(lookup, orient="vertical", command=table.yview)
        reader_scroll.grid(row=1, column=1, sticky="ns")
        table.configure(yscrollcommand=reader_scroll.set)

        def selected_student() -> dict[str, str] | None:
            selection = table.selection()
            if not selection:
                messagebox.showinfo("Select a student", "Choose a student row first.", parent=self)
                return None
            values = table.item(selection[0], "values")
            return database.get_student(self.database_root, str(values[0]))

        buttons = ttk.Frame(lookup, style="Card.TFrame")
        buttons.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(
            buttons,
            text="Open profile and history",
            style="Primary.TButton",
            command=lambda: (
                self.show_student_profile(student["student_id"])
                if (student := selected_student()) is not None
                else None
            ),
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            buttons,
            text="Edit selected",
            style="Secondary.TButton",
            command=lambda: (
                self._student_dialog(student)
                if (student := selected_student()) is not None
                else None
            ),
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            buttons,
            text="Delete selected",
            style="Secondary.TButton",
            command=lambda: (
                self._delete_student(student["student_id"])
                if (student := selected_student()) is not None
                else None
            ),
        ).pack(side="left")
        table.bind(
            "<Double-1>",
            lambda _event: (
                self.show_student_profile(student["student_id"])
                if (student := selected_student()) is not None
                else None
            ),
        )

    def _student_dialog(self, student: dict[str, str] | None = None) -> None:
        editing = student is not None
        dialog = tk.Toplevel(self)
        dialog.title("Edit student" if editing else "Add student")
        dialog.configure(background=COLORS["background"])
        dialog.transient(self)
        dialog.grab_set()
        dialog.geometry("600x590")
        body = ttk.Frame(dialog, style="App.TFrame", padding=24)
        body.pack(fill="both", expand=True)
        ttk.Label(
            body,
            text="Edit student record" if editing else "Add college student",
            style="PageTitle.TLabel",
        ).pack(anchor="w", pady=(0, 16))
        variables = {
            field: tk.StringVar(dialog, value=(student or {}).get(field, ""))
            for field in database.STUDENT_FIELDS
        }
        labels = (
            ("Student ID *", "student_id"),
            ("Full name *", "full_name"),
            ("College", "college"),
            ("Program / course", "program"),
            ("Year level", "year_level"),
            ("RFID / card ID (optional)", "rfid_id"),
            ("Notes", "notes"),
        )
        for label, field in labels:
            ttk.Label(body, text=label, style="Muted.TLabel").pack(anchor="w", pady=(6, 3))
            entry = ttk.Entry(body, textvariable=variables[field])
            entry.pack(fill="x")
            if editing and field == "student_id":
                entry.configure(state="readonly")
            if field == "rfid_id":
                ttk.Label(
                    body,
                    text="Tap/type the card ID here, then review the form and explicitly save.",
                    style="Muted.TLabel",
                    wraplength=520,
                ).pack(anchor="w", pady=(3, 0))
                if not editing:
                    entry.focus_set()

        def save() -> None:
            record = {field: variable.get() for field, variable in variables.items()}
            try:
                if editing:
                    database.update_student(self.database_root, student["student_id"], record)
                else:
                    database.create_student(self.database_root, record)
            except (ValueError, OSError, database.DataIntegrityError) as error:
                messagebox.showerror("Could not save student", str(error), parent=dialog)
                return
            dialog.destroy()
            self.show_students()

        ttk.Button(body, text="Save student", style="Primary.TButton", command=save).pack(
            anchor="e", pady=(20, 0)
        )

    def _delete_student(self, student_id: str) -> None:
        if not messagebox.askyesno(
            "Delete student",
            f"Delete student {student_id}? Students with linked history cannot be deleted.",
            parent=self,
        ):
            return
        try:
            database.delete_student(self.database_root, student_id)
        except (database.DataIntegrityError, OSError) as error:
            messagebox.showerror("Could not delete student", str(error), parent=self)
            return
        self.show_students()

    def show_student_profile(self, student_id: str) -> None:
        student = database.get_student(self.database_root, student_id)
        if student is None:
            messagebox.showerror("Student not found", "This student record no longer exists.", parent=self)
            self.show_students()
            return
        self._prepare_page(
            "students",
            "Student Profile",
            "Profile and recorded history. Counts are descriptive only.",
        )
        if self.page_area is None:
            return
        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(1, weight=1)
        self.page_area.rowconfigure(2, weight=1)

        profile = ttk.Frame(self.page_area, style="Card.TFrame", padding=18)
        profile.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        profile.columnconfigure(1, weight=1)
        ttk.Label(profile, text=student["full_name"], style="CardTitle.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w"
        )
        details = (
            ("Student ID", "student_id"),
            ("College", "college"),
            ("Program / course", "program"),
            ("Year level", "year_level"),
            ("Notes", "notes"),
        )
        for row, (label, field) in enumerate(details, start=1):
            ttk.Label(profile, text=label, style="CardMuted.TLabel").grid(
                row=row, column=0, sticky="nw", padx=(0, 16), pady=2
            )
            ttk.Label(
                profile,
                text=student.get(field, "") or "Not specified",
                style="CardBody.TLabel",
                wraplength=650,
            ).grid(row=row, column=1, sticky="nw", pady=2)
        ttk.Button(
            profile,
            text="Edit student",
            style="Secondary.TButton",
            command=lambda: self._student_dialog(student),
        ).grid(row=1, column=2, rowspan=2, padx=(16, 0), sticky="ne")

        violations = database.list_violations(self.database_root, student_id)
        events = database.list_clearance_history(self.database_root, student_id)
        counts = database.profile_counts(self.database_root, student_id)
        history = ttk.Frame(self.page_area, style="Card.TFrame", padding=14)
        history.grid(row=1, column=0, sticky="nsew", pady=(0, 12))
        history.columnconfigure(0, weight=1)
        history.rowconfigure(1, weight=1)
        heading = ttk.Frame(history, style="Card.TFrame")
        heading.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        heading.columnconfigure(0, weight=1)
        ttk.Label(heading, text="Violation history", style="CardTitle.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        ttk.Label(
            heading,
            text=f"{len(violations)} entries · informational only",
            style="CardMuted.TLabel",
        ).grid(row=0, column=1, sticky="e")
        self._populate_violation_tree(history, violations, student_id)

        clearance = ttk.Frame(self.page_area, style="Card.TFrame", padding=14)
        clearance.grid(row=2, column=0, sticky="nsew")
        clearance.columnconfigure(0, weight=1)
        clearance.rowconfigure(1, weight=1)
        ttk.Label(
            clearance,
            text="Clearance and graduation history",
            style="CardTitle.TLabel",
        ).grid(row=0, column=0, sticky="w", pady=(0, 8))
        self._populate_clearance_tree(clearance, events)
        event_buttons = ttk.Frame(clearance, style="Card.TFrame")
        event_buttons.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        ttk.Button(
            event_buttons,
            text="Add history entry",
            style="Secondary.TButton",
            command=lambda: self._clearance_dialog(student_id),
        ).pack(side="left")

        count_summary = " · ".join(
            f"{group.replace('_', ' ').title()}: "
            + (", ".join(f"{key} {count}" for key, count in sorted(values.items())) or "0")
            for group, values in counts.items()
        )
        ttk.Label(
            clearance,
            text=f"Recorded counts (not used for decisions): {count_summary}",
            style="CardMuted.TLabel",
            wraplength=840,
        ).grid(row=3, column=0, sticky="w", pady=(8, 0))
        ttk.Button(
            event_buttons,
            text="Add violation",
            style="Primary.TButton",
            command=lambda: self._violation_dialog(selected_student_id=student_id),
        ).pack(side="right")

    def _populate_violation_tree(
        self,
        parent: ttk.Frame,
        records: list[dict[str, str]],
        student_id: str | None = None,
    ) -> ttk.Treeview:
        columns = ("date", "violation_name", "selected_class", "term", "school_year", "description")
        table = ttk.Treeview(parent, columns=columns, show="headings", height=6)
        for column, heading, width in (
            ("date", "Date", 105),
            ("violation_name", "Handbook violation", 280),
            ("selected_class", "Class selected", 100),
            ("term", "Term", 95),
            ("school_year", "School year", 110),
            ("description", "Incident details", 250),
        ):
            table.heading(column, text=heading)
            table.column(column, width=width, minwidth=80, stretch=True)
        for record in records:
            table.insert(
                "",
                "end",
                iid=record["record_id"],
                values=tuple(record.get(field, "") for field in columns),
            )
        table.grid(row=1, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(parent, orient="vertical", command=table.yview)
        scroll.grid(row=1, column=1, sticky="ns")
        table.configure(yscrollcommand=scroll.set)
        table.bind("<Double-1>", lambda _event: self._edit_selected_violation(table))
        return table

    def _populate_clearance_tree(
        self, parent: ttk.Frame, records: list[dict[str, str]]
    ) -> ttk.Treeview:
        columns = ("event_date", "event_type", "term", "school_year", "notes")
        table = ttk.Treeview(parent, columns=columns, show="headings", height=4)
        for column, heading, width in (
            ("event_date", "Date", 110),
            ("event_type", "History category", 170),
            ("term", "Term", 110),
            ("school_year", "School year", 120),
            ("notes", "Staff note", 420),
        ):
            table.heading(column, text=heading)
            table.column(column, width=width, minwidth=80, stretch=True)
        for record in records:
            table.insert(
                "",
                "end",
                values=tuple(record.get(field, "") for field in columns),
            )
        table.grid(row=1, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(parent, orient="vertical", command=table.yview)
        scroll.grid(row=1, column=1, sticky="ns")
        table.configure(yscrollcommand=scroll.set)
        return table

    def _clearance_dialog(self, student_id: str) -> None:
        dialog = tk.Toplevel(self)
        dialog.title("Add clearance or graduation history")
        dialog.transient(self)
        dialog.grab_set()
        dialog.configure(background=COLORS["background"])
        dialog.geometry("520x440")
        body = ttk.Frame(dialog, style="App.TFrame", padding=24)
        body.pack(fill="both", expand=True)
        variables = {
            "event_type": tk.StringVar(dialog, value="Clearance"),
            "event_date": tk.StringVar(dialog, value=date.today().isoformat()),
            "term": tk.StringVar(dialog),
            "school_year": tk.StringVar(dialog),
            "notes": tk.StringVar(dialog),
        }
        ttk.Label(
            body,
            text="Record a history entry",
            style="PageTitle.TLabel",
        ).pack(anchor="w", pady=(0, 12))
        for label, field in (
            ("History category", "event_type"),
            ("Date * (YYYY-MM-DD)", "event_date"),
            ("Term (optional)", "term"),
            ("School year (optional)", "school_year"),
            ("Staff note (optional)", "notes"),
        ):
            ttk.Label(body, text=label, style="Muted.TLabel").pack(anchor="w", pady=(5, 2))
            if field == "event_type":
                ttk.Combobox(
                    body,
                    textvariable=variables[field],
                    values=("Clearance", "Graduation"),
                    state="readonly",
                ).pack(fill="x")
            else:
                ttk.Entry(body, textvariable=variables[field]).pack(fill="x")

        def save() -> None:
            record = {
                **{field: var.get() for field, var in variables.items()},
                "student_id": student_id,
            }
            try:
                date.fromisoformat(record["event_date"])
                database.add_clearance_history(self.database_root, record)
            except (ValueError, OSError) as error:
                messagebox.showerror("Could not save history", str(error), parent=dialog)
                return
            dialog.destroy()
            self.show_student_profile(student_id)

        ttk.Button(body, text="Save history entry", style="Primary.TButton", command=save).pack(
            anchor="e", pady=(16, 0)
        )

    def _violation_dialog(
        self,
        *,
        selected_student_id: str | None = None,
        existing: dict[str, str] | None = None,
    ) -> None:
        students = database.list_students(self.database_root)
        if not students:
            messagebox.showinfo(
                "Add a student first",
                "Violation entries must be linked to an existing student.",
                parent=self,
            )
            self.show_students()
            return
        dialog = tk.Toplevel(self)
        dialog.title("Edit violation entry" if existing else "Add violation entry")
        dialog.transient(self)
        dialog.grab_set()
        dialog.configure(background=COLORS["background"])
        dialog.geometry("760x720")
        body = ttk.Frame(dialog, style="App.TFrame", padding=24)
        body.pack(fill="both", expand=True)
        ttk.Label(
            body,
            text="Edit violation entry" if existing else "Record a violation entry",
            style="PageTitle.TLabel",
        ).pack(anchor="w", pady=(0, 4))
        ttk.Label(
            body,
            text=(
                "This is a staff-entered record only. Class must be chosen manually; "
                "no guilt, sanction, or clearance decision is generated."
            ),
            style="Muted.TLabel",
            wraplength=680,
        ).pack(anchor="w", pady=(0, 10))

        student_labels = {
            f'{student["student_id"]} | {student["full_name"]}': student["student_id"]
            for student in students
        }
        initial_student = (existing or {}).get("student_id", selected_student_id or "")
        initial_student_label = next(
            (label for label, identifier in student_labels.items() if identifier == initial_student),
            "",
        )
        student_var = tk.StringVar(dialog, value=initial_student_label)
        ttk.Label(body, text="Student *", style="Muted.TLabel").pack(anchor="w")
        student_picker = ttk.Combobox(
            body,
            textvariable=student_var,
            values=tuple(student_labels),
            state="readonly",
        )
        student_picker.pack(fill="x", pady=(3, 8))

        values = {
            "violation_name": tk.StringVar(dialog, value=(existing or {}).get("violation_name", "")),
            "selected_class": tk.StringVar(dialog, value=(existing or {}).get("selected_class", "")),
            "date": tk.StringVar(dialog, value=(existing or {}).get("date", date.today().isoformat())),
            "term": tk.StringVar(dialog, value=(existing or {}).get("term", "")),
            "school_year": tk.StringVar(dialog, value=(existing or {}).get("school_year", "")),
            "description": tk.StringVar(dialog, value=(existing or {}).get("description", "")),
            "notes": tk.StringVar(dialog, value=(existing or {}).get("notes", "")),
        }
        violation_names = tuple(str(item["name"]) for item in policy_catalog.VIOLATIONS)
        ttk.Label(body, text="Handbook violation name *", style="Muted.TLabel").pack(
            anchor="w"
        )
        violation_picker = ttk.Combobox(
            body,
            textvariable=values["violation_name"],
            values=violation_names,
            state="normal",
        )
        violation_picker.pack(fill="x", pady=(3, 2))
        policy_hint = tk.StringVar(dialog)
        ttk.Label(body, textvariable=policy_hint, style="CardMuted.TLabel").pack(
            anchor="w", pady=(0, 6)
        )
        ttk.Label(body, text="Staff-selected class *", style="Muted.TLabel").pack(anchor="w")
        class_picker = ttk.Combobox(
            body,
            textvariable=values["selected_class"],
            state="readonly",
        )
        class_picker.pack(fill="x", pady=(3, 8))
        class_choices: tuple[str, ...] = ()

        def set_class_choices(_event: object = None) -> None:
            nonlocal class_choices
            entry = policy_catalog.BY_NAME.get(values["violation_name"].get())
            choices = tuple(entry["classes"]) if entry else ()
            if not choices:
                choices = policy_catalog.CLASSES
                hint = "No class was clearly transcribed for this name; choose manually from A–F."
            elif len(choices) > 1:
                hint = "The handbook lists multiple possible classes; OSA staff must choose one."
            else:
                hint = "The handbook lists a class, but it is not applied automatically; choose manually."
            if entry and entry["review_note"]:
                hint += f" Review note: {entry['review_note']}"
            policy_hint.set(hint)
            class_choices = choices
            class_picker.configure(values=choices)
            if values["selected_class"].get() not in choices:
                values["selected_class"].set("")

        violation_picker.bind("<<ComboboxSelected>>", set_class_choices)
        violation_picker.bind("<FocusOut>", set_class_choices)
        set_class_choices()
        if existing and existing.get("selected_class"):
            class_picker.set(existing["selected_class"])

        for label, field in (
            ("Date * (YYYY-MM-DD)", "date"),
            ("Term (optional; enter manually)", "term"),
            ("School year (optional; enter manually)", "school_year"),
            ("Incident details", "description"),
            ("Staff notes", "notes"),
        ):
            ttk.Label(body, text=label, style="Muted.TLabel").pack(anchor="w", pady=(5, 2))
            ttk.Entry(body, textvariable=values[field]).pack(fill="x")

        def save() -> None:
            record = {field: variable.get().strip() for field, variable in values.items()}
            record["student_id"] = student_labels.get(student_var.get(), "")
            entry = policy_catalog.BY_NAME.get(record["violation_name"])
            record["violation_code"] = str(entry["code"]) if entry else ""
            if not record["description"]:
                record["description"] = record["violation_name"]
            try:
                date.fromisoformat(record["date"])
                if not record["student_id"]:
                    raise ValueError("Select a student from the list.")
                if not record["violation_name"]:
                    raise ValueError("Enter or select a violation name.")
                if record["selected_class"] not in class_choices:
                    raise ValueError("Select a class manually.")
                if existing:
                    database.update_violation(
                        self.database_root,
                        existing["record_id"],
                        record,
                    )
                else:
                    database.create_violation(self.database_root, record)
            except (ValueError, OSError, database.DataIntegrityError) as error:
                messagebox.showerror("Could not save entry", str(error), parent=dialog)
                return
            dialog.destroy()
            self._show_violations(student_id=record["student_id"])

        buttons = ttk.Frame(body, style="App.TFrame")
        buttons.pack(fill="x", pady=(16, 0))
        ttk.Button(buttons, text="Cancel", style="Secondary.TButton", command=dialog.destroy).pack(
            side="right", padx=(8, 0)
        )
        ttk.Button(buttons, text="Save entry", style="Primary.TButton", command=save).pack(
            side="right"
        )

    def _selected_violation(self, table: ttk.Treeview) -> dict[str, str] | None:
        selection = table.selection()
        if not selection:
            messagebox.showinfo("Select an entry", "Choose a violation entry first.", parent=self)
            return None
        return next(
            (
                record
                for record in database.list_violations(self.database_root)
                if record["record_id"] == selection[0]
            ),
            None,
        )

    def _edit_selected_violation(self, table: ttk.Treeview) -> None:
        record = self._selected_violation(table)
        if record:
            self._violation_dialog(existing=record)

    def _delete_selected_violation(self, table: ttk.Treeview) -> None:
        record = self._selected_violation(table)
        if record is None:
            return
        if not messagebox.askyesno(
            "Delete violation entry",
            "Delete this staff-entered record? Entries with attachments cannot be deleted.",
            parent=self,
        ):
            return
        try:
            database.delete_violation(self.database_root, record["record_id"])
        except (database.DataIntegrityError, OSError) as error:
            messagebox.showerror("Could not delete entry", str(error), parent=self)
            return
        self._show_violations()

    def _add_violation_attachments(self, table: ttk.Treeview) -> None:
        record = self._selected_violation(table)
        if record is None:
            return
        paths = filedialog.askopenfilenames(
            parent=self,
            title="Attach documents or images",
            filetypes=(
                ("Documents and images", "*.pdf *.png *.jpg *.jpeg *.gif *.webp *.doc *.docx *.odt *.txt *.rtf"),
                ("All files", "*.*"),
            ),
        )
        for path in paths:
            try:
                database.add_attachment(self.database_root, record["record_id"], Path(path))
            except (ValueError, OSError, database.DataIntegrityError) as error:
                messagebox.showerror("Could not add attachment", str(error), parent=self)
                return
        messagebox.showinfo("Attachments saved", "Selected files were copied into app-managed storage.", parent=self)

    def _view_violation_attachments(self, table: ttk.Treeview) -> None:
        record = self._selected_violation(table)
        if record is None:
            return
        attachments = database.list_attachments(self.database_root, record["record_id"])
        if not attachments:
            messagebox.showinfo("No attachments", "No documents or images are attached.", parent=self)
            return
        dialog = tk.Toplevel(self)
        dialog.title("Violation attachments")
        dialog.transient(self)
        dialog.geometry("640x360")
        body = ttk.Frame(dialog, style="App.TFrame", padding=18)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Attached files", style="PageTitle.TLabel").pack(
            anchor="w", pady=(0, 10)
        )
        table_view = ttk.Treeview(
            body,
            columns=("name", "added_at"),
            show="headings",
            height=8,
        )
        table_view.heading("name", text="Original file name")
        table_view.heading("added_at", text="Added")
        table_view.column("name", width=360)
        table_view.column("added_at", width=180)
        for attachment in attachments:
            table_view.insert(
                "",
                "end",
                iid=attachment["attachment_id"],
                values=(attachment["original_name"], attachment["added_at"]),
            )
        table_view.pack(fill="both", expand=True)

        def open_selected() -> None:
            selection = table_view.selection()
            if not selection:
                messagebox.showinfo("Select a file", "Choose an attachment first.", parent=dialog)
                return
            attachment = next(
                item for item in attachments if item["attachment_id"] == selection[0]
            )
            path = self.database_root / "attachments" / attachment["stored_name"]
            if not path.is_file():
                messagebox.showerror("File not found", f"Attachment is missing:\n{path}", parent=dialog)
                return
            try:
                if sys.platform == "win32":
                    os.startfile(str(path))
                else:
                    messagebox.showinfo(
                        "Attachment location",
                        f"Open this copied file with your preferred application:\n{path}",
                        parent=dialog,
                    )
            except OSError as error:
                messagebox.showerror("Could not open attachment", str(error), parent=dialog)

        def remove_selected() -> None:
            selection = table_view.selection()
            if not selection:
                return
            if not messagebox.askyesno("Remove attachment", "Remove this copied file?", parent=dialog):
                return
            try:
                database.remove_attachment(self.database_root, selection[0])
            except (OSError, database.DataIntegrityError) as error:
                messagebox.showerror("Could not remove attachment", str(error), parent=dialog)
                return
            table_view.delete(selection[0])

        file_actions = ttk.Frame(body, style="App.TFrame")
        file_actions.pack(fill="x", pady=(8, 0))
        ttk.Button(
            file_actions,
            text="Remove selected attachment",
            style="Secondary.TButton",
            command=remove_selected,
        ).pack(side="right")
        ttk.Button(
            file_actions,
            text="Open selected file",
            style="Primary.TButton",
            command=open_selected,
        ).pack(side="right", padx=(0, 8))

    def show_reports(self) -> None:
        self._show_placeholder(
            "reports",
            "Report Management",
            "Reporting is not implemented yet. This app does not calculate report summaries "
            "or apply violation rules.",
        )

    def show_data_management(self) -> None:
        self._prepare_page(
            "data",
            "Data Management",
            "Backups, edit history, and data import/export.",
        )
        if self.page_area is None:
            return
        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(0, weight=1)
        card = ttk.Frame(self.page_area, style="Card.TFrame", padding=20)
        card.grid(row=0, column=0, sticky="nsew")
        ttk.Label(card, text="Local data files", style="CardTitle.TLabel").pack(anchor="w")
        ttk.Label(
            card,
            text=(
                f"Stored beside the application: {self.database_root}\n"
                "Backups and copied attachments are kept in app-managed subfolders."
            ),
            style="CardBody.TLabel",
            wraplength=800,
            justify="left",
        ).pack(anchor="w", pady=(6, 18))

        actions = ttk.Frame(card, style="Card.TFrame")
        actions.pack(fill="x")
        collection_names = {
            "Students": "students",
            "Violations": "violations",
            "Clearance history": "clearance",
            "Edit history": "audit",
        }
        collection_var = tk.StringVar(card, value="Students")
        ttk.Label(actions, text="Data set", style="CardMuted.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 8)
        )
        collection_picker = ttk.Combobox(
            actions,
            textvariable=collection_var,
            values=tuple(collection_names),
            state="readonly",
            width=24,
        )
        collection_picker.grid(row=0, column=1, sticky="w", padx=(0, 12))

        import_button = ttk.Button(
            actions,
            text="Import CSV / Excel",
            style="Secondary.TButton",
            command=lambda: self._import_data(collection_names[collection_var.get()]),
        )
        import_button.grid(row=0, column=2, padx=(0, 8))

        def update_import_availability(_event: object = None) -> None:
            import_button.configure(
                state="disabled" if collection_var.get() == "Edit history" else "normal"
            )

        collection_picker.bind("<<ComboboxSelected>>", update_import_availability)
        update_import_availability()
        ttk.Button(
            actions,
            text="Export CSV",
            style="Secondary.TButton",
            command=lambda: self._export_data(
                collection_names[collection_var.get()], excel=False
            ),
        ).grid(row=0, column=3, padx=(0, 8))
        ttk.Button(
            actions,
            text="Export Excel",
            style="Secondary.TButton",
            command=lambda: self._export_data(
                collection_names[collection_var.get()], excel=True
            ),
        ).grid(row=0, column=4)
        ttk.Button(
            card,
            text="Create full data backup",
            style="Primary.TButton",
            command=self._create_backup,
        ).pack(anchor="w", pady=(18, 14))
        ttk.Label(
            card,
            text="Recent edit history",
            style="CardTitle.TLabel",
        ).pack(anchor="w", pady=(4, 8))
        history = database.list_audit_history(self.database_root)
        table = ttk.Treeview(
            card,
            columns=("changed_at", "action", "entity", "entity_id", "before_json", "after_json"),
            show="headings",
            height=10,
        )
        for column, heading, width in (
            ("changed_at", "Changed at", 180),
            ("action", "Action", 95),
            ("entity", "Record type", 140),
            ("entity_id", "Record ID", 210),
            ("before_json", "Before (JSON)", 260),
            ("after_json", "After (JSON)", 260),
        ):
            table.heading(column, text=heading)
            table.column(column, width=width, minwidth=80, stretch=True)
        for record in history:
            table.insert(
                "",
                "end",
                values=tuple(record[field] for field in (
                    "changed_at", "action", "entity", "entity_id", "before_json", "after_json"
                )),
            )
        table.pack(fill="both", expand=True)
        ttk.Label(
            card,
            text=(
                "Import updates/adds rows in the selected dataset. Violation entries must "
                "reference a student already in this database. Export does not include copied attachments."
            ),
            style="CardMuted.TLabel",
            wraplength=800,
        ).pack(anchor="w", pady=(10, 0))

    def _import_data(self, collection: str) -> None:
        source = filedialog.askopenfilename(
            parent=self,
            title="Import data",
            filetypes=(("CSV and Excel workbooks", "*.csv *.xlsx"),),
        )
        if not source:
            return
        try:
            count = database.import_collection(self.database_root, collection, Path(source))
        except (ValueError, OSError, database.ImportValidationError, database.DataIntegrityError) as error:
            messagebox.showerror("Import failed", str(error), parent=self)
            return
        messagebox.showinfo("Import complete", f"Imported {count} rows.", parent=self)
        self.show_data_management()

    def _export_data(self, collection: str, *, excel: bool) -> None:
        suffix = ".xlsx" if excel else ".csv"
        destination = filedialog.asksaveasfilename(
            parent=self,
            title="Export data",
            defaultextension=suffix,
            filetypes=(("Excel workbook", "*.xlsx"),) if excel else (("CSV file", "*.csv"),),
        )
        if not destination:
            return
        try:
            count = database.export_collection(
                self.database_root,
                collection,
                Path(destination),
                excel=excel,
            )
        except (ValueError, OSError) as error:
            messagebox.showerror("Export failed", str(error), parent=self)
            return
        messagebox.showinfo("Export complete", f"Exported {count} rows.", parent=self)

    def _create_backup(self) -> None:
        try:
            destination = database.create_backup(self.database_root)
        except OSError as error:
            messagebox.showerror("Backup failed", str(error), parent=self)
            return
        messagebox.showinfo("Backup created", f"Local backup saved to:\n{destination}", parent=self)

    def _show_placeholder(self, route: str, title: str, message: str) -> None:
        self._prepare_page(route, title, "This section is ready for future features.")
        if self.page_area is None:
            return
        self.page_area.columnconfigure(0, weight=1)
        card = ttk.Frame(self.page_area, style="Card.TFrame", padding=24)
        card.grid(row=0, column=0, sticky="new")
        ttk.Label(card, text=title, style="CardTitle.TLabel").pack(anchor="w")
        ttk.Label(
            card,
            text=message,
            style="CardBody.TLabel",
            wraplength=720,
            justify="left",
        ).pack(anchor="w", pady=(10, 0))


if __name__ == "__main__":
    ViolationApp().mainloop()
