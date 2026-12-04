import sys
from datetime import date
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import database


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
        "A separate student directory is not available yet.",
    ),
    (
        "reports",
        "Report Management",
        "Reporting tools are not available yet.",
    ),
    (
        "data",
        "Data Management",
        "See where your local CSV database is stored.",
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
        self.database_path = application_directory() / DATABASE_FILENAME
        self.setup_surface: ttk.Frame | None = None
        self.shell: ttk.Frame | None = None
        self.main_area: ttk.Frame | None = None
        self.page_area: ttk.Frame | None = None
        self.page_header: ttk.Frame | None = None
        self.navigation_buttons: dict[str, ttk.Button] = {}
        self._configure_styles()

        if self.database_path.exists():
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
        except (database.ImportValidationError, OSError) as error:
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
            database.load_records(self.database_path)
        except (database.ImportValidationError, OSError) as error:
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
            row=1, column=0, sticky="ew", padx=8, pady=(16, 22)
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
        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(1, weight=1)

        hero = ttk.Frame(self.page_area, style="Hero.TFrame", padding=(24, 22))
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

        cards = ttk.Frame(self.page_area, style="App.TFrame")
        cards.grid(row=1, column=0, sticky="nsew")
        cards.columnconfigure(0, weight=1)
        cards.columnconfigure(1, weight=1)
        cards.rowconfigure(0, weight=1)
        cards.rowconfigure(1, weight=1)
        for index, (route, title, description) in enumerate(MODULES):
            self._create_module_card(
                cards,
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
        card = ttk.Frame(parent, style="Card.TFrame", padding=20)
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
        ).grid(row=1, column=0, sticky="nw", pady=(8, 18))
        ttk.Button(
            card,
            text="Open section",
            style="Primary.TButton",
            command=lambda selected=route: self.navigate(selected),
        ).grid(row=2, column=0, sticky="w")

    def show_violations(self) -> None:
        self._prepare_page(
            "violations",
            "Violation Management",
            "Review and add student violation records.",
        )
        if self.page_area is None:
            return
        try:
            records = database.load_records(self.database_path)
        except (database.ImportValidationError, OSError) as error:
            messagebox.showerror("Could not open records", str(error), parent=self)
            self.show_home()
            return

        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(0, weight=1)
        self.page_area.rowconfigure(1, weight=0)

        table_card = ttk.Frame(self.page_area, style="Card.TFrame", padding=14)
        table_card.grid(row=0, column=0, sticky="nsew", pady=(0, 16))
        table_card.columnconfigure(0, weight=1)
        table_card.rowconfigure(1, weight=1)
        table_title = ttk.Frame(table_card, style="Card.TFrame")
        table_title.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 10))
        table_title.columnconfigure(0, weight=1)
        ttk.Label(table_title, text="Existing records", style="CardTitle.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        record_count = tk.StringVar(value=f"{len(records)} records")
        ttk.Label(table_title, textvariable=record_count, style="Muted.TLabel").grid(
            row=0, column=1, sticky="e"
        )

        columns = database.FIELDS
        table = ttk.Treeview(table_card, columns=columns, show="headings", height=7)
        headings = {
            "student_id": "Student ID",
            "student_name": "Student name",
            "violation_description": "Violation description",
            "date": "Date",
            "notes": "Notes",
        }
        widths = {
            "student_id": 110,
            "student_name": 150,
            "violation_description": 250,
            "date": 110,
            "notes": 180,
        }
        for column in columns:
            table.heading(column, text=headings[column])
            table.column(column, width=widths[column], minwidth=90, stretch=True)
        table.grid(row=1, column=0, sticky="nsew")
        vertical_scrollbar = ttk.Scrollbar(
            table_card, orient="vertical", command=table.yview
        )
        vertical_scrollbar.grid(row=1, column=1, sticky="ns")
        horizontal_scrollbar = ttk.Scrollbar(
            table_card, orient="horizontal", command=table.xview
        )
        horizontal_scrollbar.grid(row=2, column=0, sticky="ew")
        table.configure(
            yscrollcommand=vertical_scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set,
        )
        for record in records:
            table.insert("", "end", values=tuple(record[field] for field in columns))

        form = ttk.LabelFrame(
            self.page_area,
            text="Add a violation record",
            padding=16,
        )
        form.grid(row=1, column=0, sticky="ew")
        form.columnconfigure(0, weight=1)
        form.columnconfigure(1, weight=1)
        variables = {
            "student_id": tk.StringVar(self),
            "student_name": tk.StringVar(self),
            "violation_description": tk.StringVar(self),
            "date": tk.StringVar(self, value=date.today().isoformat()),
            "notes": tk.StringVar(self),
        }
        fields = (
            ("Student ID *", "student_id", 0, 0),
            ("Student name *", "student_name", 0, 1),
            ("Violation description *", "violation_description", 1, 0),
            ("Date * (YYYY-MM-DD)", "date", 1, 1),
            ("Notes (optional)", "notes", 2, 0),
        )
        for label, field, row, column in fields:
            field_frame = ttk.Frame(form, style="Card.TFrame")
            field_frame.grid(
                row=row,
                column=column,
                columnspan=2 if field == "notes" else 1,
                sticky="ew",
                padx=(0, 12) if column == 0 else (0, 0),
                pady=(0, 10),
            )
            ttk.Label(field_frame, text=label, style="CardBody.TLabel").pack(
                anchor="w", pady=(0, 4)
            )
            ttk.Entry(field_frame, textvariable=variables[field]).pack(fill="x")

        def save_record() -> None:
            record = {field: variable.get() for field, variable in variables.items()}
            try:
                database.append_record(self.database_path, record)
            except (OSError, ValueError) as error:
                messagebox.showerror("Could not save record", str(error), parent=self)
                return

            table.insert(
                "",
                "end",
                values=tuple(record[field].strip() for field in columns),
            )
            record_count.set(f"{len(table.get_children())} records")
            for field, variable in variables.items():
                if field != "date":
                    variable.set("")
            variables["date"].set(date.today().isoformat())

        ttk.Button(
            form,
            text="Save record",
            style="Primary.TButton",
            command=save_record,
        ).grid(row=3, column=1, sticky="e", pady=(0, 10))

    def show_students(self) -> None:
        self._show_placeholder(
            "students",
            "Student Management",
            "Student profiles and a separate student directory are not implemented yet. "
            "Student ID and name are currently captured with each violation entry.",
        )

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
            "Local database information",
        )
        if self.page_area is None:
            return
        self.page_area.columnconfigure(0, weight=1)
        card = ttk.Frame(self.page_area, style="Card.TFrame", padding=24)
        card.grid(row=0, column=0, sticky="new")
        ttk.Label(card, text="Your local database", style="CardTitle.TLabel").pack(
            anchor="w"
        )
        ttk.Label(
            card,
            text="The app stores records in a CSV file on this device.",
            style="CardBody.TLabel",
            wraplength=700,
        ).pack(anchor="w", pady=(8, 16))
        ttk.Label(card, text="File location", style="CardTitle.TLabel").pack(
            anchor="w", pady=(0, 4)
        )
        ttk.Label(
            card,
            text=str(self.database_path),
            style="CardBody.TLabel",
            wraplength=700,
            justify="left",
        ).pack(anchor="w")
        ttk.Label(
            card,
            text=(
                "Import is available during initial setup when no local file exists. "
                "Other data-management actions are not implemented yet."
            ),
            style="Muted.TLabel",
            wraplength=700,
            justify="left",
        ).pack(anchor="w", pady=(16, 0))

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
