import os
import sys
from datetime import date, datetime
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
        "courses",
        "Course Management",
        "Manage courses and each course's school-year calendar.",
    ),
    (
        "punishments",
        "Punishment Tracking",
        "Manually track implementation status for recorded courses of action.",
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


def resource_path(relative_path: str) -> Path:
    bundle_root = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return bundle_root / relative_path


class ViolationApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("DYCI | Student Violation Database")
        self.geometry("1180x760")
        self.minsize(980, 640)
        self.configure(background=COLORS["background"])
        available_fonts = {
            str(family).casefold() for family in self.tk.call("font", "families")
        }
        self.brand_serif = next(
            (
                family
                for family in ("Georgia", "Palatino Linotype", "Times New Roman")
                if family.casefold() in available_fonts
            ),
            "Times New Roman",
        )
        self.brand_seal = tk.PhotoImage(file=str(resource_path("assets/dyci_seal.png")))
        self.iconphoto(True, self.brand_seal)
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
            font=(self.brand_serif, 11, "bold"),
        )
        style.configure(
            "BrandCampus.TLabel",
            background=COLORS["navy"],
            foreground=COLORS["gold"],
            font=("Segoe UI", 8, "bold"),
        )
        style.configure(
            "BrandProduct.TLabel",
            background=COLORS["navy"],
            foreground="#DCE6F0",
            font=("Segoe UI", 8, "bold"),
        )
        style.configure(
            "BrandLogo.TLabel",
            background=COLORS["navy"],
        )
        style.configure(
            "SetupBrand.TLabel",
            background=COLORS["navy"],
            foreground=COLORS["white"],
            font=(self.brand_serif, 17, "bold"),
        )
        style.configure(
            "SetupCampus.TLabel",
            background=COLORS["navy"],
            foreground=COLORS["gold"],
            font=("Segoe UI", 9, "bold"),
        )
        style.configure(
            "SetupBrandLogo.TLabel",
            background=COLORS["navy"],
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
        brand = ttk.Frame(card, style="Hero.TFrame", padding=(16, 12))
        brand.pack(fill="x", pady=(0, 20))
        brand.columnconfigure(1, weight=1)
        ttk.Label(
            brand,
            image=self.brand_seal,
            style="SetupBrandLogo.TLabel",
        ).grid(row=0, column=0, rowspan=2, padx=(0, 14), sticky="ns")
        ttk.Label(
            brand,
            text="Dr. Yanga’s\nColleges Inc.",
            style="SetupBrand.TLabel",
            justify="left",
        ).grid(row=0, column=1, sticky="sw")
        ttk.Label(
            brand,
            text="E L I D A   C A M P U S",
            style="SetupCampus.TLabel",
        ).grid(row=1, column=1, sticky="nw", pady=(3, 0))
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
            preview = database.preview_legacy_import(Path(source))
        except (database.ImportValidationError, OSError) as error:
            messagebox.showerror("Could not preview database", str(error), parent=self)
            return
        if not self._confirm_import_preview("First-run database import", preview):
            return

        try:
            count = database.import_database(
                Path(source),
                self.database_path,
                expected_fingerprint=str(preview["source_fingerprint"]),
            )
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

    def _confirm_import_preview(
        self, title: str, preview: dict[str, object]
    ) -> bool:
        dialog = tk.Toplevel(self)
        dialog.title(title)
        dialog.transient(self)
        dialog.grab_set()
        dialog.configure(background=COLORS["background"])
        dialog.geometry("980x600")
        body = ttk.Frame(dialog, style="App.TFrame", padding=18)
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(3, weight=1)
        ttk.Label(body, text="Review import before saving", style="PageTitle.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        ttk.Label(
            body,
            text=f"{preview['row_count']} data row(s). Nothing has been imported yet.",
            style="Muted.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(4, 8))
        errors = [str(item) for item in preview["errors"]]
        warnings = [str(item) for item in preview["warnings"]]
        details = []
        if errors:
            details.append("Cannot import:\n- " + "\n- ".join(errors))
        if warnings:
            details.append("Review notes:\n- " + "\n- ".join(warnings))
        details.append(
            "Legacy history rows are matched by official student number only. Current-format "
            "internal keys are accepted only as explicit links; RFID/card IDs are never used "
            "to match imported records."
        )
        ttk.Label(
            body,
            text="\n\n".join(details),
            style="CardMuted.TLabel",
            wraplength=920,
            justify="left",
        ).grid(row=2, column=0, sticky="w", pady=(0, 10))

        fields = tuple(dict.fromkeys(str(field) for field in preview["display_fields"] if field))
        if not fields:
            fields = ("preview",)
        table = ttk.Treeview(body, columns=fields, show="headings", height=12)
        for field in fields:
            table.heading(field, text=field.replace("_", " ").title())
            table.column(field, width=max(110, min(220, 900 // len(fields))), minwidth=80)
        for index, row in enumerate(preview["sample_rows"]):
            table.insert(
                "",
                "end",
                values=tuple(str(row.get(field, "")) for field in fields),
            )
        table.grid(row=3, column=0, sticky="nsew")
        vertical = ttk.Scrollbar(body, orient="vertical", command=table.yview)
        vertical.grid(row=3, column=1, sticky="ns")
        horizontal = ttk.Scrollbar(body, orient="horizontal", command=table.xview)
        horizontal.grid(row=4, column=0, sticky="ew")
        table.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        ttk.Label(
            body,
            text=f"Showing up to 100 of {preview['row_count']} rows.",
            style="Muted.TLabel",
        ).grid(row=5, column=0, sticky="w", pady=(4, 0))

        confirmed = False

        def finish(accept: bool) -> None:
            nonlocal confirmed
            confirmed = accept
            dialog.destroy()

        buttons = ttk.Frame(body, style="App.TFrame")
        buttons.grid(row=6, column=0, sticky="e", pady=(12, 0))
        ttk.Button(
            buttons,
            text="Cancel",
            style="Secondary.TButton",
            command=lambda: finish(False),
        ).pack(side="right", padx=(8, 0))
        ttk.Button(
            buttons,
            text="Import rows",
            style="Primary.TButton",
            state="disabled" if errors else "normal",
            command=lambda: finish(True),
        ).pack(side="right")
        dialog.wait_window()
        return confirmed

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
        brand = ttk.Frame(sidebar, style="Sidebar.TFrame")
        brand.grid(row=0, column=0, sticky="ew", padx=4)
        brand.columnconfigure(1, weight=1)
        ttk.Label(
            brand,
            image=self.brand_seal,
            style="BrandLogo.TLabel",
        ).grid(row=0, column=0, rowspan=3, padx=(0, 10), sticky="ns")
        ttk.Label(
            brand,
            text="Dr. Yanga’s\nColleges Inc.",
            style="Brand.TLabel",
            justify="left",
            wraplength=126,
        ).grid(row=0, column=1, sticky="sw")
        ttk.Label(
            brand,
            text="E L I D A   C A M P U S",
            style="BrandCampus.TLabel",
        ).grid(row=1, column=1, sticky="w", pady=(2, 0))
        ttk.Label(
            brand,
            text="STUDENT RECORDS",
            style="BrandProduct.TLabel",
        ).grid(row=2, column=1, sticky="nw", pady=(3, 0))
        ttk.Frame(sidebar, style="GoldDivider.TFrame", height=3).grid(
            row=1, column=0, sticky="ew", padx=8, pady=(14, 18)
        )

        navigation = (
            ("home", "Home"),
            *((route, label) for route, label, _ in MODULES),
        )
        spacer_row = len(navigation) + 2
        sidebar.rowconfigure(spacer_row, weight=1)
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
        ).grid(row=spacer_row + 1, column=0, sticky="sw", padx=8, pady=(20, 0))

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
            "courses": self.show_courses,
            "punishments": self.show_punishment_tracking,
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

    def _show_violations(self, student_key: str | None = None) -> None:
        self._prepare_page(
            "violations",
            "Violation Management",
            "Manually record and review student-linked incident entries.",
        )
        if self.page_area is None:
            return
        try:
            records = database.list_violations(self.database_root, student_key)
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
            f'{student["student_id"]} | {student["full_name"]}': student["student_key"]
            for student in students
        }
        selected_label = tk.StringVar(
            self,
            value=next(
                (
                    label
                    for label, identifier in students_by_label.items()
                    if identifier == student_key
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
                if messagebox.askyesno(
                    "Student not found",
                    "No student matches this value. Add a student profile first? "
                    "The scanned value will be prefilled as the optional card ID; "
                    "complete and save the profile before recording a violation.",
                    parent=self,
                ):
                    self._student_dialog(prefill_card_id=scanned)
                return
            selected_label.set(
                f'{match["student_id"]} | {match["full_name"]}'
                + (f' · card {match["rfid_id"]}' if match.get("rfid_id") else "")
            )
            students_by_label[selected_label.get()] = match["student_key"]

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
                selected_student_key=students_by_label.get(selected_label.get())
            ),
        ).grid(row=0, column=4)
        lookup.bind(
            "<Return>",
            find_violation_student,
        )

        if student_key:
            student = database.get_student_by_key(self.database_root, student_key)
            ttk.Label(
                self.page_area,
                text=f"Showing entries for {student['full_name'] if student else 'selected student'}",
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
            "student_name",
            "course",
            "section",
            "year_level",
            "violation_type",
            "violation_class",
            "school_year",
            "semester",
        )
        headings = (
            "Date",
            "Student snapshot",
            "Course",
            "Section",
            "Year",
            "Violation name",
            "Class selected",
            "School year",
            "Semester",
        )
        table = ttk.Treeview(table_card, columns=columns, show="headings", height=12)
        widths = (95, 160, 140, 80, 65, 230, 100, 100, 110)
        for column, heading, width in zip(columns, headings, widths):
            table.heading(column, text=heading)
            table.column(column, width=width, minwidth=80, stretch=True)
        for record in records:
            snapshot_name = ", ".join(
                value for value in (record["student_surname"], record["student_first_name"])
                if value
            ) or "Snapshot unavailable"
            table.insert(
                "",
                "end",
                iid=record["record_id"],
                values=(
                    record["date"],
                    snapshot_name,
                    record["course"],
                    record["section"],
                    record["year_level"],
                    record["violation_type"],
                    record["violation_class"],
                    record["school_year"],
                    record["semester"],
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
        student_key = students_by_label.get(selected_label.get())
        if student_key is None:
            messagebox.showinfo(
                "Choose a student",
                "Select a student from the list before opening their history.",
                parent=self,
            )
            return
        self.show_student_profile(student_key)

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
                if messagebox.askyesno(
                    "Student not found",
                    "No student matches this value. Add a student profile first? "
                    "The scanned value will be prefilled as the optional card ID. "
                    "Complete and save the profile before using violation entry.",
                    parent=self,
                ):
                    self._student_dialog(prefill_card_id=entered_id)
                return
            self.show_student_profile(match["student_key"])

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
                iid=student["student_key"],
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
            return database.get_student_by_key(self.database_root, selection[0])

        buttons = ttk.Frame(lookup, style="Card.TFrame")
        buttons.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(
            buttons,
            text="Open profile and history",
            style="Primary.TButton",
            command=lambda: (
                self.show_student_profile(student["student_key"])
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
                self._delete_student(student["student_key"])
                if (student := selected_student()) is not None
                else None
            ),
        ).pack(side="left")
        table.bind(
            "<Double-1>",
            lambda _event: (
                self.show_student_profile(student["student_key"])
                if (student := selected_student()) is not None
                else None
            ),
        )

    def _student_dialog(
        self,
        student: dict[str, str] | None = None,
        *,
        prefill_card_id: str = "",
    ) -> None:
        editing = student is not None
        dialog = tk.Toplevel(self)
        dialog.title("Edit student" if editing else "Add student")
        dialog.configure(background=COLORS["background"])
        dialog.transient(self)
        dialog.grab_set()
        dialog.geometry("700x760")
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
        if not editing and prefill_card_id:
            variables["rfid_id"].set(prefill_card_id)
        course_records = database.list_courses(root=self.database_root, include_archived=False)
        if editing and student.get("course_key"):
            archived_course = database.get_course(self.database_root, student["course_key"])
            if archived_course and archived_course not in course_records:
                course_records.append(archived_course)
        course_labels = {
            f'{course["course_name"]}{" (archived)" if course["archived"] == "1" else ""}':
            course["course_key"]
            for course in course_records
        }
        course_var = tk.StringVar(
            dialog,
            value=next(
                (label for label, key in course_labels.items()
                 if key == variables["course_key"].get()),
                "",
            ),
        )
        course_picker: ttk.Combobox | None = None

        def add_course_to_student() -> None:
            course_key = self._course_dialog()
            if not course_key:
                return
            added = database.get_course(self.database_root, course_key)
            if added and added not in course_records:
                course_records.append(added)
                course_labels[f'{added["course_name"]}'] = course_key
                if course_picker is not None:
                    course_picker.configure(values=tuple(course_labels))
            course_var.set(next(
                (label for label, key in course_labels.items() if key == course_key),
                "",
            ))

        labels = (
            ("Student ID *", "student_id"),
            ("Full name *", "full_name"),
            ("First name", "first_name"),
            ("Surname", "surname"),
            ("College", "college"),
            ("Program / course", "program"),
            ("Course", "course_key"),
            ("Section", "section"),
            ("Year level", "year_level"),
            ("RFID / card ID (optional)", "rfid_id"),
            ("Notes", "notes"),
        )
        for label, field in labels:
            ttk.Label(body, text=label, style="Muted.TLabel").pack(anchor="w", pady=(6, 3))
            if field == "course_key":
                course_picker = ttk.Combobox(
                    body,
                    textvariable=course_var,
                    values=tuple(course_labels),
                    state="readonly",
                )
                course_picker.pack(fill="x")
                ttk.Button(
                    body,
                    text="Add a missing course…",
                    style="Secondary.TButton",
                    command=add_course_to_student,
                ).pack(anchor="w", pady=(3, 0))
                continue
            entry = ttk.Entry(body, textvariable=variables[field])
            entry.pack(fill="x")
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
            record["course_key"] = course_labels.get(course_var.get(), "")
            try:
                if editing:
                    database.update_student(self.database_root, student["student_key"], record)
                else:
                    database.create_student(self.database_root, record)
            except (ValueError, OSError, database.DataIntegrityError) as error:
                messagebox.showerror("Could not save student", str(error), parent=dialog)
                return
            dialog.destroy()
            if editing:
                self.show_student_profile(student["student_key"])
            elif prefill_card_id:
                created = database.get_student(self.database_root, record["student_id"].strip())
                if created is not None:
                    self.show_student_profile(created["student_key"])
            else:
                self.show_students()

        ttk.Button(body, text="Save student", style="Primary.TButton", command=save).pack(
            anchor="e", pady=(20, 0)
        )

    def _delete_student(self, student_key: str) -> None:
        student = database.get_student_by_key(self.database_root, student_key)
        if student is None:
            messagebox.showerror("Student not found", "This student record no longer exists.", parent=self)
            return
        if not messagebox.askyesno(
            "Delete student",
            f"Delete {student['full_name']} (student number {student['student_id']})? "
            "Students with linked history cannot be deleted.",
            parent=self,
        ):
            return
        try:
            database.delete_student(self.database_root, student_key)
        except (database.DataIntegrityError, OSError) as error:
            messagebox.showerror("Could not delete student", str(error), parent=self)
            return
        self.show_students()

    def show_student_profile(self, student_key: str) -> None:
        student = database.get_student_by_key(self.database_root, student_key)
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
            ("First name", "first_name"),
            ("Surname", "surname"),
            ("College", "college"),
            ("Program / course", "program"),
            (
                "Course",
                database.get_course(self.database_root, student["course_key"])["course_name"]
                if student.get("course_key")
                and database.get_course(self.database_root, student["course_key"])
                else "",
            ),
            ("Section", "section"),
            ("Year level", "year_level"),
            ("Notes", "notes"),
        )
        for row, (label, field) in enumerate(details, start=1):
            ttk.Label(profile, text=label, style="CardMuted.TLabel").grid(
                row=row, column=0, sticky="nw", padx=(0, 16), pady=2
            )
            ttk.Label(
                profile,
                text=(
                    field if label == "Course"
                    else student.get(field, "")
                ) or "Not specified",
                style="CardBody.TLabel",
                wraplength=650,
            ).grid(row=row, column=1, sticky="nw", pady=2)
        ttk.Button(
            profile,
            text="Edit student",
            style="Secondary.TButton",
            command=lambda: self._student_dialog(student),
        ).grid(row=1, column=2, rowspan=2, padx=(16, 0), sticky="ne")

        violations = database.list_violations(self.database_root, student_key)
        events = database.list_clearance_history(self.database_root, student_key)
        reviews = database.list_clearance_reviews(self.database_root, student_key)
        counts = database.profile_counts(self.database_root, student_key)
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
        self._populate_violation_tree(history, violations, student_key)

        clearance = ttk.Frame(self.page_area, style="Card.TFrame", padding=14)
        clearance.grid(row=2, column=0, sticky="nsew")
        clearance.columnconfigure(0, weight=1)
        clearance.rowconfigure(1, weight=1)
        ttk.Label(
            clearance,
            text="Clearance and review history",
            style="CardTitle.TLabel",
        ).grid(row=0, column=0, sticky="w", pady=(0, 8))
        history_tabs = ttk.Notebook(clearance)
        history_tabs.grid(row=1, column=0, sticky="nsew")
        clearance_tab = ttk.Frame(history_tabs, style="Card.TFrame")
        review_tab = ttk.Frame(history_tabs, style="Card.TFrame")
        history_tabs.add(clearance_tab, text="Clearance / graduation")
        history_tabs.add(review_tab, text="Manual review log")
        self._populate_clearance_tree(clearance_tab, events)
        self._populate_clearance_review_tree(review_tab, reviews)
        event_buttons = ttk.Frame(clearance, style="Card.TFrame")
        event_buttons.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        ttk.Button(
            event_buttons,
            text="Add history entry",
            style="Secondary.TButton",
            command=lambda: self._clearance_dialog(student_key),
        ).pack(side="left")
        ttk.Button(
            event_buttons,
            text="Log review",
            style="Secondary.TButton",
            command=lambda: self._clearance_review_dialog(student_key),
        ).pack(side="left", padx=(8, 0))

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
            command=lambda: self._violation_dialog(selected_student_key=student_key),
        ).pack(side="right")

    def _populate_clearance_review_tree(
        self, parent: ttk.Frame, records: list[dict[str, str]]
    ) -> ttk.Treeview:
        columns = ("reviewed_at", "reviewer_name", "review_note")
        table = ttk.Treeview(parent, columns=columns, show="headings", height=4)
        for column, heading, width in (
            ("reviewed_at", "Review date / time", 190),
            ("reviewer_name", "Reviewer", 180),
            ("review_note", "Manual note / result", 520),
        ):
            table.heading(column, text=heading)
            table.column(column, width=width, minwidth=100, stretch=True)
        for record in records:
            table.insert(
                "",
                "end",
                values=tuple(record.get(field, "") for field in columns),
            )
        table.grid(row=0, column=0, sticky="nsew")
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)
        scroll = ttk.Scrollbar(parent, orient="vertical", command=table.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        table.configure(yscrollcommand=scroll.set)
        return table

    def _populate_violation_tree(
        self,
        parent: ttk.Frame,
        records: list[dict[str, str]],
        student_key: str | None = None,
    ) -> ttk.Treeview:
        columns = (
            "date",
            "course",
            "section",
            "year_level",
            "violation_type",
            "violation_class",
            "school_year",
            "semester",
            "additional_information",
        )
        table = ttk.Treeview(parent, columns=columns, show="headings", height=6)
        for column, heading, width in (
            ("date", "Date", 105),
            ("course", "Course", 150),
            ("section", "Section", 80),
            ("year_level", "Year", 70),
            ("violation_type", "Violation", 250),
            ("violation_class", "Class", 85),
            ("school_year", "School year", 110),
            ("semester", "Semester", 110),
            ("additional_information", "Additional information", 250),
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

    def _clearance_dialog(self, student_key: str) -> None:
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
                "student_key": student_key,
            }
            try:
                date.fromisoformat(record["event_date"])
                database.add_clearance_history(self.database_root, record)
            except (ValueError, OSError) as error:
                messagebox.showerror("Could not save history", str(error), parent=dialog)
                return
            dialog.destroy()
            self.show_student_profile(student_key)

        ttk.Button(body, text="Save history entry", style="Primary.TButton", command=save).pack(
            anchor="e", pady=(16, 0)
        )

    def _clearance_review_dialog(self, student_key: str) -> None:
        dialog = tk.Toplevel(self)
        dialog.title("Log manual clearance review")
        dialog.transient(self)
        dialog.grab_set()
        dialog.configure(background=COLORS["background"])
        dialog.geometry("580x440")
        body = ttk.Frame(dialog, style="App.TFrame", padding=24)
        body.pack(fill="both", expand=True)
        reviewer_var = tk.StringVar(dialog)
        reviewed_at_var = tk.StringVar(
            dialog,
            value=datetime.now().astimezone().isoformat(timespec="minutes"),
        )
        note_var = tk.StringVar(dialog)
        ttk.Label(body, text="Log a manual review", style="PageTitle.TLabel").pack(
            anchor="w", pady=(0, 12)
        )
        ttk.Label(body, text="Reviewer name / identity *", style="Muted.TLabel").pack(
            anchor="w", pady=(4, 2)
        )
        ttk.Entry(body, textvariable=reviewer_var).pack(fill="x")
        ttk.Label(body, text="Review date and time *", style="Muted.TLabel").pack(
            anchor="w", pady=(8, 2)
        )
        ttk.Entry(body, textvariable=reviewed_at_var).pack(fill="x")
        ttk.Label(
            body,
            text="Manual note / result (optional)",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(8, 2))
        ttk.Entry(body, textvariable=note_var).pack(fill="x")
        ttk.Label(
            body,
            text="This log records staff notes only; the app does not decide or grant clearance.",
            style="CardMuted.TLabel",
            wraplength=520,
        ).pack(anchor="w", pady=(10, 0))

        def save() -> None:
            try:
                database.add_clearance_review(
                    self.database_root,
                    {
                        "student_key": student_key,
                        "reviewer_name": reviewer_var.get(),
                        "reviewed_at": reviewed_at_var.get(),
                        "review_note": note_var.get(),
                    },
                )
            except (ValueError, OSError, database.DataIntegrityError) as error:
                messagebox.showerror("Could not save review", str(error), parent=dialog)
                return
            dialog.destroy()
            self.show_student_profile(student_key)

        ttk.Button(
            body,
            text="Save review log",
            style="Primary.TButton",
            command=save,
        ).pack(anchor="e", pady=(16, 0))

    def _violation_dialog(
        self,
        *,
        selected_student_key: str | None = None,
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
        courses = database.list_courses(self.database_root, include_archived=False)
        if existing and existing.get("course_key"):
            archived_course = database.get_course(self.database_root, existing["course_key"])
            if archived_course and archived_course not in courses:
                courses.append(archived_course)
        if not courses:
            if not messagebox.askyesno(
                "Course required",
                "Add a course before recording a violation? Course and semester are required "
                "for the incident snapshot.",
                parent=self,
            ):
                return
            if self._course_dialog() is None:
                return
            courses = database.list_courses(self.database_root, include_archived=False)
            if not courses:
                return
        dialog = tk.Toplevel(self)
        dialog.title("Edit violation entry" if existing else "Add violation entry")
        dialog.transient(self)
        dialog.grab_set()
        dialog.configure(background=COLORS["background"])
        dialog.geometry("800x760")
        container = ttk.Frame(dialog, style="App.TFrame")
        container.pack(fill="both", expand=True)
        canvas = tk.Canvas(
            container,
            background=COLORS["background"],
            highlightthickness=0,
        )
        scroll = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        body = ttk.Frame(canvas, style="App.TFrame", padding=24)
        canvas_window = canvas.create_window((0, 0), window=body, anchor="nw")
        canvas.configure(yscrollcommand=scroll.set)
        canvas.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        body.bind(
            "<Configure>",
            lambda _event: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        canvas.bind(
            "<Configure>",
            lambda event: canvas.itemconfigure(canvas_window, width=event.width),
        )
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
            f'{student["student_id"]} | {student["full_name"]}': student["student_key"]
            for student in students
        }
        initial_student = (existing or {}).get("student_key", selected_student_key or "")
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
            "violation_type": tk.StringVar(
                dialog,
                value=(existing or {}).get("violation_type", (existing or {}).get("violation_name", "")),
            ),
            "violation_class": tk.StringVar(
                dialog,
                value=(existing or {}).get("violation_class", (existing or {}).get("selected_class", "")),
            ),
            "date": tk.StringVar(
                dialog,
                value=(existing or {}).get("date", date.today().isoformat()),
            ),
            "additional_information": tk.StringVar(
                dialog,
                value=(existing or {}).get(
                    "additional_information", (existing or {}).get("description", "")
                ),
            ),
            "notes": tk.StringVar(dialog, value=(existing or {}).get("notes", "")),
            "course_of_action": tk.StringVar(
                dialog, value=(existing or {}).get("course_of_action", "")
            ),
            "student_surname": tk.StringVar(
                dialog,
                value=(existing or {}).get(
                    "student_surname",
                    next(
                        (student.get("surname", "") for student in students
                         if student["student_key"] == initial_student),
                        "",
                    ),
                ),
            ),
            "student_first_name": tk.StringVar(
                dialog,
                value=(existing or {}).get(
                    "student_first_name",
                    next(
                        (student.get("first_name", "") for student in students
                         if student["student_key"] == initial_student),
                        "",
                    ),
                ),
            ),
            "section": tk.StringVar(
                dialog,
                value=(existing or {}).get(
                    "section",
                    next(
                        (student.get("section", "") for student in students
                         if student["student_key"] == initial_student),
                        "",
                    ),
                ),
            ),
            "year_level": tk.StringVar(
                dialog,
                value=(existing or {}).get(
                    "year_level",
                    next(
                        (student.get("year_level", "") for student in students
                         if student["student_key"] == initial_student),
                        "",
                    ),
                ),
            ),
        }
        student_confirmation = tk.StringVar(dialog)
        ttk.Label(
            body,
            textvariable=student_confirmation,
            style="CardMuted.TLabel",
            wraplength=680,
        ).pack(anchor="w", pady=(0, 8))

        def confirm_selected_student(_event: object = None) -> None:
            student_key = student_labels.get(student_var.get())
            selected = next(
                (student for student in students if student["student_key"] == student_key),
                None,
            )
            if selected is None:
                student_confirmation.set("Select a student to confirm their profile.")
                return
            details = " · ".join(
                value for value in (
                    selected["college"],
                    selected["program"],
                    f'Year {selected["year_level"]}' if selected["year_level"] else "",
                ) if value
            )
            student_confirmation.set(
                f'Confirm profile: {selected["full_name"]} · Official student number '
                f'{selected["student_id"]}'
                + (f" · {details}" if details else "")
            )
            if not existing:
                values["student_surname"].set(selected.get("surname", ""))
                values["student_first_name"].set(selected.get("first_name", ""))
                values["section"].set(selected.get("section", ""))
                values["year_level"].set(selected.get("year_level", ""))
                if selected.get("course_key"):
                    course_var.set(course_label_for_key(selected["course_key"]))

        student_picker.bind("<<ComboboxSelected>>", confirm_selected_student)

        course_labels = {
            f'{course["course_name"]}{" (archived)" if course["archived"] == "1" else ""}':
            course["course_key"]
            for course in courses
        }

        def course_label_for_key(course_key: str) -> str:
            return next(
                (label for label, key in course_labels.items() if key == course_key),
                "",
            )

        initial_course_key = (existing or {}).get("course_key") or (
            "" if existing else next(
            (student.get("course_key", "") for student in students
             if student["student_key"] == initial_student),
            "",
            )
        )
        course_var = tk.StringVar(dialog, value=course_label_for_key(initial_course_key))
        confirm_selected_student()
        ttk.Label(body, text="Course *", style="Muted.TLabel").pack(anchor="w")
        course_picker = ttk.Combobox(
            body,
            textvariable=course_var,
            values=tuple(course_labels),
            state="readonly",
        )
        course_picker.pack(fill="x", pady=(3, 4))
        ttk.Button(
            body,
            text="Configure a school year for this course…",
            style="Secondary.TButton",
            command=configure_course_calendar,
        ).pack(anchor="w", pady=(0, 8))

        def add_course() -> None:
            course_key = self._course_dialog()
            if course_key:
                refresh_course_options(course_key)
                dialog.grab_set()

        def configure_course_calendar() -> None:
            course_key = course_labels.get(course_var.get(), "")
            if not course_key:
                messagebox.showinfo(
                    "Select a course",
                    "Choose a course before configuring its calendar.",
                    parent=dialog,
                )
                return
            self._calendar_year_dialog(course_key)
            dialog.grab_set()
            update_calendar_suggestion()

        ttk.Button(
            body,
            text="Add a missing course…",
            style="Secondary.TButton",
            command=add_course,
        ).pack(anchor="w", pady=(0, 8))

        def refresh_course_options(select_key: str = "") -> None:
            refreshed = database.list_courses(self.database_root, include_archived=False)
            if existing and existing.get("course_key"):
                archived = database.get_course(self.database_root, existing["course_key"])
                if archived and archived not in refreshed:
                    refreshed.append(archived)
            courses[:] = refreshed
            course_labels.clear()
            course_labels.update({
                f'{course["course_name"]}{" (archived)" if course["archived"] == "1" else ""}':
                course["course_key"]
                for course in courses
            })
            course_picker.configure(values=tuple(course_labels))
            if select_key:
                course_var.set(course_label_for_key(select_key))
                update_calendar_suggestion()

        calendar_labels: dict[str, dict[str, str]] = {}
        calendar_var = tk.StringVar(dialog)
        missing_calendar_var = tk.BooleanVar(dialog, value=(existing or {}).get("calendar_missing") == "1")
        calendar_hint = tk.StringVar(dialog)
        ttk.Label(body, text="School year / semester", style="Muted.TLabel").pack(anchor="w")
        calendar_picker = ttk.Combobox(
            body,
            textvariable=calendar_var,
            state="readonly",
        )
        calendar_picker.pack(fill="x", pady=(3, 3))
        ttk.Label(
            body,
            textvariable=calendar_hint,
            style="CardMuted.TLabel",
            wraplength=700,
        ).pack(anchor="w", pady=(0, 5))
        ttk.Checkbutton(
            body,
            text="No configured date range matches; save this incident with the calendar marked missing",
            variable=missing_calendar_var,
        ).pack(anchor="w", pady=(0, 8))

        def update_calendar_suggestion(*_args: object) -> None:
            course_key = course_labels.get(course_var.get(), "")
            if not course_key:
                calendar_var.set("")
                calendar_picker.configure(values=(), state="disabled")
                missing_calendar_var.set(False)
                calendar_hint.set("Select a course to check its configured calendar.")
                return
            periods = database.list_course_periods(self.database_root, course_key)
            calendar_labels.clear()
            for period in periods:
                label = (
                    f'{period["school_year"]} · {period["semester"]} '
                    f'({period["start_date"]} to {period["end_date"]})'
                )
                if label in calendar_labels:
                    label += f' · {period["period_key"][:8]}'
                calendar_labels[label] = period
            calendar_picker.configure(values=tuple(calendar_labels))
            incident_date = values["date"].get().strip()
            try:
                suggestion = database.find_calendar_period(
                    self.database_root,
                    course_key,
                    incident_date,
                )
            except ValueError:
                calendar_var.set("")
                calendar_picker.configure(values=(), state="disabled")
                missing_calendar_var.set(False)
                calendar_hint.set("Enter a valid incident date in YYYY-MM-DD format.")
                return
            except database.DataIntegrityError as error:
                calendar_var.set("")
                calendar_picker.configure(values=(), state="disabled")
                missing_calendar_var.set(False)
                calendar_hint.set(str(error))
                return
            if suggestion:
                calendar_picker.configure(values=tuple(calendar_labels), state="readonly")
                label = next(
                    (
                        label for label, period in calendar_labels.items()
                        if period["period_key"] == suggestion["period_key"]
                    ),
                    "",
                )
                calendar_var.set(label)
                missing_calendar_var.set(False)
                calendar_hint.set(
                    "Suggested from the selected course and incident date. "
                    "You may manually choose another configured period."
                )
            else:
                calendar_var.set("")
                calendar_picker.configure(values=(), state="disabled")
                missing_calendar_var.set(False)
                calendar_hint.set(
                    "No configured semester date range matches. Configure this course's calendar, "
                    "or explicitly mark the incident as missing a calendar."
                )

        def manual_calendar_choice(_event: object = None) -> None:
            if calendar_labels.get(calendar_var.get()):
                missing_calendar_var.set(False)
                calendar_hint.set("Calendar period selected manually; confirm the school year and semester.")

        calendar_picker.bind("<<ComboboxSelected>>", manual_calendar_choice)
        course_picker.bind("<<ComboboxSelected>>", update_calendar_suggestion)
        values["date"].trace_add("write", update_calendar_suggestion)
        update_calendar_suggestion()
        if existing and existing.get("calendar_period_key") and calendar_var.get():
            existing_label = next(
                (
                    label for label, period in calendar_labels.items()
                    if period["period_key"] == existing["calendar_period_key"]
                ),
                "",
            )
            if existing_label:
                calendar_var.set(existing_label)

        violation_names = tuple(str(item["name"]) for item in policy_catalog.VIOLATIONS)
        ttk.Label(body, text="Handbook violation type *", style="Muted.TLabel").pack(
            anchor="w"
        )
        violation_picker = ttk.Combobox(
            body,
            textvariable=values["violation_type"],
            values=violation_names,
            state="normal",
        )
        violation_picker.pack(fill="x", pady=(3, 2))
        policy_hint = tk.StringVar(dialog)
        ttk.Label(body, textvariable=policy_hint, style="CardMuted.TLabel").pack(
            anchor="w", pady=(0, 6)
        )
        ttk.Label(body, text="Staff-selected violation class *", style="Muted.TLabel").pack(anchor="w")
        class_picker = ttk.Combobox(
            body,
            textvariable=values["violation_class"],
            state="readonly",
        )
        class_picker.pack(fill="x", pady=(3, 8))
        class_choices: tuple[str, ...] = ()

        def set_class_choices(_event: object = None) -> None:
            nonlocal class_choices
            entry = policy_catalog.BY_NAME.get(values["violation_type"].get())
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
            if values["violation_class"].get() not in choices:
                values["violation_class"].set("")

        violation_picker.bind("<<ComboboxSelected>>", set_class_choices)
        violation_picker.bind("<FocusOut>", set_class_choices)
        set_class_choices()
        if existing and existing.get("violation_class"):
            class_picker.set(existing["violation_class"])

        for label, field in (
            ("Date * (YYYY-MM-DD)", "date"),
            ("Student first name at incident *", "student_first_name"),
            ("Student surname at incident *", "student_surname"),
            ("Section at incident", "section"),
            ("Year level at incident", "year_level"),
            ("Additional information / comments", "additional_information"),
            ("Staff notes", "notes"),
            ("Course of action / punishment", "course_of_action"),
        ):
            ttk.Label(body, text=label, style="Muted.TLabel").pack(anchor="w", pady=(5, 2))
            ttk.Entry(body, textvariable=values[field]).pack(fill="x")

        def save() -> None:
            record = {field: variable.get().strip() for field, variable in values.items()}
            record["student_key"] = student_labels.get(student_var.get(), "")
            record["course_key"] = course_labels.get(course_var.get(), "")
            selected_period = calendar_labels.get(calendar_var.get())
            record["calendar_period_key"] = (
                selected_period["period_key"] if selected_period else ""
            )
            record["course"] = (
                database.get_course(self.database_root, record["course_key"])["course_name"]
                if record["course_key"] else ""
            )
            if not selected_period:
                if not missing_calendar_var.get():
                    messagebox.showerror(
                        "Calendar not configured",
                        "Choose a configured course calendar period, or explicitly mark the calendar missing.",
                        parent=dialog,
                    )
                    return
                record["calendar_missing"] = "1"
                record["school_year"] = ""
                record["semester"] = ""
            entry = policy_catalog.BY_NAME.get(record["violation_type"])
            record["violation_code"] = str(entry["code"]) if entry else ""
            try:
                date.fromisoformat(record["date"])
                if not record["student_key"]:
                    raise ValueError("Select a student from the list.")
                if not record["course_key"]:
                    raise ValueError("Select a course.")
                if not record["student_first_name"] or not record["student_surname"]:
                    raise ValueError("Enter or confirm the student's first name and surname at the incident.")
                if not record["violation_type"]:
                    raise ValueError("Enter or select a violation type.")
                if record["violation_class"] not in class_choices:
                    raise ValueError("Select a violation class manually.")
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
            self._show_violations(student_key=record["student_key"])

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

    def show_courses(self) -> None:
        self._prepare_page(
            "courses",
            "Course Management",
            "Manage courses and configure a separate school-year calendar for each course.",
        )
        if self.page_area is None:
            return
        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(0, weight=1)
        card = ttk.Frame(self.page_area, style="Card.TFrame", padding=16)
        card.grid(row=0, column=0, sticky="nsew")
        card.columnconfigure(0, weight=1)
        card.rowconfigure(1, weight=1)
        ttk.Label(card, text="Courses", style="CardTitle.TLabel").grid(
            row=0, column=0, sticky="w", pady=(0, 10)
        )
        courses = database.list_courses(self.database_root)
        table = ttk.Treeview(
            card,
            columns=("course_name", "school_years", "status"),
            show="headings",
            height=12,
        )
        for column, heading, width in (
            ("course_name", "Course", 420),
            ("school_years", "Configured school years", 190),
            ("status", "Status", 120),
        ):
            table.heading(column, text=heading)
            table.column(column, width=width, minwidth=100, stretch=True)
        for course in courses:
            table.insert(
                "",
                "end",
                iid=course["course_key"],
                values=(
                    course["course_name"],
                    len(database.list_course_years(self.database_root, course["course_key"])),
                    "Archived" if course["archived"] == "1" else "Active",
                ),
            )
        table.grid(row=1, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(card, orient="vertical", command=table.yview)
        scroll.grid(row=1, column=1, sticky="ns")
        table.configure(yscrollcommand=scroll.set)

        def selected_course() -> dict[str, str] | None:
            selection = table.selection()
            if not selection:
                messagebox.showinfo("Select a course", "Choose a course row first.", parent=self)
                return None
            return database.get_course(self.database_root, selection[0])

        actions = ttk.Frame(card, style="Card.TFrame")
        actions.grid(row=2, column=0, sticky="ew", pady=(12, 0))
        ttk.Button(
            actions,
            text="Add course",
            style="Primary.TButton",
            command=lambda: self._course_dialog(),
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            actions,
            text="Edit selected",
            style="Secondary.TButton",
            command=lambda: (
                self._course_dialog(course)
                if (course := selected_course()) is not None
                else None
            ),
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            actions,
            text="Configure calendar",
            style="Secondary.TButton",
            command=lambda: (
                self.show_course_calendar(course["course_key"])
                if (course := selected_course()) is not None
                else None
            ),
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            actions,
            text="Archive / restore",
            style="Secondary.TButton",
            command=lambda: (
                self._toggle_course_archive(course)
                if (course := selected_course()) is not None
                else None
            ),
        ).pack(side="left")

    def _course_dialog(self, course: dict[str, str] | None = None) -> str | None:
        dialog = tk.Toplevel(self)
        dialog.title("Edit course" if course else "Add course")
        dialog.transient(self)
        dialog.grab_set()
        dialog.configure(background=COLORS["background"])
        dialog.geometry("520x250")
        body = ttk.Frame(dialog, style="App.TFrame", padding=24)
        body.pack(fill="both", expand=True)
        ttk.Label(
            body,
            text="Course details" if course else "Add a course",
            style="PageTitle.TLabel",
        ).pack(anchor="w", pady=(0, 12))
        name_var = tk.StringVar(dialog, value=(course or {}).get("course_name", ""))
        ttk.Label(body, text="Course name *", style="Muted.TLabel").pack(anchor="w")
        name_entry = ttk.Entry(body, textvariable=name_var)
        name_entry.pack(fill="x", pady=(3, 10))
        ttk.Label(
            body,
            text="Calendar setup is managed within this course. After creating a course, "
            "you can go directly to its school-year calendar.",
            style="Muted.TLabel",
            wraplength=460,
        ).pack(anchor="w")
        result: str | None = None

        def save() -> None:
            nonlocal result
            try:
                result = database.save_course(
                    self.database_root,
                    name_var.get(),
                    course_key=(course or {}).get("course_key", ""),
                )
            except (ValueError, OSError, database.DataIntegrityError) as error:
                messagebox.showerror("Could not save course", str(error), parent=dialog)
                return
            dialog.destroy()
            if course is None and messagebox.askyesno(
                "Configure course calendar",
                "Course saved. Configure its school year and semester date ranges now?",
                parent=self,
            ):
                self._calendar_year_dialog(result)

        ttk.Button(
            body,
            text="Save course",
            style="Primary.TButton",
            command=save,
        ).pack(anchor="e", pady=(14, 0))
        name_entry.focus_set()
        dialog.wait_window()
        return result

    def _toggle_course_archive(self, course: dict[str, str]) -> None:
        archived = course["archived"] != "1"
        action = "Archive" if archived else "Restore"
        if not messagebox.askyesno(
            f"{action} course",
            f"{action} {course['course_name']}? Historical records and calendar entries will be retained.",
            parent=self,
        ):
            return
        try:
            database.archive_course(self.database_root, course["course_key"], archived)
        except (ValueError, OSError, database.DataIntegrityError) as error:
            messagebox.showerror(f"Could not {action.lower()} course", str(error), parent=self)
            return
        self.show_courses()

    def show_course_calendar(self, course_key: str) -> None:
        course = database.get_course(self.database_root, course_key)
        if course is None:
            messagebox.showerror("Course not found", "This course no longer exists.", parent=self)
            self.show_courses()
            return
        self._prepare_page(
            "courses",
            f"{course['course_name']} calendar",
            "School years and semester ranges belong to this course only.",
        )
        if self.page_area is None:
            return
        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(0, weight=1)
        card = ttk.Frame(self.page_area, style="Card.TFrame", padding=16)
        card.grid(row=0, column=0, sticky="nsew")
        card.columnconfigure(0, weight=1)
        card.rowconfigure(1, weight=1)
        ttk.Label(card, text="School years", style="CardTitle.TLabel").grid(
            row=0, column=0, sticky="w", pady=(0, 10)
        )
        years = database.list_course_years(self.database_root, course_key)
        year_by_iid: dict[str, str] = {}
        table = ttk.Treeview(
            card,
            columns=("school_year", "semester_count", "date_ranges"),
            show="headings",
            height=12,
        )
        for column, heading, width in (
            ("school_year", "School year", 180),
            ("semester_count", "Semester count", 130),
            ("date_ranges", "Configured date ranges", 580),
        ):
            table.heading(column, text=heading)
            table.column(column, width=width, minwidth=90, stretch=True)
        for index, year in enumerate(years):
            year_name = str(year["school_year"])
            iid = f"year-{index}"
            year_by_iid[iid] = year_name
            ranges = "; ".join(
                f'{period["semester"]}: {period["start_date"]} to {period["end_date"]}'
                for period in year["periods"]
            )
            table.insert(
                "",
                "end",
                iid=iid,
                values=(year_name, year["semester_count"], ranges),
            )
        table.grid(row=1, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(card, orient="vertical", command=table.yview)
        scroll.grid(row=1, column=1, sticky="ns")
        table.configure(yscrollcommand=scroll.set)

        def edit_selected() -> None:
            selection = table.selection()
            if not selection:
                messagebox.showinfo("Select a school year", "Choose a school year row first.", parent=self)
                return
            self._calendar_year_dialog(course_key, year_by_iid[selection[0]])
            self.show_course_calendar(course_key)

        actions = ttk.Frame(card, style="Card.TFrame")
        actions.grid(row=2, column=0, sticky="ew", pady=(12, 0))
        ttk.Button(
            actions,
            text="Add school year",
            style="Primary.TButton",
            command=lambda: (
                self._calendar_year_dialog(course_key),
                self.show_course_calendar(course_key),
            ),
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            actions,
            text="Edit selected year",
            style="Secondary.TButton",
            command=edit_selected,
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            actions,
            text="Back to courses",
            style="Secondary.TButton",
            command=self.show_courses,
        ).pack(side="left")

    def _calendar_year_dialog(
        self,
        course_key: str,
        school_year: str | None = None,
    ) -> None:
        existing = (
            database.list_course_periods(self.database_root, course_key, school_year=school_year)
            if school_year else []
        )
        dialog = tk.Toplevel(self)
        dialog.title("Configure school-year semesters")
        dialog.transient(self)
        dialog.grab_set()
        dialog.configure(background=COLORS["background"])
        dialog.geometry("760x700")
        body = ttk.Frame(dialog, style="App.TFrame", padding=22)
        body.pack(fill="both", expand=True)
        course = database.get_course(self.database_root, course_key)
        ttk.Label(
            body,
            text=f"{course['course_name']} · school-year calendar",
            style="PageTitle.TLabel",
        ).pack(anchor="w", pady=(0, 8))
        ttk.Label(
            body,
            text="Enter the semester count and exact date ranges used by this course. "
            "The app will not assign semesters outside these ranges.",
            style="Muted.TLabel",
            wraplength=700,
        ).pack(anchor="w", pady=(0, 12))
        year_var = tk.StringVar(dialog, value=school_year or "")
        ttk.Label(body, text="School year *", style="Muted.TLabel").pack(anchor="w")
        ttk.Entry(body, textvariable=year_var).pack(fill="x", pady=(3, 8))
        count_var = tk.StringVar(dialog, value=str(len(existing)) if existing else "")
        count_row = ttk.Frame(body, style="App.TFrame")
        count_row.pack(fill="x", pady=(2, 8))
        ttk.Label(count_row, text="Semester count *", style="Muted.TLabel").pack(side="left")
        ttk.Entry(count_row, textvariable=count_var, width=8).pack(side="left", padx=(8, 8))
        period_area = ttk.Frame(body, style="Card.TFrame", padding=10)
        period_area.pack(fill="both", expand=True)
        period_rows: list[tuple[str, tk.StringVar, tk.StringVar, tk.StringVar]] = []

        def build_period_rows() -> None:
            prior = [
                (key, semester.get(), start.get(), end.get())
                for key, semester, start, end in period_rows
            ]
            for child in period_area.winfo_children():
                child.destroy()
            period_rows.clear()
            try:
                count = int(count_var.get())
            except ValueError:
                messagebox.showerror("Invalid semester count", "Enter a whole number greater than zero.", parent=dialog)
                return
            if count < 1:
                messagebox.showerror("Invalid semester count", "Enter a whole number greater than zero.", parent=dialog)
                return
            for column, heading in enumerate(("Semester label", "Start date", "End date")):
                ttk.Label(period_area, text=heading, style="CardMuted.TLabel").grid(
                    row=0, column=column, sticky="w", padx=4, pady=(0, 6)
                )
            for index in range(count):
                old_key = ""
                old_values = (f"Semester {index + 1}", "", "")
                if index < len(period_rows):
                    old_key, old_values = prior[index][0], prior[index][1:]
                elif index < len(existing):
                    old_key = existing[index]["period_key"]
                    old_values = (
                        existing[index]["semester"],
                        existing[index]["start_date"],
                        existing[index]["end_date"],
                    )
                variables = tuple(tk.StringVar(dialog, value=value) for value in old_values)
                period_rows.append((old_key, variables[0], variables[1], variables[2]))
                for column, variable in enumerate(variables):
                    ttk.Entry(period_area, textvariable=variable).grid(
                        row=index + 1, column=column, sticky="ew", padx=4, pady=4
                    )
            for column in range(3):
                period_area.columnconfigure(column, weight=1)

        ttk.Button(
            count_row,
            text="Set count",
            style="Secondary.TButton",
            command=build_period_rows,
        ).pack(side="left")
        if existing:
            build_period_rows()

        def save() -> None:
            periods = [
                {
                    "period_key": key,
                    "semester": semester.get().strip(),
                    "start_date": start.get().strip(),
                    "end_date": end.get().strip(),
                }
                for key, semester, start, end in period_rows
            ]
            try:
                database.save_course_year(
                    self.database_root,
                    course_key,
                    year_var.get(),
                    periods,
                )
            except (ValueError, OSError, database.DataIntegrityError) as error:
                messagebox.showerror("Could not save calendar", str(error), parent=dialog)
                return
            dialog.destroy()

        buttons = ttk.Frame(body, style="App.TFrame")
        buttons.pack(fill="x", pady=(12, 0))
        ttk.Button(
            buttons,
            text="Cancel",
            style="Secondary.TButton",
            command=dialog.destroy,
        ).pack(side="right", padx=(8, 0))
        ttk.Button(
            buttons,
            text="Save calendar",
            style="Primary.TButton",
            command=save,
        ).pack(side="right")
        dialog.wait_window()

    def show_punishment_tracking(self) -> None:
        self._prepare_page(
            "punishments",
            "Punishment Tracking",
            "Manually record implementation status; this is separate from case or investigation status.",
        )
        if self.page_area is None:
            return
        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(0, weight=1)
        card = ttk.Frame(self.page_area, style="Card.TFrame", padding=16)
        card.grid(row=0, column=0, sticky="nsew")
        card.columnconfigure(0, weight=1)
        card.rowconfigure(1, weight=1)
        ttk.Label(
            card,
            text="Unreported means expected to be finished, but completion has not been reported or confirmed, "
            "or the punishment may not have been carried out. Statuses and optional dates are staff-managed; "
            "dates never change status and no overdue flags or sanctions are inferred.",
            style="CardMuted.TLabel",
            wraplength=900,
            justify="left",
        ).grid(row=0, column=0, sticky="w", pady=(0, 10))
        records = database.list_violations(self.database_root)
        students = {
            student["student_key"]: student["full_name"]
            for student in database.list_students(self.database_root)
        }
        courses = {
            course["course_key"]: course["course_name"]
            for course in database.list_courses(self.database_root)
        }
        table = ttk.Treeview(
            card,
            columns=(
                "date",
                "student",
                "course",
                "violation",
                "action",
                "assigned_date",
                "expected_completion_date",
                "completion_reported_date",
                "status",
            ),
            show="headings",
            height=12,
        )
        for column, heading, width in (
            ("date", "Incident date", 110),
            ("student", "Student", 180),
            ("course", "Course", 180),
            ("violation", "Violation type", 240),
            ("action", "Course of action", 240),
            ("assigned_date", "Assigned date", 115),
            ("expected_completion_date", "Expected completion", 145),
            ("completion_reported_date", "Completion reported", 145),
            ("status", "Implementation status", 140),
        ):
            table.heading(column, text=heading)
            table.column(column, width=width, minwidth=90, stretch=True)
        by_id = {record["record_id"]: record for record in records}
        for record in records:
            table.insert(
                "",
                "end",
                iid=record["record_id"],
                values=(
                    record["date"],
                    f'{record["student_surname"]}, {record["student_first_name"]}'.strip(", ")
                    or students.get(record["student_key"], ""),
                    record["course"] or courses.get(record["course_key"], ""),
                    record["violation_type"],
                    record["course_of_action"],
                    record["punishment_assigned_date"],
                    record["punishment_expected_completion_date"],
                    record["punishment_completion_reported_date"],
                    record["punishment_status"] or "Not set",
                ),
            )
        table.grid(row=1, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(card, orient="vertical", command=table.yview)
        scroll.grid(row=1, column=1, sticky="ns")
        table.configure(yscrollcommand=scroll.set)
        horizontal = ttk.Scrollbar(card, orient="horizontal", command=table.xview)
        horizontal.grid(row=2, column=0, sticky="ew")
        table.configure(xscrollcommand=horizontal.set)
        controls = ttk.Frame(card, style="Card.TFrame")
        controls.grid(row=3, column=0, sticky="ew", pady=(12, 0))
        status_var = tk.StringVar(card)
        ttk.Label(controls, text="Set implementation status:", style="CardMuted.TLabel").pack(
            side="left", padx=(0, 8)
        )
        ttk.Combobox(
            controls,
            textvariable=status_var,
            values=("Not set", *database.PUNISHMENT_STATUSES),
            state="readonly",
            width=18,
        ).pack(side="left", padx=(0, 8))
        date_controls = ttk.Frame(card, style="Card.TFrame")
        date_controls.grid(row=4, column=0, sticky="ew", pady=(8, 0))
        date_variables = {
            "punishment_assigned_date": tk.StringVar(card),
            "punishment_expected_completion_date": tk.StringVar(card),
            "punishment_completion_reported_date": tk.StringVar(card),
        }
        for field, label in (
            ("punishment_assigned_date", "Assigned date"),
            ("punishment_expected_completion_date", "Expected completion"),
            ("punishment_completion_reported_date", "Completion reported"),
        ):
            date_field = ttk.Frame(date_controls, style="Card.TFrame")
            date_field.pack(side="left", padx=(0, 12))
            ttk.Label(date_field, text=label, style="CardMuted.TLabel").pack(anchor="w")
            ttk.Entry(
                date_field,
                textvariable=date_variables[field],
                width=16,
            ).pack(anchor="w")

        def select_record(_event: object = None) -> None:
            selection = table.selection()
            if selection:
                record = by_id[selection[0]]
                status_var.set(record["punishment_status"] or "Not set")
                for field, variable in date_variables.items():
                    variable.set(record[field])

        table.bind("<<TreeviewSelect>>", select_record)

        def save_status() -> None:
            selection = table.selection()
            if not selection:
                messagebox.showinfo("Select a violation", "Choose a violation row first.", parent=self)
                return
            record = by_id[selection[0]]
            status = "" if status_var.get() == "Not set" else status_var.get()
            try:
                database.update_violation(
                    self.database_root,
                    record["record_id"],
                    {
                        "punishment_status": status,
                        **{
                            field: variable.get().strip()
                            for field, variable in date_variables.items()
                        },
                    },
                )
            except (ValueError, OSError, database.DataIntegrityError) as error:
                messagebox.showerror("Could not update status", str(error), parent=self)
                return
            self.show_punishment_tracking()

        ttk.Button(
            controls,
            text="Save status and dates",
            style="Primary.TButton",
            command=save_status,
        ).pack(side="left")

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
            "Courses": "courses",
            "Course calendars": "calendar",
            "Violations": "violations",
            "Clearance history": "clearance",
            "Clearance reviews": "clearance_reviews",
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
                state=(
                    "disabled"
                    if collection_var.get() in (
                        "Edit history",
                        "Courses",
                        "Course calendars",
                        "Clearance reviews",
                    )
                    else "normal"
                )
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
        ttk.Button(
            card,
            text="Restore from backup…",
            style="Secondary.TButton",
            command=self._restore_backup,
        ).pack(anchor="w", pady=(0, 14))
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
            preview = database.preview_import_collection(
                self.database_root, collection, Path(source)
            )
        except (ValueError, OSError, database.ImportValidationError, database.DataIntegrityError) as error:
            messagebox.showerror("Import preview failed", str(error), parent=self)
            return
        if not self._confirm_import_preview("Data import preview", preview):
            return
        try:
            count = database.import_collection(
                self.database_root,
                collection,
                Path(source),
                expected_fingerprint=str(preview["source_fingerprint"]),
            )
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

    def _restore_backup(self) -> None:
        source = filedialog.askdirectory(
            parent=self,
            title="Choose a full data backup folder",
            mustexist=True,
        )
        if not source:
            return
        try:
            summary = database.preview_backup(Path(source))
        except (ValueError, OSError, database.ImportValidationError, database.DataIntegrityError) as error:
            messagebox.showerror("Backup preview failed", str(error), parent=self)
            return
        contents = "\n".join(
            f"{label.replace('_', ' ').title()}: {count}"
            for label, count in summary.items()
        )
        if not messagebox.askyesno(
            "Confirm backup restore",
            "This will replace the current local tables and attachments with the selected "
            "backup. A safety backup of the current data will be created first.\n\n"
            f"Preview:\n{contents}\n\nContinue with restore?",
            parent=self,
        ):
            return
        try:
            safety_backup = database.restore_backup(self.database_root, Path(source))
        except (ValueError, OSError, database.ImportValidationError, database.DataIntegrityError) as error:
            messagebox.showerror("Restore failed", str(error), parent=self)
            return
        messagebox.showinfo(
            "Restore complete",
            f"Backup restored. Previous data safety copy:\n{safety_backup}",
            parent=self,
        )
        self.show_home()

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
