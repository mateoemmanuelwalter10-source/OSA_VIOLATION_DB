import os
import sys
import time
from concurrent.futures import Future
from datetime import date, datetime
from multiprocessing import freeze_support
from pathlib import Path
from threading import Thread
from typing import Callable, TypeVar
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import database
from loading_animation import LoadingAnimation
import policy_catalog
import violation_reports


DATABASE_FILENAME = "student_violations.csv"
T = TypeVar("T")
StudentProfileData = tuple[
    dict[str, str] | None,
    dict[str, str] | None,
    list[dict[str, str]],
    list[dict[str, str]],
    list[dict[str, str]],
]
ALL_YEAR_LEVELS = "All years"
ALL_SEMESTERS = "All semesters"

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
        "reports",
        "Report Management",
        "Build and save or print violation history by year level, semester, or student.",
    ),
    (
        "data",
        "Data Management",
        "Back up local files, view edit history, and import or export data.",
    ),
)
ADMIN_MODULE = (
    "admin",
    "Admin Management",
    "Manage local accounts, recovery keys, and database access keys.",
)
REPORT_CATEGORIES = (
    (
        "year_level",
        "Year-Level Violation History",
        "Review violations recorded for a selected year level, with optional course, school-year, and section filters.",
    ),
    (
        "semester",
        "Semester Violation History",
        "Review violations from a selected school year and semester, with optional course, year-level, and section filters.",
    ),
    (
        "student",
        "Student Violation History",
        "Print one student's incident history, optionally narrowed by year level, school year, or semester.",
    ),
)
IDLE_TIMEOUT_MS = 10 * 60 * 1000
STANDBY_FRAME_MS = 100


def application_directory() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def resource_path(relative_path: str) -> Path:
    bundle_root = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return bundle_root / relative_path


def _filter_violation_records(
    records: list[dict[str, str]],
    students_by_key: dict[str, dict[str, str]],
    query: str,
) -> list[dict[str, str]]:
    query = query.strip().casefold()
    if not query:
        return records
    filtered_records = []
    for record in records:
        student = students_by_key.get(record["student_key"], {})
        search_values = (
            student.get("full_name", ""),
            student.get("student_id", ""),
            record["student_first_name"],
            record["student_surname"],
            f'{record["student_first_name"]} {record["student_surname"]}',
            f'{record["student_surname"]} {record["student_first_name"]}',
        )
        if any(query in value.casefold() for value in search_values):
            filtered_records.append(record)
    return filtered_records


def _violation_table_values(record: dict[str, str]) -> tuple[str, ...]:
    student_name = " ".join(
        value
        for value in (record["student_first_name"], record["student_surname"])
        if value
    ) or "Snapshot unavailable"
    return (
        record["date"],
        student_name,
        record["course"],
        record["year_level"],
        record["section"],
        record["violation_type"],
        record["violation_class"],
        record["school_year"],
        record["semester"],
    )


def _filter_students(
    students: list[dict[str, str]],
    query: str,
) -> list[dict[str, str]]:
    query = query.strip().casefold()
    if not query:
        return students
    return [
        student
        for student in students
        if query in student["full_name"].casefold()
        or query in student["student_id"].casefold()
    ]


def _filter_courses(
    courses: list[tuple[dict[str, str], int, int, int]],
    query: str,
) -> list[tuple[dict[str, str], int, int, int]]:
    query = query.strip().casefold()
    if not query:
        return courses
    return [
        row for row in courses
        if query in row[0]["course_name"].casefold()
    ]


def _course_option_counts(
    year_levels: list[str],
    periods: list[dict[str, str]],
) -> tuple[int, int, int]:
    semester_options = {
        period["semester"].strip().casefold()
        for period in periods
        if period["semester"].strip()
    }
    return (
        len(year_levels),
        len(semester_options - {"summer"}),
        int("summer" in semester_options),
    )


def _student_year_levels(
    student: dict[str, str],
    violations: list[dict[str, str]],
) -> list[str]:
    levels: list[str] = []
    for record in violations:
        level = record.get("year_level", "").strip()
        if level and level not in levels:
            levels.append(level)
    current_level = student.get("year_level", "").strip()
    if current_level and current_level not in levels:
        levels.append(current_level)
    return levels


def _student_semesters(
    violations: list[dict[str, str]],
    year_level: str,
) -> tuple[str, ...]:
    return tuple(
        sorted(
            {
                record["semester"].strip()
                for record in violations
                if record.get("year_level", "").strip() == year_level
                and record.get("semester", "").strip()
            },
            key=str.casefold,
        )
    )


def _violation_class_amounts(
    violations: list[dict[str, str]],
    year_level: str,
    semester: str,
) -> list[tuple[str, int]]:
    amounts: dict[str, int] = {}
    for record in violations:
        if year_level != ALL_YEAR_LEVELS and record.get("year_level", "") != year_level:
            continue
        if (
            year_level != ALL_YEAR_LEVELS
            and semester != ALL_SEMESTERS
            and record.get("semester", "") != semester
        ):
            continue
        violation_class = record.get("violation_class", "").strip() or "Unspecified"
        amounts[violation_class] = amounts.get(violation_class, 0) + 1
    return sorted(amounts.items(), key=lambda item: item[0].casefold())


def _same_class_repeat_count(
    violations: list[dict[str, str]],
    student_key: str,
    violation_class: str,
    year_level: str,
    semester: str,
) -> int:
    return sum(
        1
        for record in violations
        if record.get("student_key") == student_key
        and record.get("violation_class", "").casefold()
        == violation_class.casefold()
        and (not year_level or record.get("year_level", "") == year_level)
        and (not semester or record.get("semester", "") == semester)
    )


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
        self.current_user: dict[str, str] | None = None
        self._last_semester_by_user: dict[str, str] = {}
        self.pending_store_master_key: str | None = None
        self._idle_last_activity = 0.0
        self._idle_timer_id: str | None = None
        self._standby_window: tk.Toplevel | None = None
        self._standby_canvas: tk.Canvas | None = None
        self._standby_frame_id: str | None = None
        self._standby_logo_image: tk.PhotoImage | None = None
        self._standby_items: dict[str, int] = {}
        self._standby_state: dict[str, float] = {}
        self.setup_surface: ttk.Frame | None = None
        self.auth_surface: ttk.Frame | None = None
        self.shell: ttk.Frame | None = None
        self.main_area: ttk.Frame | None = None
        self.page_area: ttk.Frame | None = None
        self.page_header: ttk.Frame | None = None
        self.navigation_buttons: dict[str, ttk.Button] = {}
        self._loading_animation: LoadingAnimation | None = None
        self.bind_all("<KeyPress>", self._register_user_activity, add="+")
        self.bind_all("<ButtonPress>", self._register_user_activity, add="+")
        self.bind_all("<Motion>", self._register_user_activity, add="+")
        self.bind_all("<MouseWheel>", self._register_user_activity, add="+")
        self._configure_styles()
        self.protocol("WM_DELETE_WINDOW", self._close_application)

        if database.database_exists(self.database_root):
            self._enter_workspace()
        else:
            self.show_setup()

    def _run_with_loading(
        self,
        message: str,
        operation: Callable[[], T],
        on_success: Callable[[T], object],
        on_error: Callable[[Exception], object],
    ) -> None:
        animation = self._loading_animation
        if animation is None:
            animation = LoadingAnimation()
            self._loading_animation = animation
        window_size = 72
        x = self.winfo_rootx() + (self.winfo_width() - window_size) // 2
        y = self.winfo_rooty() + (self.winfo_height() - window_size) // 2
        animation.show(x, y, message)

        result: Future[T] = Future()

        def run_operation() -> None:
            try:
                result.set_result(operation())
            except Exception as error:
                result.set_exception(error)

        worker = Thread(target=run_operation, daemon=True)
        try:
            worker.start()
        except RuntimeError as error:
            animation.hide()
            on_error(error)
            return

        def check_result() -> None:
            if not result.done():
                self.after(50, check_result)
                return
            animation.hide()
            try:
                value = result.result()
            except Exception as error:
                on_error(error)
            else:
                on_success(value)

        self.after(50, check_result)

    def _close_application(self) -> None:
        self._stop_idle_monitor()
        if self._loading_animation is not None:
            self._loading_animation.close()
        self.destroy()

    def _start_idle_monitor(self) -> None:
        self._stop_idle_monitor()
        if self.current_user is None or self.shell is None:
            return
        self._idle_last_activity = time.monotonic()
        self._idle_timer_id = self.after(IDLE_TIMEOUT_MS, self._check_idle_timeout)

    def _stop_idle_monitor(self) -> None:
        if self._idle_timer_id is not None:
            self.after_cancel(self._idle_timer_id)
            self._idle_timer_id = None
        self._hide_standby()

    def _register_user_activity(self, _event: tk.Event | None = None) -> None:
        if self.current_user is None or self.shell is None:
            return
        self._idle_last_activity = time.monotonic()
        if self._standby_window is not None:
            self._hide_standby()
            self._idle_timer_id = self.after(
                IDLE_TIMEOUT_MS,
                self._check_idle_timeout,
            )

    def _check_idle_timeout(self) -> None:
        self._idle_timer_id = None
        if self.current_user is None or self.shell is None:
            return
        remaining_ms = IDLE_TIMEOUT_MS - int(
            (time.monotonic() - self._idle_last_activity) * 1000
        )
        if remaining_ms > 0:
            self._idle_timer_id = self.after(
                remaining_ms,
                self._check_idle_timeout,
            )
            return
        self._show_standby()

    def _show_standby(self) -> None:
        if self.current_user is None or self.shell is None:
            return
        if self.state() == "iconic":
            self._idle_last_activity = time.monotonic()
            self._idle_timer_id = self.after(
                IDLE_TIMEOUT_MS,
                self._check_idle_timeout,
            )
            return
        width = max(self.winfo_width(), 640)
        height = max(self.winfo_height(), 480)
        window = tk.Toplevel(self)
        window.overrideredirect(True)
        window.transient(self)
        window.attributes("-alpha", 0.85)
        window.geometry(
            f"{width}x{height}+{self.winfo_rootx()}+{self.winfo_rooty()}"
        )
        canvas = tk.Canvas(
            window,
            background="#10243B",
            highlightthickness=0,
        )
        canvas.pack(fill="both", expand=True)
        window.update_idletasks()
        canvas.focus_set()
        width = max(canvas.winfo_width(), 640)
        height = max(canvas.winfo_height(), 480)

        top = 72.0
        bottom = float(height - 58)
        center_y = (top + bottom) / 2
        left_paddle_x = float(width * 0.16)
        right_paddle_x = float(width * 0.84)
        paddle_height = 78.0
        canvas.create_rectangle(
            24,
            top - 22,
            width - 24,
            bottom + 22,
            outline="#C4D5E4",
            width=2,
        )
        canvas.create_line(
            width / 2,
            top - 22,
            width / 2,
            bottom + 22,
            fill="#AFC3D5",
            dash=(5, 6),
            width=2,
        )
        canvas.create_oval(
            width / 2 - 54,
            center_y - 54,
            width / 2 + 54,
            center_y + 54,
            outline="#AFC3D5",
            width=2,
        )
        canvas.create_rectangle(
            24,
            center_y - 58,
            46,
            center_y + 58,
            outline="#D9B34C",
            width=3,
        )
        canvas.create_rectangle(
            width - 46,
            center_y - 58,
            width - 24,
            center_y + 58,
            outline="#73BCE2",
            width=3,
        )
        canvas.create_text(
            width / 2,
            28,
            text="STANDBY  ·  AI AIR HOCKEY",
            fill="#FFFFFF",
            font=("Segoe UI", 13, "bold"),
        )
        canvas.create_text(
            width / 2,
            height - 23,
            text="Move the mouse or press any key to return",
            fill="#D5E0EA",
            font=("Segoe UI", 10),
        )
        items = {
            "left_score": canvas.create_text(
                width * 0.34,
                28,
                text="0",
                fill="#F0CF72",
                font=("Segoe UI", 16, "bold"),
            ),
            "right_score": canvas.create_text(
                width * 0.66,
                28,
                text="0",
                fill="#9DD8F3",
                font=("Segoe UI", 16, "bold"),
            ),
            "left_paddle": canvas.create_rectangle(
                left_paddle_x - 9,
                center_y - paddle_height / 2,
                left_paddle_x + 9,
                center_y + paddle_height / 2,
                fill="#D9B34C",
                outline="",
            ),
            "right_paddle": canvas.create_rectangle(
                right_paddle_x - 9,
                center_y - paddle_height / 2,
                right_paddle_x + 9,
                center_y + paddle_height / 2,
                fill="#73BCE2",
                outline="",
            ),
        }
        self._standby_logo_image = self.brand_seal.subsample(4, 4)
        puck = canvas.create_image(
            width / 2,
            center_y,
            image=self._standby_logo_image,
        )
        items["puck"] = puck
        self._standby_window = window
        self._standby_canvas = canvas
        self._standby_items = items
        self._standby_state = {
            "width": float(width),
            "top": top,
            "bottom": bottom,
            "center_y": center_y,
            "left_paddle_x": left_paddle_x,
            "right_paddle_x": right_paddle_x,
            "left_paddle_y": center_y,
            "right_paddle_y": center_y,
            "paddle_height": paddle_height,
            "puck_x": width / 2,
            "puck_y": center_y,
            "puck_vx": 210.0,
            "puck_vy": 135.0,
            "left_score": 0.0,
            "right_score": 0.0,
        }
        self._standby_animation_step()

    def _standby_animation_step(self) -> None:
        self._standby_frame_id = None
        canvas = self._standby_canvas
        if canvas is None or self._standby_window is None:
            return
        if self.state() == "iconic":
            self._hide_standby()
            self._idle_last_activity = time.monotonic()
            self._idle_timer_id = self.after(
                IDLE_TIMEOUT_MS,
                self._check_idle_timeout,
            )
            return
        state = self._standby_state
        items = self._standby_items
        step = STANDBY_FRAME_MS / 1000
        radius = 17.0
        paddle_half_height = state["paddle_height"] / 2
        paddle_width = 18.0
        puck_x = state["puck_x"] + state["puck_vx"] * step
        puck_y = state["puck_y"] + state["puck_vy"] * step
        puck_vx = state["puck_vx"]
        puck_vy = state["puck_vy"]
        top = state["top"]
        bottom = state["bottom"]
        if puck_y - radius < top:
            puck_y = top + radius
            puck_vy = abs(puck_vy)
        elif puck_y + radius > bottom:
            puck_y = bottom - radius
            puck_vy = -abs(puck_vy)

        def target_y(paddle_x: float, is_approaching: bool) -> float:
            if not is_approaching or abs(puck_vx) < 1:
                return state["center_y"] + (puck_y - state["center_y"]) * 0.2
            travel_time = max(0.0, (paddle_x - puck_x) / puck_vx)
            predicted_y = puck_y + puck_vy * travel_time
            while predicted_y < top + radius or predicted_y > bottom - radius:
                if predicted_y < top + radius:
                    predicted_y = 2 * (top + radius) - predicted_y
                if predicted_y > bottom - radius:
                    predicted_y = 2 * (bottom - radius) - predicted_y
            return predicted_y

        max_paddle_step = 270.0 * step
        left_target = target_y(
            state["left_paddle_x"],
            puck_vx < 0,
        )
        right_target = target_y(
            state["right_paddle_x"],
            puck_vx > 0,
        )
        left_y = state["left_paddle_y"] + max(
            -max_paddle_step,
            min(max_paddle_step, left_target - state["left_paddle_y"]),
        )
        right_y = state["right_paddle_y"] + max(
            -max_paddle_step,
            min(max_paddle_step, right_target - state["right_paddle_y"]),
        )
        left_y = max(top + paddle_half_height, min(bottom - paddle_half_height, left_y))
        right_y = max(top + paddle_half_height, min(bottom - paddle_half_height, right_y))

        def hit_paddle(paddle_x: float, paddle_y: float, direction: float) -> bool:
            return (
                direction * puck_vx > 0
                and abs(puck_x - paddle_x) <= paddle_width / 2 + radius
                and abs(puck_y - paddle_y) <= paddle_half_height + radius
            )

        if hit_paddle(state["left_paddle_x"], left_y, -1):
            puck_x = state["left_paddle_x"] + paddle_width / 2 + radius
            offset = (puck_y - left_y) / paddle_half_height
            puck_vx = min(390.0, abs(puck_vx) + 10)
            puck_vy = max(-340.0, min(340.0, offset * 240 + puck_vy * 0.2))
        elif hit_paddle(state["right_paddle_x"], right_y, 1):
            puck_x = state["right_paddle_x"] - paddle_width / 2 - radius
            offset = (puck_y - right_y) / paddle_half_height
            puck_vx = -min(390.0, abs(puck_vx) + 10)
            puck_vy = max(-340.0, min(340.0, offset * 240 + puck_vy * 0.2))

        if puck_x < -radius:
            state["right_score"] += 1
            puck_x = state["width"] / 2
            puck_y = state["center_y"]
            puck_vx = 210.0
            puck_vy = 135.0 if int(state["right_score"]) % 2 else -135.0
            canvas.itemconfigure(items["right_score"], text=str(int(state["right_score"])))
        elif puck_x > state["width"] + radius:
            state["left_score"] += 1
            puck_x = state["width"] / 2
            puck_y = state["center_y"]
            puck_vx = -210.0
            puck_vy = 135.0 if int(state["left_score"]) % 2 else -135.0
            canvas.itemconfigure(items["left_score"], text=str(int(state["left_score"])))

        state.update(
            {
                "puck_x": puck_x,
                "puck_y": puck_y,
                "puck_vx": puck_vx,
                "puck_vy": puck_vy,
                "left_paddle_y": left_y,
                "right_paddle_y": right_y,
            }
        )
        canvas.coords(
            items["left_paddle"],
            state["left_paddle_x"] - paddle_width / 2,
            left_y - paddle_half_height,
            state["left_paddle_x"] + paddle_width / 2,
            left_y + paddle_half_height,
        )
        canvas.coords(
            items["right_paddle"],
            state["right_paddle_x"] - paddle_width / 2,
            right_y - paddle_half_height,
            state["right_paddle_x"] + paddle_width / 2,
            right_y + paddle_half_height,
        )
        canvas.coords(items["puck"], puck_x, puck_y)
        self._standby_frame_id = self.after(
            STANDBY_FRAME_MS,
            self._standby_animation_step,
        )

    def _hide_standby(self) -> None:
        if self._standby_frame_id is not None:
            self.after_cancel(self._standby_frame_id)
            self._standby_frame_id = None
        if self._standby_window is not None:
            self._standby_window.destroy()
            self._standby_window = None
        self._standby_canvas = None
        self._standby_logo_image = None
        self._standby_items = {}
        self._standby_state = {}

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
        style.configure("Password.TEntry", padding=(4, 3, 34, 3))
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
        style.configure(
            "ViolationAdd.TButton",
            background=COLORS["gold"],
            foreground=COLORS["navy"],
            font=("Segoe UI", 11, "bold"),
            padding=(12, 6),
            borderwidth=0,
            focuscolor=COLORS["navy"],
        )
        style.configure(
            "ViolationSearch.TEntry",
            padding=(8, 5),
        )
        style.map(
            "ViolationAdd.TButton",
            background=[("active", COLORS["gold_hover"])],
            foreground=[("active", COLORS["navy"])],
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

        source_path = Path(source)
        self._run_with_loading(
            "Checking the import file...",
            lambda: database.preview_legacy_import(source_path),
            lambda preview: self._confirm_first_run_import(source_path, preview),
            lambda error: messagebox.showerror(
                "Could not preview database", str(error), parent=self
            ),
        )

    def _confirm_first_run_import(
        self, source: Path, preview: dict[str, object]
    ) -> None:
        if not self._confirm_import_preview("First-run database import", preview):
            return

        self._run_with_loading(
            "Importing database records...",
            lambda: database.import_database(
                source,
                self.database_path,
                expected_fingerprint=str(preview["source_fingerprint"]),
            ),
            self._first_run_import_complete,
            lambda error: messagebox.showerror(
                "Could not import database",
                f"{error}\n\nChoose another file or cancel setup.",
                parent=self,
            ),
        )

    def _first_run_import_complete(self, count: int) -> None:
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
        self._run_with_loading(
            "Preparing the local database...",
            self._prepare_local_workspace,
            self._workspace_ready,
            self._workspace_error,
        )

    def _prepare_local_workspace(self) -> tuple[bool, bool, str | None]:
        pending_master_key = None
        if database.store_encryption_enabled(self.database_root):
            if not database.load_local_store_key(self.database_root):
                return False, False, None
        else:
            database.initialize_store(self.database_root)
            pending_master_key = database.enable_store_encryption(
                self.database_root
            )
        database.initialize_store(self.database_root)
        return True, database.has_accounts(self.database_root), pending_master_key

    def _workspace_ready(self, result: tuple[bool, bool, str | None]) -> None:
        unlocked, has_accounts, pending_master_key = result
        if pending_master_key is not None:
            self.pending_store_master_key = pending_master_key
        if self.setup_surface is not None:
            self.setup_surface.destroy()
            self.setup_surface = None
        if not unlocked:
            self.show_store_master_key_unlock()
            return
        if self.pending_store_master_key is not None and not has_accounts:
            self._show_store_master_key_once(self.pending_store_master_key)
            self.pending_store_master_key = None
        if has_accounts:
            self.show_login()
        else:
            self.show_initial_admin_setup()

    def show_store_master_key_unlock(self, error_text: str = "") -> None:
        card = self._auth_card(
            "Register this installation",
            "Enter the database master key to unlock this encrypted database on this Windows installation.",
        )
        key_var = tk.StringVar(self)
        ttk.Label(card, text="Database master key", style="CardMuted.TLabel").pack(
            anchor="w"
        )
        entry = ttk.Entry(card, textvariable=key_var)
        entry.pack(fill="x", pady=(3, 8))
        status = tk.StringVar(self, value=error_text)
        ttk.Label(
            card,
            textvariable=status,
            style="CardMuted.TLabel",
            wraplength=540,
        ).pack(anchor="w", pady=(0, 8))

        def unlocked(_value: object) -> None:
            self._enter_workspace()

        def unlock() -> None:
            master_key = key_var.get().strip()
            self._run_with_loading(
                "Unlocking the database...",
                lambda: database.unlock_store_encryption(
                    self.database_root,
                    master_key,
                ),
                unlocked,
                lambda error: status.set(str(error)),
            )

        ttk.Button(
            card,
            text="Unlock database",
            style="Primary.TButton",
            command=unlock,
        ).pack(anchor="e", pady=(4, 0))
        entry.focus_set()
        entry.bind("<Return>", lambda _event: unlock())

    def _workspace_error(self, error: Exception) -> None:
        messagebox.showerror(
            "Could not open database",
            f"The local database could not be read:\n{error}",
            parent=self,
        )
        self.destroy()

    def _auth_card(self, title: str, description: str) -> ttk.Frame:
        if self.shell is not None:
            self.shell.destroy()
            self.shell = None
            self.main_area = None
            self.page_area = None
        if self.auth_surface is not None:
            self.auth_surface.destroy()
        self.auth_surface = ttk.Frame(self, style="App.TFrame", padding=32)
        self.auth_surface.pack(fill="both", expand=True)
        self.auth_surface.columnconfigure(0, weight=1)
        self.auth_surface.rowconfigure(0, weight=1)
        card = ttk.Frame(self.auth_surface, style="Card.TFrame", padding=30)
        card.grid(row=0, column=0)
        brand = ttk.Frame(card, style="Hero.TFrame", padding=(16, 12))
        brand.pack(fill="x", pady=(0, 20))
        brand.columnconfigure(1, weight=1)
        ttk.Label(brand, image=self.brand_seal, style="SetupBrandLogo.TLabel").grid(
            row=0, column=0, rowspan=2, padx=(0, 14), sticky="ns"
        )
        ttk.Label(
            brand,
            text="Dr. Yanga’s\nColleges Inc.",
            style="SetupBrand.TLabel",
            justify="left",
        ).grid(row=0, column=1, sticky="sw")
        ttk.Label(
            brand, text="E L I D A   C A M P U S", style="SetupCampus.TLabel"
        ).grid(row=1, column=1, sticky="nw", pady=(3, 0))
        ttk.Label(card, text=title, style="SetupTitle.TLabel").pack(
            anchor="w", pady=(0, 6)
        )
        ttk.Label(
            card,
            text=description,
            style="CardBody.TLabel",
            wraplength=560,
            justify="left",
        ).pack(anchor="w", pady=(0, 16))
        return card

    def _password_entry(
        self,
        parent: ttk.Frame,
        variable: tk.StringVar,
        *,
        pady: tuple[int, int] = (3, 9),
    ) -> ttk.Entry:
        field = ttk.Frame(parent, style="Card.TFrame")
        field.pack(fill="x", pady=pady)
        entry = ttk.Entry(
            field,
            textvariable=variable,
            show="•",
            style="Password.TEntry",
        )
        entry.pack(fill="x", expand=True)
        eye = tk.Canvas(
            field,
            width=30,
            height=24,
            background=COLORS["white"],
            highlightthickness=0,
            takefocus=True,
            cursor="hand2",
        )
        eye.place(relx=1.0, rely=0.5, anchor="e", x=-4)
        visible = False

        def redraw_eye() -> None:
            eye.delete("all")
            eye.create_oval(8, 7, 26, 19, outline=COLORS["muted"], width=1)
            eye.create_oval(14, 10, 20, 16, fill=COLORS["muted"], outline="")
            if visible:
                eye.create_line(8, 20, 26, 5, fill=COLORS["muted"], width=1)

        def toggle_visibility(_event: object = None) -> str:
            nonlocal visible
            visible = not visible
            entry.configure(show="" if visible else "•")
            redraw_eye()
            entry.focus_set()
            return "break"

        eye.bind("<Button-1>", toggle_visibility)
        eye.bind("<Return>", toggle_visibility)
        eye.bind("<space>", toggle_visibility)
        redraw_eye()
        return entry

    def show_initial_admin_setup(self) -> None:
        card = self._auth_card(
            "Create the first administrator",
            "Choose a private password for the first local administrator. A one-time recovery key "
            "will be shown after setup; store it somewhere separate from this computer.",
        )
        self._account_form(card, initial_admin=True)

    def show_login(self, error_text: str = "") -> None:
        card = self._auth_card(
            "Sign in",
            "Use your local OSA account to access this device’s student records.",
        )
        form = ttk.Frame(card, style="Card.TFrame")
        form.pack(fill="x")
        username_var = tk.StringVar(self)
        password_var = tk.StringVar(self)
        ttk.Label(form, text="Username", style="CardMuted.TLabel").pack(anchor="w")
        username_entry = ttk.Entry(form, textvariable=username_var)
        username_entry.pack(fill="x", pady=(3, 10))
        ttk.Label(form, text="Password", style="CardMuted.TLabel").pack(anchor="w")
        password_entry = self._password_entry(
            form,
            password_var,
            pady=(3, 8),
        )
        status = tk.StringVar(self, value=error_text)
        ttk.Label(
            form,
            textvariable=status,
            style="CardMuted.TLabel",
            wraplength=540,
        ).pack(anchor="w", pady=(2, 8))

        def finish_sign_in(user: dict[str, str] | None) -> None:
            if user is None:
                status.set("Username or password is incorrect.")
                password_var.set("")
                return
            self.current_user = user
            if user.get("must_change_password") == "1":
                self._require_password_change(user)
                return
            if (
                user.get("role") == "admin"
                and self.pending_store_master_key is not None
            ):
                self._show_store_master_key_once(self.pending_store_master_key)
                self.pending_store_master_key = None
            self._ensure_admin_recovery_key(user)
            if self.auth_surface is not None:
                self.auth_surface.destroy()
                self.auth_surface = None
            if self.shell is None:
                self._build_shell()
            self._start_idle_monitor()
            self.show_home()

        def sign_in(_event: object = None) -> None:
            username = username_var.get()
            password = password_var.get()
            self._run_with_loading(
                "Signing in...",
                lambda: database.authenticate(
                    self.database_root, username, password
                ),
                finish_sign_in,
                lambda error: status.set(str(error)),
            )

        ttk.Button(
            form, text="Sign in", style="Primary.TButton", command=sign_in
        ).pack(anchor="e", pady=(6, 8))
        ttk.Label(
            form,
            text=(
                "Forgot your password? Ask a local administrator to reset it. "
                "If the sole administrator is locked out, use the one-time recovery key. "
                "Passwords cannot be retrieved."
            ),
            style="CardMuted.TLabel",
            wraplength=540,
            justify="left",
        ).pack(anchor="w", pady=(8, 0))
        ttk.Button(
            form,
            text="Recover administrator access",
            style="Secondary.TButton",
            command=self._recover_admin_access_dialog,
        ).pack(anchor="w", pady=(10, 0))
        username_entry.focus_set()
        username_entry.bind("<Return>", lambda _event: password_entry.focus_set())
        password_entry.bind("<Return>", sign_in)

    def _account_form(
        self,
        parent: ttk.Frame,
        *,
        initial_admin: bool,
        actor_user_id: str | None = None,
        on_created: Callable[[], None] | None = None,
    ) -> None:
        variables = {
            key: tk.StringVar(parent)
            for key in ("full_name", "username", "password", "confirm_password")
        }
        for label, field in (
            ("Full Name", "full_name"),
            ("Username", "username"),
            ("Password", "password"),
            ("Confirm Password", "confirm_password"),
        ):
            ttk.Label(parent, text=label, style="CardMuted.TLabel").pack(anchor="w")
            if field == "full_name":
                name_row = ttk.Frame(parent, style="Card.TFrame")
                name_row.pack(fill="x", pady=(3, 9))
                full_name_entry = ttk.Entry(
                    name_row,
                    textvariable=variables["full_name"],
                )
                full_name_entry.pack(fill="x")
                placeholder = ttk.Label(
                    name_row,
                    text="First name, middle name (optional), surname",
                    style="CardMuted.TLabel",
                )
                placeholder.place(x=7, rely=0.5, anchor="w")
                name_has_focus = False

                def update_name_placeholder(*_args: object) -> None:
                    if variables["full_name"].get() or name_has_focus:
                        placeholder.place_forget()
                    else:
                        placeholder.place(x=7, rely=0.5, anchor="w")

                def on_name_focus_in(_event: object) -> None:
                    nonlocal name_has_focus
                    name_has_focus = True
                    update_name_placeholder()

                def on_name_focus_out(_event: object) -> None:
                    nonlocal name_has_focus
                    name_has_focus = False
                    update_name_placeholder()

                def focus_name_entry(_event: object) -> None:
                    nonlocal name_has_focus
                    name_has_focus = True
                    placeholder.place_forget()
                    full_name_entry.focus_set()
                    full_name_entry.icursor(tk.END)

                placeholder.bind("<Button-1>", focus_name_entry)
                full_name_entry.bind("<FocusIn>", on_name_focus_in)
                full_name_entry.bind("<FocusOut>", on_name_focus_out)
                variables["full_name"].trace_add(
                    "write", update_name_placeholder
                )
                parent.after_idle(update_name_placeholder)
                continue
            if field in ("password", "confirm_password"):
                self._password_entry(parent, variables[field])
            else:
                ttk.Entry(
                    parent,
                    textvariable=variables[field],
                ).pack(fill="x", pady=(3, 9))
        role_var = tk.StringVar(parent, value="staff")
        if not initial_admin:
            ttk.Label(parent, text="Account role", style="CardMuted.TLabel").pack(
                anchor="w"
            )
            ttk.Combobox(
                parent,
                textvariable=role_var,
                values=("staff", "admin"),
                state="readonly",
            ).pack(fill="x", pady=(3, 9))
        status = tk.StringVar(parent)
        ttk.Label(parent, textvariable=status, style="CardMuted.TLabel").pack(
            anchor="w", pady=(0, 8)
        )

        def save() -> None:
            password = variables["password"].get()
            if password != variables["confirm_password"].get():
                status.set("Passwords do not match.")
                return
            recovery_key = ""
            try:
                if initial_admin:
                    _, recovery_key = database.create_initial_admin(
                        self.database_root,
                        variables["full_name"].get(),
                        variables["username"].get(),
                        password,
                    )
                else:
                    database.create_account(
                        self.database_root,
                        variables["full_name"].get(),
                        variables["username"].get(),
                        password,
                        actor_user_id=actor_user_id,
                        role=role_var.get(),
                    )
            except (ValueError, OSError, database.DataIntegrityError) as error:
                status.set(str(error))
                return
            if initial_admin:
                self._show_recovery_key_once(recovery_key)
                self.show_login("Administrator account created. Sign in to continue.")
            else:
                parent.winfo_toplevel().destroy()
                if on_created is not None:
                    on_created()

        ttk.Button(
            parent,
            text="Create administrator" if initial_admin else "Create account",
            style="Primary.TButton",
            command=save,
        ).pack(anchor="e", pady=(8, 0))

    def _show_recovery_key_once(self, recovery_key: str) -> None:
        dialog = tk.Toplevel(self)
        dialog.title("Store administrator recovery key")
        dialog.transient(self)
        dialog.grab_set()
        dialog.configure(background=COLORS["background"])
        body = ttk.Frame(dialog, style="App.TFrame", padding=24)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Save this key separately", style="PageTitle.TLabel").pack(
            anchor="w", pady=(0, 8)
        )
        ttk.Label(
            body,
            text=(
                "It is shown only once and can reset the administrator password. "
                "Anyone with this key and local access can recover the account. "
                "Do not save it in this app folder."
            ),
            style="Muted.TLabel",
            wraplength=540,
            justify="left",
        ).pack(anchor="w", pady=(0, 12))
        key_entry = ttk.Entry(body)
        key_entry.insert(0, recovery_key)
        key_entry.configure(state="readonly")
        key_entry.pack(fill="x", pady=(0, 12))
        buttons = ttk.Frame(body, style="App.TFrame")
        buttons.pack(fill="x")

        def copy_key() -> None:
            dialog.clipboard_clear()
            dialog.clipboard_append(recovery_key)
            messagebox.showinfo(
                "Recovery key copied",
                "Store the copied key in an approved password manager or another secure location.",
                parent=dialog,
            )

        ttk.Button(
            buttons,
            text="Copy key",
            style="Secondary.TButton",
            command=copy_key,
        ).pack(side="left")
        ttk.Button(
            buttons,
            text="I have stored it",
            style="Primary.TButton",
            command=dialog.destroy,
        ).pack(side="right")

    def _show_store_master_key_once(self, master_key: str) -> None:
        dialog = tk.Toplevel(self)
        dialog.title("Store database master key")
        dialog.transient(self)
        dialog.grab_set()
        dialog.configure(background=COLORS["background"])
        body = ttk.Frame(dialog, style="App.TFrame", padding=24)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Store this database master key", style="PageTitle.TLabel").pack(
            anchor="w", pady=(0, 8)
        )
        ttk.Label(
            body,
            text=(
                "This key is needed to register another Windows installation or unlock "
                "a restored copy of this database. Store it separately from the database."
            ),
            style="Muted.TLabel",
            wraplength=540,
            justify="left",
        ).pack(anchor="w", pady=(0, 12))
        key_entry = ttk.Entry(body)
        key_entry.insert(0, master_key)
        key_entry.configure(state="readonly")
        key_entry.pack(fill="x", pady=(0, 12))
        buttons = ttk.Frame(body, style="App.TFrame")
        buttons.pack(fill="x")

        def copy_key() -> None:
            dialog.clipboard_clear()
            dialog.clipboard_append(master_key)
            messagebox.showinfo(
                "Master key copied",
                "Store the copied key in an approved password manager or another secure location.",
                parent=dialog,
            )

        ttk.Button(
            buttons,
            text="Copy key",
            style="Secondary.TButton",
            command=copy_key,
        ).pack(side="left")
        ttk.Button(
            buttons,
            text="I have stored it",
            style="Primary.TButton",
            command=dialog.destroy,
        ).pack(side="right")

    def _require_password_change(self, user: dict[str, str]) -> None:
        card = self._auth_card(
            "Set a new password",
            "Your administrator assigned a temporary password. Choose a new password before accessing any records.",
        )
        password_var = tk.StringVar(card)
        confirm_var = tk.StringVar(card)
        status = tk.StringVar(card)
        for label, variable in (
            ("New password (minimum 6 characters)", password_var),
            ("Confirm new password", confirm_var),
        ):
            ttk.Label(card, text=label, style="CardMuted.TLabel").pack(anchor="w")
            self._password_entry(card, variable, pady=(3, 10))
        ttk.Label(card, textvariable=status, style="CardMuted.TLabel").pack(anchor="w")

        def save() -> None:
            if password_var.get() != confirm_var.get():
                status.set("Passwords do not match.")
                return
            try:
                database.change_account_password(
                    self.database_root,
                    user["user_id"],
                    password_var.get(),
                    actor_user_id=user["user_id"],
                )
                updated_user = database.authenticate(
                    self.database_root, user["username"], password_var.get()
                )
            except (ValueError, OSError, database.DataIntegrityError) as error:
                status.set(str(error))
                return
            if updated_user is None:
                status.set("The new password could not be verified. Please try again.")
                return
            self.current_user = updated_user
            if (
                updated_user.get("role") == "admin"
                and self.pending_store_master_key is not None
            ):
                self._show_store_master_key_once(self.pending_store_master_key)
                self.pending_store_master_key = None
            self._ensure_admin_recovery_key(updated_user)
            if self.auth_surface is not None:
                self.auth_surface.destroy()
                self.auth_surface = None
            if self.shell is None:
                self._build_shell()
            self._start_idle_monitor()
            self.show_home()

        ttk.Button(
            card, text="Save new password", style="Primary.TButton", command=save
        ).pack(anchor="e", pady=(12, 0))

    def _ensure_admin_recovery_key(self, user: dict[str, str]) -> None:
        if (
            user.get("role") != "admin"
            or user.get("recovery_key_configured") == "1"
        ):
            return
        try:
            recovery_key = database.rotate_account_recovery_key(
                self.database_root,
                user["user_id"],
                actor_user_id=user["user_id"],
            )
        except (OSError, database.DataIntegrityError) as error:
            messagebox.showwarning(
                "Recovery key unavailable",
                "Your account is signed in, but a recovery key could not be saved. "
                "Use Admin Management to retry before signing out.\n\n"
                f"{error}",
                parent=self,
            )
            return
        user["recovery_key_configured"] = "1"
        self._show_recovery_key_once(recovery_key)

    def _recover_admin_access_dialog(self) -> None:
        dialog = tk.Toplevel(self)
        dialog.title("Recover administrator access")
        dialog.transient(self)
        dialog.grab_set()
        dialog.configure(background=COLORS["background"])
        body = ttk.Frame(dialog, style="App.TFrame", padding=24)
        body.pack(fill="both", expand=True)
        ttk.Label(
            body,
            text="Recover administrator access",
            style="PageTitle.TLabel",
        ).pack(anchor="w", pady=(0, 8))
        ttk.Label(
            body,
            text="This requires the one-time recovery key and resets only the matching administrator account.",
            style="Muted.TLabel",
            wraplength=520,
        ).pack(anchor="w", pady=(0, 12))
        values = {
            key: tk.StringVar(dialog)
            for key in ("username", "recovery_key", "password", "confirm")
        }
        for label, key in (
            ("Administrator username", "username"),
            ("One-time recovery key", "recovery_key"),
            ("New password (minimum 6 characters)", "password"),
            ("Confirm new password", "confirm"),
        ):
            ttk.Label(body, text=label, style="Muted.TLabel").pack(anchor="w")
            if key in ("password", "confirm"):
                self._password_entry(body, values[key], pady=(3, 8))
            else:
                ttk.Entry(
                    body,
                    textvariable=values[key],
                ).pack(fill="x", pady=(3, 8))
        status = tk.StringVar(dialog)
        ttk.Label(body, textvariable=status, style="Muted.TLabel").pack(anchor="w")

        def recover() -> None:
            if values["password"].get() != values["confirm"].get():
                status.set("Passwords do not match.")
                return
            try:
                replacement_key = database.recover_admin_access(
                    self.database_root,
                    values["username"].get(),
                    values["recovery_key"].get(),
                    values["password"].get(),
                )
            except (ValueError, OSError, database.DataIntegrityError) as error:
                status.set(str(error))
                return
            if replacement_key is None:
                status.set("The username or recovery key is incorrect.")
                return
            dialog.destroy()
            self._show_recovery_key_once(replacement_key)
            self.show_login(
                "Administrator password reset. Store the newly rotated recovery key, then sign in."
            )

        ttk.Button(
            body, text="Reset administrator password", style="Primary.TButton", command=recover
        ).pack(anchor="e", pady=(12, 0))

    def _sign_out(self) -> None:
        self._stop_idle_monitor()
        self.current_user = None
        if self.shell is not None:
            self.shell.destroy()
            self.shell = None
            self.main_area = None
            self.page_area = None
            self.page_header = None
        self.show_login()

    def show_admin_management(self) -> None:
        admin_user = self.current_user
        if admin_user is None or admin_user.get("role") != "admin":
            messagebox.showerror(
                "Administrator required",
                "Only a signed-in administrator may manage accounts.",
                parent=self,
            )
            return
        self._prepare_page(
            "admin",
            ADMIN_MODULE[1],
            "Manage local accounts, recovery keys, and database access keys.",
        )
        if self.page_area is None:
            return
        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(0, weight=1)
        body = ttk.Frame(self.page_area, style="Card.TFrame", padding=18)
        body.grid(row=0, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(1, weight=1)
        ttk.Label(body, text="Local accounts", style="CardTitle.TLabel").pack(
            anchor="w",
            pady=(0, 10),
        )
        table = ttk.Treeview(
            body,
            columns=("full_name", "username", "role", "active"),
            show="headings",
            height=12,
        )
        for field, heading, width in (
            ("full_name", "Full name", 230),
            ("username", "Username", 150),
            ("role", "Role", 100),
            ("active", "Active", 80),
        ):
            table.heading(field, text=heading)
            table.column(field, width=width, stretch=True)

        def refresh_accounts() -> None:
            for item in table.get_children():
                table.delete(item)
            try:
                accounts = database.list_accounts(self.database_root)
            except (OSError, ValueError, database.DataIntegrityError) as error:
                messagebox.showerror(
                    "Could not load accounts",
                    str(error),
                    parent=self,
                )
                return
            for account in accounts:
                table.insert(
                    "",
                    "end",
                    iid=account["user_id"],
                    values=tuple(
                        (
                            (
                                "Active"
                                if account["active"] == "1"
                                else "Inactive"
                            )
                            if field == "active"
                            else account[field]
                        )
                        for field in ("full_name", "username", "role", "active")
                    ),
                )

        refresh_accounts()
        table.pack(fill="both", expand=True)
        account_buttons = ttk.Frame(body, style="Card.TFrame")
        account_buttons.pack(fill="x", pady=(12, 0))

        def reset_password() -> None:
            selected = table.selection()
            if not selected:
                messagebox.showinfo("Select account", "Choose an account first.", parent=self)
                return
            self._account_password_reset(selected[0], parent=self)

        ttk.Button(
            account_buttons,
            text="Add account",
            style="Primary.TButton",
            command=lambda: self._account_signup_dialog(self, refresh_accounts),
        ).pack(side="left")
        ttk.Button(
            account_buttons,
            text="Reset selected password",
            style="Secondary.TButton",
            command=reset_password,
        ).pack(side="left", padx=(8, 0))
        role_var = tk.StringVar(self, value="staff")
        ttk.Combobox(
            account_buttons,
            textvariable=role_var,
            values=("staff", "admin"),
            state="readonly",
            width=10,
        ).pack(side="left", padx=(8, 4))
        table.bind(
            "<<TreeviewSelect>>",
            lambda _event: role_var.set(
                table.item(table.selection()[0], "values")[2]
                if table.selection()
                else "staff"
            ),
        )

        def change_selected_role() -> None:
            selected = table.selection()
            if not selected:
                messagebox.showinfo("Select account", "Choose an account first.", parent=self)
                return
            account_id = selected[0]
            role = role_var.get()
            if not messagebox.askyesno(
                "Confirm account role",
                f"Set the selected account's role to {role.title()}?",
                parent=self,
            ):
                return
            try:
                database.set_account_role(
                    self.database_root,
                    account_id,
                    role,
                    actor_user_id=admin_user["user_id"],
                )
            except (ValueError, OSError, database.DataIntegrityError) as error:
                messagebox.showerror("Could not change role", str(error), parent=self)
                return
            refresh_accounts()
            if account_id == admin_user["user_id"]:
                admin_user["role"] = role
                self._rebuild_workspace_shell()

        ttk.Button(
            account_buttons,
            text="Apply role",
            style="Secondary.TButton",
            command=change_selected_role,
        ).pack(side="left")

        security = ttk.Frame(body, style="Card.TFrame")
        security.pack(fill="x", pady=(18, 0))
        ttk.Separator(security, orient="horizontal").pack(fill="x", pady=(0, 12))
        recovery_state = (
            "configured"
            if admin_user.get("recovery_key_configured") == "1"
            else "not configured"
        )
        ttk.Label(
            security,
            text=f"Administrator recovery key: {recovery_state}",
            style="CardBody.TLabel",
        ).pack(anchor="w", pady=(0, 4))
        ttk.Label(
            security,
            text="The database master key is protected locally. Viewing it requires your current administrator password.",
            style="CardMuted.TLabel",
            wraplength=800,
        ).pack(anchor="w", pady=(0, 10))
        security_buttons = ttk.Frame(security, style="Card.TFrame")
        security_buttons.pack(fill="x")

        def rotate_my_recovery_key() -> None:
            try:
                key = database.rotate_account_recovery_key(
                    self.database_root,
                    admin_user["user_id"],
                    actor_user_id=admin_user["user_id"],
                )
            except (ValueError, OSError, database.DataIntegrityError) as error:
                messagebox.showerror(
                    "Could not rotate recovery key",
                    str(error),
                    parent=self,
                )
                return
            admin_user["recovery_key_configured"] = "1"
            self._show_recovery_key_once(key)

        ttk.Button(
            security_buttons,
            text="Rotate my recovery key",
            style="Secondary.TButton",
            command=rotate_my_recovery_key,
        ).pack(side="left")

        def show_database_master_key() -> None:
            confirmation = tk.Toplevel(self)
            confirmation.title("Confirm administrator password")
            confirmation.transient(self)
            confirmation.grab_set()
            confirmation.configure(background=COLORS["background"])
            confirm_body = ttk.Frame(
                confirmation,
                style="App.TFrame",
                padding=20,
            )
            confirm_body.pack(fill="both", expand=True)
            ttk.Label(
                confirm_body,
                text="Enter your current password to view the database master key:",
                style="Muted.TLabel",
                wraplength=420,
            ).pack(anchor="w", pady=(0, 8))
            password_var = tk.StringVar(confirmation)
            password_entry = self._password_entry(
                confirm_body,
                password_var,
                pady=(0, 8),
            )
            status = tk.StringVar(confirmation)
            ttk.Label(
                confirm_body,
                textvariable=status,
                style="Muted.TLabel",
                wraplength=420,
            ).pack(anchor="w", pady=(0, 8))

            def confirm_password() -> None:
                try:
                    authenticated = database.authenticate(
                        self.database_root,
                        admin_user["username"],
                        password_var.get(),
                    )
                    if authenticated is None or authenticated.get("role") != "admin":
                        status.set("The administrator password is incorrect.")
                        password_var.set("")
                        return
                    master_key = database.get_local_store_master_key(
                        self.database_root
                    )
                except (ValueError, OSError, database.DataIntegrityError) as error:
                    status.set(str(error))
                    return
                confirmation.destroy()
                self._show_store_master_key_once(master_key)

            confirm_buttons = ttk.Frame(confirm_body, style="App.TFrame")
            confirm_buttons.pack(fill="x")
            ttk.Button(
                confirm_buttons,
                text="Cancel",
                style="Secondary.TButton",
                command=confirmation.destroy,
            ).pack(side="right", padx=(8, 0))
            ttk.Button(
                confirm_buttons,
                text="Confirm",
                style="Primary.TButton",
                command=confirm_password,
            ).pack(side="right")
            password_entry.focus_set()
            password_entry.bind("<Return>", lambda _event: confirm_password())

        ttk.Button(
            security_buttons,
            text="Show database master key",
            style="Secondary.TButton",
            command=show_database_master_key,
        ).pack(side="left", padx=(8, 0))

    def _rebuild_workspace_shell(self) -> None:
        if self.shell is not None:
            self.shell.destroy()
        self.shell = None
        self.main_area = None
        self.page_area = None
        self.page_header = None
        self.navigation_buttons = {}
        self._build_shell()
        self.show_home()

    def _account_signup_dialog(
        self, parent: tk.Tk | tk.Toplevel, on_created: Callable[[], None]
    ) -> None:
        if self.current_user is None:
            return
        actor_user_id = self.current_user["user_id"]
        dialog = tk.Toplevel(parent)
        dialog.title("Create local account")
        dialog.transient(parent)
        dialog.grab_set()
        dialog.configure(background=COLORS["background"])
        body = ttk.Frame(dialog, style="App.TFrame", padding=24)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Create an account", style="PageTitle.TLabel").pack(
            anchor="w", pady=(0, 12)
        )
        self._account_form(
            body,
            initial_admin=False,
            actor_user_id=actor_user_id,
            on_created=on_created,
        )

    def _account_password_reset(
        self,
        user_id: str,
        *,
        parent: tk.Tk | tk.Toplevel,
    ) -> None:
        if self.current_user is None:
            return
        actor_user_id = self.current_user["user_id"]
        dialog = tk.Toplevel(parent)
        dialog.title("Reset local account password")
        dialog.transient(parent)
        dialog.grab_set()
        dialog.configure(background=COLORS["background"])
        body = ttk.Frame(dialog, style="App.TFrame", padding=24)
        body.pack(fill="both", expand=True)
        password_var = tk.StringVar(dialog)
        confirm_var = tk.StringVar(dialog)
        status = tk.StringVar(dialog)
        for label, variable in (
            ("Temporary password (minimum 6 characters)", password_var),
            ("Confirm temporary password", confirm_var),
        ):
            ttk.Label(body, text=label, style="Muted.TLabel").pack(anchor="w")
            self._password_entry(body, variable, pady=(3, 10))
        ttk.Label(body, textvariable=status, style="Muted.TLabel").pack(anchor="w")

        def save() -> None:
            if password_var.get() != confirm_var.get():
                status.set("Passwords do not match.")
                return
            try:
                database.reset_account_password(
                    self.database_root,
                    user_id,
                    password_var.get(),
                    actor_user_id=actor_user_id,
                )
            except (ValueError, OSError, database.DataIntegrityError) as error:
                status.set(str(error))
                return
            dialog.destroy()
            messagebox.showinfo(
                "Temporary password set",
                "The user must choose a new password at their next sign-in before records can be opened.",
                parent=parent,
            )

        ttk.Button(body, text="Set temporary password", style="Primary.TButton", command=save).pack(
            anchor="e", pady=(12, 0)
        )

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

        navigation = [("home", "Home")]
        navigation.extend((route, label) for route, label, _ in MODULES)
        if self.current_user and self.current_user.get("role") == "admin":
            navigation.append((ADMIN_MODULE[0], ADMIN_MODULE[1]))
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
            "reports": self.show_reports,
            "data": self.show_data_management,
            "admin": self.show_admin_management,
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
        identity = ttk.Frame(header, style="App.TFrame")
        identity.grid(row=0, column=1, rowspan=2, sticky="e", padx=(16, 0))
        ttk.Label(
            identity,
            text=(
                f'{self.current_user["full_name"]} · '
                f'{self.current_user["role"].title()}'
                if self.current_user
                else "Signed out"
            ),
            style="Muted.TLabel",
        ).pack(side="left", padx=(0, 10))
        ttk.Button(
            identity,
            text="Sign out",
            style="Secondary.TButton",
            command=self._sign_out,
        ).pack(side="left")

    def show_home(self) -> None:
        self._prepare_page("home", "Home", "Your student records workspace")
        if self.page_area is None:
            return
        self._run_with_loading(
            "Loading your dashboard...",
            lambda: database.dashboard_counts(self.database_root),
            self._show_home_counts,
            lambda error: messagebox.showerror(
                "Could not load dashboard", str(error), parent=self
            ),
        )

    def _show_home_counts(self, counts: dict[str, int]) -> None:
        if self.page_area is None:
            return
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
        home_modules = (
            (*MODULES, ADMIN_MODULE)
            if self.current_user and self.current_user.get("role") == "admin"
            else MODULES
        )
        for row in range((len(home_modules) + 1) // 2):
            modules.rowconfigure(row, weight=1)
        for index, (route, title, description) in enumerate(home_modules):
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

    def _show_violations(
        self,
        student_key: str | None = None,
        loaded_data: tuple[list[dict[str, str]], list[dict[str, str]]] | None = None,
    ) -> None:
        self._prepare_page(
            "violations",
            "Violation Management",
            "Manually record and review student-linked incident entries.",
        )
        if self.page_area is None:
            return
        if loaded_data is None:
            self._run_with_loading(
                "Loading violation records...",
                lambda: (
                    database.list_violations(self.database_root, student_key),
                    database.list_students(self.database_root),
                ),
                lambda data: self._show_violations(student_key, data),
                self._violation_load_error,
            )
            return
        records, students = loaded_data

        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(1, weight=1)

        tools = ttk.Frame(self.page_area, style="App.TFrame")
        tools.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        tools.columnconfigure(1, weight=1, uniform="violation_toolbar")
        tools.columnconfigure(2, weight=1, uniform="violation_toolbar")
        ttk.Label(
            tools,
            text="Search by student name or ID",
            style="Muted.TLabel",
        ).grid(
            row=0, column=0, sticky="w", padx=(0, 8)
        )
        students_by_key = {student["student_key"]: student for student in students}
        selected_student = students_by_key.get(student_key) if student_key else None
        if student_key and selected_student is None:
            selected_student = database.get_student_by_key(
                self.database_root,
                student_key,
            )
        student_search = tk.StringVar(
            self,
            value=selected_student["full_name"] if selected_student else "",
        )
        lookup = ttk.Entry(
            tools,
            textvariable=student_search,
            style="ViolationSearch.TEntry",
        )
        lookup.grid(row=0, column=1, sticky="ew", padx=(0, 8))

        def add_violation_entry() -> None:
            selected_key = student_key
            query = student_search.get().strip().casefold()
            if selected_key is None and query:
                matching_students = [
                    student
                    for student in students
                    if query in student["full_name"].casefold()
                    or query in student["student_id"].casefold()
                ]
                if len(matching_students) == 1:
                    selected_key = matching_students[0]["student_key"]
            self._violation_dialog(selected_student_key=selected_key)

        ttk.Button(
            tools,
            text="Add violation entry",
            style="ViolationAdd.TButton",
            command=add_violation_entry,
        ).grid(row=0, column=2, sticky="ew")

        if selected_student is not None:
            ttk.Label(
                tools,
                text=f"Showing entries for {selected_student['full_name']}",
                style="Muted.TLabel",
            ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(4, 0))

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
        entry_count = tk.StringVar(
            self,
            value=f"{len(records)} entries · counts are informational only",
        )
        ttk.Label(
            table_header,
            textvariable=entry_count,
            style="CardMuted.TLabel",
        ).grid(row=0, column=1, sticky="e")
        columns = (
            "date",
            "student_name",
            "course",
            "year_level",
            "section",
            "violation_type",
            "violation_class",
            "school_year",
            "semester",
        )
        headings = (
            "Date",
            "Student Name",
            "Course",
            "Year",
            "Section",
            "Violation Name",
            "Class Level",
            "School Year",
            "Semester",
        )
        table = ttk.Treeview(table_card, columns=columns, show="headings", height=12)
        widths = (95, 180, 140, 65, 80, 230, 100, 100, 110)
        for column, heading, width in zip(columns, headings, widths):
            table.heading(column, text=heading)
            table.column(column, width=width, minwidth=80, stretch=True)

        def update_violation_rows(*_args: object) -> None:
            for item in table.get_children():
                table.delete(item)
            filtered_records = _filter_violation_records(
                records,
                students_by_key,
                student_search.get(),
            )

            for record in filtered_records:
                table.insert(
                    "",
                    "end",
                    iid=record["record_id"],
                    values=_violation_table_values(record),
                )
            entry_count.set(
                f"{len(filtered_records)} entries · counts are informational only"
            )

        student_search.trace_add("write", update_violation_rows)
        update_violation_rows()

        table.bind("<Double-1>", lambda _event: self._edit_selected_violation(table))

        table.grid(row=1, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(table_card, orient="vertical", command=table.yview)
        scrollbar.grid(row=1, column=1, sticky="ns")
        table.configure(yscrollcommand=scrollbar.set)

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
            text="View selected details",
            style="Secondary.TButton",
            command=lambda: self._show_profile_violation_details(table),
        ).pack(side="left")
    def _violation_load_error(self, error: Exception) -> None:
        messagebox.showerror("Could not open records", str(error), parent=self)
        self.show_home()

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
        search_area.columnconfigure(1, weight=1, uniform="student_toolbar")
        search_area.columnconfigure(2, weight=1, uniform="student_toolbar")

        search_var = tk.StringVar(self, value=query)
        ttk.Label(
            search_area,
            text="Search by student name or ID",
            style="Muted.TLabel",
        ).grid(
            row=0, column=0, sticky="w", padx=(0, 8)
        )
        search = ttk.Entry(
            search_area,
            textvariable=search_var,
            style="ViolationSearch.TEntry",
        )
        search.grid(row=0, column=1, sticky="ew", padx=(0, 8))
        ttk.Button(
            search_area,
            text="Add student",
            style="ViolationAdd.TButton",
            command=lambda: self._student_dialog(),
        ).grid(row=0, column=2, sticky="ew")

        lookup = ttk.Frame(self.page_area, style="Card.TFrame", padding=12)
        lookup.grid(row=1, column=0, sticky="nsew")
        lookup.columnconfigure(0, weight=1)
        lookup.rowconfigure(2, weight=1)
        ttk.Label(lookup, text="Student records", style="CardTitle.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        ttk.Label(
            lookup,
            text="Search by name or student ID, then select a result to open the profile.",
            style="CardMuted.TLabel",
            wraplength=800,
        ).grid(row=1, column=0, sticky="w", pady=(2, 8))

        self._run_with_loading(
            "Loading student records...",
            lambda: database.list_students(self.database_root),
            lambda students: self._populate_student_table(
                lookup,
                students,
                search_var,
            ),
            lambda error: messagebox.showerror(
                "Could not load student records", str(error), parent=self
            ),
        )

    def _populate_student_table(
        self,
        lookup: ttk.Frame,
        students: list[dict[str, str]],
        search_var: tk.StringVar,
    ) -> None:
        columns = ("full_name", "college", "program", "section", "year_level", "contact_number")
        table = ttk.Treeview(lookup, columns=columns, show="headings", height=13)
        for column, heading, width in (
            ("full_name", "Student name", 230),
            ("college", "College", 180),
            ("program", "Course / program", 220),
            ("section", "Section", 100),
            ("year_level", "Year level", 100),
            ("contact_number", "Contact number", 150),
        ):
            table.heading(column, text=heading)
            table.column(column, width=width, minwidth=90, stretch=True)
        table.grid(row=2, column=0, sticky="nsew")
        reader_scroll = ttk.Scrollbar(lookup, orient="vertical", command=table.yview)
        reader_scroll.grid(row=2, column=1, sticky="ns")
        table.configure(yscrollcommand=reader_scroll.set)

        def update_student_rows(*_args: object) -> None:
            for item in table.get_children():
                table.delete(item)
            for student in _filter_students(students, search_var.get()):
                table.insert(
                    "",
                    "end",
                    iid=student["student_key"],
                    values=tuple(student[field] for field in columns),
                )

        search_var.trace_add("write", update_student_rows)
        update_student_rows()

        def selected_student() -> dict[str, str] | None:
            selection = table.selection()
            if not selection:
                messagebox.showinfo("Select a student", "Choose a student row first.", parent=self)
                return None
            return database.get_student_by_key(self.database_root, selection[0])

        buttons = ttk.Frame(lookup, style="Card.TFrame")
        buttons.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(
            buttons,
            text="Open student information",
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
        def open_student_row(event: tk.Event) -> None:
            row_id = table.identify_row(event.y)
            if row_id:
                self.show_student_profile(row_id)

        table.bind("<ButtonRelease-1>", open_student_row)
        table.bind(
            "<Return>",
            lambda _event: (
                self.show_student_profile(student["student_key"])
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
        year_level_picker: ttk.Combobox | None = None

        def update_student_year_levels(_event: object = None) -> None:
            if year_level_picker is None:
                return
            selected_key = course_labels.get(course_var.get(), "")
            selected_course = (
                database.get_course(self.database_root, selected_key)
                if selected_key
                else None
            )
            levels = database.get_course_year_levels(selected_course)
            year_level_picker.configure(
                values=tuple(levels),
                state=(
                    "readonly"
                    if levels and (not editing or variables["year_level"].get() in levels)
                    else "normal"
                ),
            )
            if not editing and variables["year_level"].get() not in levels:
                variables["year_level"].set("")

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
            update_student_year_levels()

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
            ("Contact number", "contact_number"),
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
                course_picker.bind("<<ComboboxSelected>>", update_student_year_levels)
                continue
            if field == "year_level":
                year_level_picker = ttk.Combobox(
                    body,
                    textvariable=variables[field],
                    state="normal",
                )
                year_level_picker.pack(fill="x")
                update_student_year_levels()
                continue
            entry = ttk.Entry(body, textvariable=variables[field])
            entry.pack(fill="x")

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

    def show_student_profile(
        self,
        student_key: str,
        *,
        loaded_data: StudentProfileData | None = None,
    ) -> None:
        if loaded_data is None:
            def load_profile() -> StudentProfileData:
                student = database.get_student_by_key(self.database_root, student_key)
                if student is None:
                    return None, None, [], [], []
                course = (
                    database.get_course(self.database_root, student["course_key"])
                    if student.get("course_key")
                    else None
                )
                violations = database.list_violations(self.database_root, student_key)
                events = database.list_clearance_history(self.database_root, student_key)
                reviews = database.list_clearance_reviews(self.database_root, student_key)
                return student, course, violations, events, reviews

            self._run_with_loading(
                "Loading student information...",
                load_profile,
                lambda data: self.show_student_profile(
                    student_key,
                    loaded_data=data,
                ),
                lambda error: messagebox.showerror(
                    "Could not load student profile", str(error), parent=self
                ),
            )
            return
        student, course, violations, events, reviews = loaded_data
        if student is None:
            messagebox.showerror(
                "Student not found",
                "This student record no longer exists.",
                parent=self,
            )
            self.show_students()
            return
        self._prepare_page(
            "students",
            "Student Information",
            "Student details and class-level counts on the left; complete violation history on the right.",
        )
        if self.page_area is None:
            return
        self.page_area.columnconfigure(0, weight=1, minsize=360)
        self.page_area.columnconfigure(1, weight=2)
        self.page_area.rowconfigure(0, weight=4)
        self.page_area.rowconfigure(1, weight=1)

        profile_container = ttk.Frame(self.page_area, style="Card.TFrame")
        profile_container.grid(
            row=0,
            column=0,
            sticky="nsew",
            padx=(0, 8),
            pady=(0, 8),
        )
        profile_container.columnconfigure(0, weight=1)
        profile_container.rowconfigure(0, weight=1)
        profile_canvas = tk.Canvas(
            profile_container,
            background=COLORS["white"],
            highlightthickness=0,
        )
        profile_scrollbar = ttk.Scrollbar(
            profile_container,
            orient="vertical",
            command=profile_canvas.yview,
        )
        profile = ttk.Frame(profile_canvas, style="Card.TFrame", padding=16)
        profile_window = profile_canvas.create_window(
            (0, 0),
            window=profile,
            anchor="nw",
        )
        profile_canvas.configure(yscrollcommand=profile_scrollbar.set)
        profile_canvas.grid(row=0, column=0, sticky="nsew")
        profile_scrollbar.grid(row=0, column=1, sticky="ns")
        profile.bind(
            "<Configure>",
            lambda _event: profile_canvas.configure(
                scrollregion=profile_canvas.bbox("all")
            ),
        )
        profile_canvas.bind(
            "<Configure>",
            lambda event: profile_canvas.itemconfigure(
                profile_window,
                width=event.width,
            ),
        )
        profile.columnconfigure(1, weight=1)
        profile.rowconfigure(12, weight=1)
        ttk.Label(profile, text=student["full_name"], style="CardTitle.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 8)
        )
        details = (
            ("Student ID", student.get("student_id", "")),
            ("College", student.get("college", "")),
            ("Program / course", student.get("program", "")),
            ("Course", course["course_name"] if course else ""),
            ("Section", student.get("section", "")),
            ("Year level", student.get("year_level", "")),
            ("Contact number", student.get("contact_number", "")),
            ("Notes", student.get("notes", "")),
        )
        for row, (label, value) in enumerate(details, start=1):
            ttk.Label(profile, text=label, style="CardMuted.TLabel").grid(
                row=row, column=0, sticky="nw", padx=(0, 12), pady=3
            )
            ttk.Label(
                profile,
                text=value or "Not specified",
                style="CardBody.TLabel",
                wraplength=190,
            ).grid(row=row, column=1, sticky="nw", pady=3)
        actions = ttk.Frame(profile, style="Card.TFrame")
        actions.grid(row=len(details) + 1, column=0, columnspan=2, sticky="ew", pady=(14, 0))
        ttk.Button(
            actions,
            text="Edit student",
            style="Secondary.TButton",
            command=lambda: self._student_dialog(student),
        ).pack(side="left", padx=(0, 8))
        summary_row = len(details) + 2
        ttk.Label(
            profile,
            text="Violation class amounts",
            style="CardTitle.TLabel",
        ).grid(
            row=summary_row,
            column=0,
            columnspan=2,
            sticky="w",
            pady=(14, 6),
        )
        filter_area = ttk.Frame(profile, style="Card.TFrame")
        filter_area.grid(
            row=summary_row + 1,
            column=0,
            columnspan=2,
            sticky="ew",
            pady=(0, 6),
        )
        filter_area.columnconfigure(1, weight=1)
        ttk.Label(filter_area, text="Year level", style="CardMuted.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 8), pady=3
        )
        year_levels = _student_year_levels(student, violations)
        year_options = (ALL_YEAR_LEVELS, *year_levels)
        latest_record_year = next(
            (
                record["year_level"].strip()
                for record in violations
                if record.get("year_level", "").strip()
            ),
            "",
        )
        default_year = latest_record_year or student.get("year_level", "").strip()
        year_var = tk.StringVar(
            self,
            value=default_year if default_year in year_options else ALL_YEAR_LEVELS,
        )
        year_picker = ttk.Combobox(
            filter_area,
            textvariable=year_var,
            values=year_options,
            state="readonly",
        )
        year_picker.grid(row=0, column=1, sticky="ew", pady=3)
        ttk.Label(filter_area, text="Semester", style="CardMuted.TLabel").grid(
            row=1, column=0, sticky="w", padx=(0, 8), pady=3
        )
        semester_var = tk.StringVar(self, value=ALL_SEMESTERS)
        semester_picker = ttk.Combobox(
            filter_area,
            textvariable=semester_var,
            values=(ALL_SEMESTERS,),
            state="disabled",
        )
        semester_picker.grid(row=1, column=1, sticky="ew", pady=3)
        summary_table = ttk.Treeview(
            profile,
            columns=("violation_class", "amount"),
            show="headings",
            height=4,
        )
        summary_table.heading("violation_class", text="Violation class")
        summary_table.heading("amount", text="Amount")
        summary_table.column("violation_class", width=190, minwidth=100, stretch=True)
        summary_table.column("amount", width=80, minwidth=60, stretch=False, anchor="center")
        summary_table_area = ttk.Frame(profile, style="Card.TFrame")
        summary_table_area.grid(
            row=summary_row + 2,
            column=0,
            columnspan=2,
            sticky="nsew",
        )
        summary_table_area.columnconfigure(0, weight=1)
        summary_table_area.rowconfigure(0, weight=1)
        summary_table.grid(row=0, column=0, sticky="nsew")
        summary_scrollbar = ttk.Scrollbar(
            summary_table_area,
            orient="vertical",
            command=summary_table.yview,
        )
        summary_scrollbar.grid(row=0, column=1, sticky="ns")
        summary_table.configure(yscrollcommand=summary_scrollbar.set)
        amount_summary = tk.StringVar(self)
        ttk.Label(
            profile,
            textvariable=amount_summary,
            style="CardMuted.TLabel",
        ).grid(
            row=summary_row + 3,
            column=0,
            columnspan=2,
            sticky="w",
            pady=(4, 0),
        )

        user_id = self.current_user.get("user_id", "") if self.current_user else ""

        def update_class_amounts(*_args: object) -> None:
            for item in summary_table.get_children():
                summary_table.delete(item)
            amounts = _violation_class_amounts(
                violations,
                year_var.get(),
                semester_var.get(),
            )
            for index, (violation_class, amount) in enumerate(amounts):
                summary_table.insert(
                    "",
                    "end",
                    iid=f"class-{index}",
                    values=(violation_class, amount),
                )
            amount_summary.set(
                f"{sum(amount for _, amount in amounts)} matching violations"
                if amounts
                else "No violations match these filters."
            )

        def update_semester_choices(_event: object = None) -> None:
            selected_year = year_var.get()
            if selected_year == ALL_YEAR_LEVELS:
                semester_picker.configure(
                    values=(ALL_SEMESTERS,),
                    state="disabled",
                )
                semester_var.set(ALL_SEMESTERS)
                update_class_amounts()
                return
            available_semesters = _student_semesters(violations, selected_year)
            semester_options = (ALL_SEMESTERS, *available_semesters)
            semester_picker.configure(values=semester_options, state="readonly")
            preferred_semester = self._last_semester_by_user.get(user_id, "")
            semester_var.set(
                preferred_semester
                if preferred_semester in semester_options
                else ALL_SEMESTERS
            )
            update_class_amounts()

        def remember_semester(_event: object = None) -> None:
            selected_semester = semester_var.get()
            if user_id:
                self._last_semester_by_user[user_id] = selected_semester
            update_class_amounts()

        year_picker.bind("<<ComboboxSelected>>", update_semester_choices)
        semester_picker.bind("<<ComboboxSelected>>", remember_semester)
        update_semester_choices()

        history = ttk.Frame(self.page_area, style="Card.TFrame", padding=12)
        history.grid(row=0, column=1, sticky="nsew", pady=(0, 10))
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
            text=f"{len(violations)} records · newest first",
            style="CardMuted.TLabel",
        ).grid(row=0, column=1, sticky="e")
        history_actions = ttk.Frame(history, style="Card.TFrame")
        history_actions.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        if violations:
            table = self._populate_profile_violation_tree(history, violations)
            ttk.Button(
                history_actions,
                text="View selected details",
                style="Secondary.TButton",
                command=lambda: self._show_profile_violation_details(table),
            ).pack(side="left")
        else:
            ttk.Label(
                history,
                text="Clean History",
                style="CardBody.TLabel",
            ).grid(row=1, column=0, sticky="nw", pady=16)
        ttk.Button(
            history_actions,
            text="Add violation",
            style="Primary.TButton",
            command=lambda: self._violation_dialog(selected_student_key=student_key),
        ).pack(side="right")

        clearance = ttk.Frame(self.page_area, style="Card.TFrame", padding=12)
        clearance.grid(row=1, column=0, columnspan=2, sticky="nsew")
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

    def _populate_profile_violation_tree(
        self, parent: ttk.Frame, records: list[dict[str, str]]
    ) -> ttk.Treeview:
        columns = ("year_level", "semester", "violation_code", "violation_class", "date")
        table = ttk.Treeview(parent, columns=columns, show="headings", height=12)
        for field, heading, width in (
            ("year_level", "Year Level", 90),
            ("semester", "Semester", 120),
            ("violation_code", "Offense Number", 125),
            ("violation_class", "Violation Class Level", 160),
            ("date", "Date", 110),
        ):
            table.heading(field, text=heading)
            table.column(field, width=width, minwidth=75, stretch=True)
        for record in records:
            table.insert(
                "",
                "end",
                iid=record["record_id"],
                values=tuple(record.get(field, "") for field in columns),
            )
        table.grid(row=1, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=table.yview)
        scrollbar.grid(row=1, column=1, sticky="ns")
        table.configure(yscrollcommand=scrollbar.set)
        def open_violation_row(event: tk.Event) -> None:
            record_id = table.identify_row(event.y)
            if record_id:
                self._show_profile_violation_record(record_id)

        table.bind("<ButtonRelease-1>", open_violation_row)
        table.bind("<Return>", lambda _event: self._show_profile_violation_details(table))
        return table

    def _show_profile_violation_details(self, table: ttk.Treeview) -> None:
        selection = table.selection()
        if not selection:
            messagebox.showinfo("Select a record", "Choose a violation row first.", parent=self)
            return
        self._show_profile_violation_record(selection[0])

    def _show_profile_violation_record(self, record_id: str) -> None:
        record = next(
            (
                item for item in database.list_violations(self.database_root)
                if item["record_id"] == record_id
            ),
            None,
        )
        if record is None:
            messagebox.showerror("Record not found", "This violation no longer exists.", parent=self)
            return
        student_violations = database.list_violations(
            self.database_root,
            record["student_key"],
        )
        repeat_count = _same_class_repeat_count(
            student_violations,
            record["student_key"],
            record.get("violation_class", ""),
            record.get("year_level", ""),
            record.get("semester", ""),
        )
        dialog = tk.Toplevel(self)
        dialog.title("Violation details")
        dialog.transient(self)
        dialog.geometry("660x680")
        body = ttk.Frame(dialog, style="App.TFrame", padding=22)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Violation details", style="PageTitle.TLabel").pack(
            anchor="w", pady=(0, 12)
        )
        details = (
            ("Year level", "year_level"),
            ("Semester", "semester"),
            ("School year", "school_year"),
            ("Offense number", "violation_code"),
            ("Violation class level", "violation_class"),
            ("Same class count (same year / semester)", str(repeat_count)),
            ("Violation type", "violation_type"),
            ("Date", "date"),
            ("Course", "course"),
            ("Section", "section"),
            ("Additional information / comments", "additional_information"),
            ("Penalty / course of action", "course_of_action"),
            ("Subject teacher who noted it", "subject_teacher"),
            ("System user who entered it", "noted_by"),
            ("Staff notes", "notes"),
        )
        for label, field in details:
            line = ttk.Frame(body, style="App.TFrame")
            line.pack(fill="x", pady=3)
            ttk.Label(line, text=label, style="Muted.TLabel", width=31).pack(
                side="left", anchor="nw"
            )
            ttk.Label(
                line,
                text=record.get(field, "") or "Not specified",
                style="TLabel",
                wraplength=360,
                justify="left",
            ).pack(side="left", fill="x", expand=True, anchor="nw")
        ttk.Button(body, text="Close", style="Secondary.TButton", command=dialog.destroy).pack(
            anchor="e", pady=(16, 0)
        )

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
            "subject_teacher": tk.StringVar(
                dialog, value=(existing or {}).get("subject_teacher", "")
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
        year_level_picker: ttk.Combobox | None = None

        def refresh_violation_year_levels(_event: object = None) -> None:
            if year_level_picker is None:
                return
            selected_course_key = course_labels.get(course_var.get(), "")
            selected_course = (
                database.get_course(self.database_root, selected_course_key)
                if selected_course_key
                else None
            )
            levels = database.get_course_year_levels(selected_course)
            current_value = values["year_level"].get()
            year_level_picker.configure(
                values=tuple(levels),
                state=(
                    "readonly"
                    if levels and (not existing or current_value in levels)
                    else "normal"
                ),
            )
            if not existing and current_value not in levels:
                values["year_level"].set("")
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
                refresh_violation_year_levels()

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
            refresh_calendar_choices()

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
                refresh_calendar_choices()
                refresh_violation_year_levels()

        calendar_labels: dict[str, dict[str, str]] = {}
        calendar_var = tk.StringVar(dialog)
        missing_calendar_var = tk.BooleanVar(dialog, value=(existing or {}).get("calendar_missing") == "1")
        calendar_hint = tk.StringVar(dialog)
        ttk.Label(
            body,
            text="School year / semester * (select manually)",
            style="Muted.TLabel",
        ).pack(anchor="w")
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
            text="No configured academic period; save this incident with the calendar marked missing",
            variable=missing_calendar_var,
        ).pack(anchor="w", pady=(0, 8))

        def refresh_calendar_choices(*_args: object) -> None:
            course_key = course_labels.get(course_var.get(), "")
            if not course_key:
                calendar_var.set("")
                calendar_picker.configure(values=(), state="disabled")
                missing_calendar_var.set(False)
                calendar_hint.set("Select a course to view its configured academic years and semesters.")
                return
            periods = database.list_course_periods(self.database_root, course_key)
            previously_selected = (
                (existing or {}).get("calendar_period_key")
                or calendar_labels.get(calendar_var.get(), {}).get("period_key", "")
            )
            calendar_labels.clear()
            for period in periods:
                label = (
                    f'{period["school_year"]} · {period["semester"]} '
                    f'({period["start_date"]} to {period["end_date"]})'
                )
                if label in calendar_labels:
                    label += f' · {period["period_key"][:8]}'
                calendar_labels[label] = period
            if periods:
                calendar_picker.configure(values=tuple(calendar_labels), state="readonly")
                label = next(
                    (label for label, period in calendar_labels.items()
                     if period["period_key"] == previously_selected),
                    "",
                )
                calendar_var.set(label)
                missing_calendar_var.set(False if label else missing_calendar_var.get())
                calendar_hint.set(
                    "Choose the academic year and semester for the incident. "
                    "Date ranges are shown for reference only; no term is inferred from the date."
                )
            else:
                calendar_var.set("")
                calendar_picker.configure(values=(), state="disabled")
                missing_calendar_var.set(missing_calendar_var.get())
                calendar_hint.set(
                    "This course has no configured academic-year periods. Configure its calendar, "
                    "or explicitly mark this incident as missing a calendar."
                )

        def manual_calendar_choice(_event: object = None) -> None:
            if calendar_labels.get(calendar_var.get()):
                missing_calendar_var.set(False)
                calendar_hint.set("Calendar period selected manually; confirm the school year and semester.")

        calendar_picker.bind("<<ComboboxSelected>>", manual_calendar_choice)
        course_picker.bind("<<ComboboxSelected>>", refresh_calendar_choices)
        course_picker.bind("<<ComboboxSelected>>", refresh_violation_year_levels, add="+")
        refresh_calendar_choices()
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
            ("Subject teacher who noted it", "subject_teacher"),
        ):
            ttk.Label(body, text=label, style="Muted.TLabel").pack(anchor="w", pady=(5, 2))
            if field == "year_level":
                year_level_picker = ttk.Combobox(
                    body,
                    textvariable=values[field],
                    state="normal",
                )
                year_level_picker.pack(fill="x")
                refresh_violation_year_levels()
                continue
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
            if not existing:
                record["noted_by"] = (
                    self.current_user["full_name"] if self.current_user else ""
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
            self.show_student_profile(record["student_key"])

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
            "Delete this staff-entered record?",
            parent=self,
        ):
            return
        try:
            database.delete_violation(self.database_root, record["record_id"])
        except (database.DataIntegrityError, OSError) as error:
            messagebox.showerror("Could not delete entry", str(error), parent=self)
            return
        self._show_violations()

    def show_reports(self) -> None:
        self._prepare_page(
            "reports",
            "Report Management",
            "Choose the history report you want to prepare.",
        )
        if self.page_area is None:
            return
        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(0, weight=1)
        landing = ttk.Frame(self.page_area, style="App.TFrame")
        landing.grid(row=0, column=0, sticky="nsew")
        landing.columnconfigure(0, weight=1)
        landing.rowconfigure(1, weight=1)
        ttk.Label(
            landing,
            text="Select a report category",
            style="CardTitle.TLabel",
        ).grid(row=0, column=0, sticky="w", pady=(0, 12))
        category_cards = ttk.Frame(landing, style="App.TFrame")
        category_cards.grid(row=1, column=0, sticky="nsew")
        for column, (report_type, title, description) in enumerate(
            REPORT_CATEGORIES
        ):
            category_cards.columnconfigure(column, weight=1)
            card = ttk.Frame(
                category_cards,
                style="Card.TFrame",
                padding=16,
            )
            card.grid(
                row=0,
                column=column,
                sticky="nsew",
                padx=(0 if column == 0 else 8, 8),
                pady=4,
            )
            card.columnconfigure(0, weight=1)
            card.rowconfigure(1, weight=1)
            ttk.Label(
                card,
                text=title,
                style="CardTitle.TLabel",
                wraplength=220,
            ).grid(row=0, column=0, sticky="nw")
            ttk.Label(
                card,
                text=description,
                style="CardBody.TLabel",
                wraplength=240,
                justify="left",
            ).grid(row=1, column=0, sticky="nw", pady=(8, 12))
            ttk.Button(
                card,
                text="Choose this report",
                style="Primary.TButton",
                command=lambda selected=report_type: self._open_report_builder(
                    selected
                ),
            ).grid(row=2, column=0, sticky="w")

    def _open_report_builder(self, report_type: str) -> None:
        category = next(
            (
                item
                for item in REPORT_CATEGORIES
                if item[0] == report_type
            ),
            None,
        )
        if category is None:
            self.show_reports()
            return
        _, title, description = category
        self._prepare_page("reports", title, description)
        if self.page_area is None:
            return
        self.page_area.columnconfigure(0, weight=1)
        loading_card = ttk.Frame(
            self.page_area,
            style="Card.TFrame",
            padding=18,
        )
        loading_card.grid(row=0, column=0, sticky="new")
        ttk.Button(
            loading_card,
            text="Back to report categories",
            style="Secondary.TButton",
            command=self.show_reports,
        ).pack(anchor="w", pady=(0, 12))
        ttk.Label(
            loading_card,
            text="Loading saved violations and students...",
            style="CardBody.TLabel",
        ).pack(anchor="w")

        def report_load_error(error: Exception) -> None:
            messagebox.showerror(
                "Could not load report data",
                str(error),
                parent=self,
            )
            self.show_reports()

        self._run_with_loading(
            "Loading report data...",
            lambda: (
                database.list_violations(self.database_root),
                database.list_students(self.database_root),
            ),
            lambda data: self._render_report_builder(
                report_type,
                data[0],
                data[1],
            ),
            report_load_error,
        )

    def _render_report_builder(
        self,
        report_type: str,
        records: list[dict[str, str]],
        students: list[dict[str, str]],
    ) -> None:
        category = next(
            item for item in REPORT_CATEGORIES if item[0] == report_type
        )
        _, title, description = category
        self._prepare_page("reports", title, description)
        if self.page_area is None:
            return
        self.page_area.columnconfigure(0, weight=1, minsize=245)
        self.page_area.columnconfigure(1, weight=3)
        self.page_area.rowconfigure(0, weight=1)

        filters_card = ttk.Frame(
            self.page_area,
            style="Card.TFrame",
            padding=16,
        )
        filters_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        filters_card.columnconfigure(0, weight=1)
        ttk.Label(
            filters_card,
            text="Report questions",
            style="CardTitle.TLabel",
        ).grid(row=0, column=0, sticky="w", pady=(0, 4))
        ttk.Label(
            filters_card,
            text="Choose the records and incident snapshots to include.",
            style="CardMuted.TLabel",
            wraplength=230,
        ).grid(row=1, column=0, sticky="w", pady=(0, 10))
        ttk.Button(
            filters_card,
            text="Back to report categories",
            style="Secondary.TButton",
            command=self.show_reports,
        ).grid(row=2, column=0, sticky="w", pady=(0, 10))

        all_values = {
            "course": "All courses",
            "year_level": "All year levels",
            "school_year": "All school years",
            "semester": "All semesters",
            "section": "All sections",
        }

        def options_for(field: str) -> tuple[str, ...]:
            unique_values = sorted(
                {
                    record.get(field, "").strip()
                    for record in records
                    if record.get(field, "").strip()
                },
                key=str.casefold,
            )
            return unique_values

        field_options = {
            field: (all_label, *options_for(field))
            for field, all_label in all_values.items()
        }
        filter_fields: tuple[tuple[str, str], ...]
        required_fields: tuple[str, ...]
        if report_type == "year_level":
            filter_fields = (
                ("course", "Course"),
                ("year_level", "Year level"),
                ("school_year", "School year"),
                ("section", "Section"),
            )
            required_fields = ("year_level",)
        elif report_type == "semester":
            filter_fields = (
                ("course", "Course"),
                ("school_year", "School year"),
                ("semester", "Semester"),
                ("year_level", "Year level"),
                ("section", "Section"),
            )
            required_fields = ("school_year", "semester")
        else:
            filter_fields = (
                ("school_year", "School year"),
                ("year_level", "Year level"),
                ("semester", "Semester"),
            )
            required_fields = ("student_key",)

        required_prompts = {
            "year_level": "-- Select a year level --",
            "school_year": "-- Select a school year --",
            "semester": "-- Select a semester --",
        }
        filter_labels = {field: label for field, label in filter_fields}
        filter_vars: dict[str, tk.StringVar] = {}
        filter_widgets: list[ttk.Combobox] = []
        form_row = 3

        student_key_by_label: dict[str, str] = {}
        student_fields_by_label: dict[str, tuple[str, str]] = {}
        student_var = tk.StringVar(self)
        student_search_var = tk.StringVar(self)
        student_picker: ttk.Combobox | None = None

        if report_type == "student":
            ttk.Label(
                filters_card,
                text="Find student by name or ID",
                style="CardMuted.TLabel",
            ).grid(row=form_row, column=0, sticky="w", pady=(2, 2))
            student_search = ttk.Entry(
                filters_card,
                textvariable=student_search_var,
            )
            student_search.grid(
                row=form_row + 1,
                column=0,
                sticky="ew",
                pady=(0, 3),
            )
            student_picker = ttk.Combobox(
                filters_card,
                textvariable=student_var,
                state="readonly",
            )
            student_picker.grid(
                row=form_row + 2,
                column=0,
                sticky="ew",
                pady=(0, 8),
            )
            form_row += 3
            for student in students:
                student_key = student["student_key"]
                full_name = student.get("full_name", "").strip() or "Unnamed student"
                student_id = student.get("student_id", "").strip()
                suffix = student_id or student_key[:8]
                label = f"{full_name} ({suffix})"
                student_key_by_label[label] = student_key
                student_fields_by_label[label] = (full_name, student_id)
            student_options = sorted(
                student_key_by_label,
                key=str.casefold,
            )
            student_picker.configure(values=student_options)

        for field, label in filter_fields:
            ttk.Label(
                filters_card,
                text=label,
                style="CardMuted.TLabel",
            ).grid(
                row=form_row,
                column=0,
                sticky="w",
                pady=(4, 2),
            )
            values = field_options[field]
            default_value = all_values[field]
            if field in required_prompts and field in required_fields:
                values = (required_prompts[field], *options_for(field))
                default_value = required_prompts[field]
            filter_var = tk.StringVar(self, value=default_value)
            picker = ttk.Combobox(
                filters_card,
                textvariable=filter_var,
                values=values,
                state="readonly",
            )
            picker.grid(
                row=form_row + 1,
                column=0,
                sticky="ew",
                pady=(0, 4),
            )
            filter_vars[field] = filter_var
            filter_widgets.append(picker)
            form_row += 2

        preview_card = ttk.Frame(
            self.page_area,
            style="Card.TFrame",
            padding=12,
        )
        preview_card.grid(row=0, column=1, sticky="nsew")
        preview_card.columnconfigure(0, weight=1)
        preview_card.rowconfigure(2, weight=1)
        preview_heading = ttk.Frame(preview_card, style="Card.TFrame")
        preview_heading.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        preview_heading.columnconfigure(0, weight=1)
        ttk.Label(
            preview_heading,
            text="Report preview",
            style="CardTitle.TLabel",
        ).grid(row=0, column=0, sticky="w")
        result_status = tk.StringVar(self, value="Choose the required report filters.")
        ttk.Label(
            preview_heading,
            textvariable=result_status,
            style="CardMuted.TLabel",
        ).grid(row=0, column=1, sticky="e")
        criteria_status = tk.StringVar(self)
        ttk.Label(
            preview_card,
            textvariable=criteria_status,
            style="CardMuted.TLabel",
            wraplength=760,
        ).grid(row=1, column=0, sticky="w", pady=(0, 8))

        columns = (
            "date",
            "student_name",
            "course",
            "year_level",
            "section",
            "violation_code",
            "violation_type",
            "violation_class",
            "school_year",
            "semester",
        )
        headings = (
            "Date",
            "Student",
            "Course",
            "Year",
            "Section",
            "Offense #",
            "Violation name",
            "Class level",
            "School year",
            "Semester",
        )
        widths = (90, 150, 125, 70, 75, 85, 180, 95, 105, 110)
        table = ttk.Treeview(
            preview_card,
            columns=columns,
            show="headings",
            height=14,
        )
        for field, heading, width in zip(columns, headings, widths):
            table.heading(field, text=heading)
            table.column(field, width=width, minwidth=65, stretch=True)
        table.grid(row=2, column=0, sticky="nsew")
        vertical_scrollbar = ttk.Scrollbar(
            preview_card,
            orient="vertical",
            command=table.yview,
        )
        vertical_scrollbar.grid(row=2, column=1, sticky="ns")
        horizontal_scrollbar = ttk.Scrollbar(
            preview_card,
            orient="horizontal",
            command=table.xview,
        )
        horizontal_scrollbar.grid(row=3, column=0, sticky="ew")
        table.configure(
            yscrollcommand=vertical_scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set,
        )

        action_bar = ttk.Frame(preview_card, style="Card.TFrame")
        action_bar.grid(row=4, column=0, sticky="ew", pady=(10, 0))
        action_bar.columnconfigure(0, weight=1)
        save_button = ttk.Button(
            action_bar,
            text="Save PDF",
            style="Secondary.TButton",
            state="disabled",
        )
        print_button = ttk.Button(
            action_bar,
            text="Save and print",
            style="Primary.TButton",
            state="disabled",
        )
        print_button.pack(side="right")
        save_button.pack(side="right", padx=(0, 8))

        students_by_key = {
            student["student_key"]: student
            for student in students
        }
        current_records: list[dict[str, str]] = []
        current_filters: dict[str, str] = {}
        current_criteria: dict[str, str] = {}
        criteria_labels = {
            "course": "Course",
            "year_level": "Year level",
            "school_year": "School year",
            "semester": "Semester",
            "section": "Section",
        }

        def update_preview(*_args: object) -> None:
            nonlocal current_records, current_filters, current_criteria
            current_filters = {}
            current_criteria = {"Report category": title}
            for field, variable in filter_vars.items():
                selected = variable.get()
                current_criteria[criteria_labels[field]] = selected
                if not selected.startswith("All ") and not selected.startswith("--"):
                    current_filters[field] = selected
            if report_type == "student":
                selected_student = student_var.get()
                current_criteria["Student"] = selected_student or "Not selected"
                selected_student_key = student_key_by_label.get(selected_student, "")
                if selected_student_key:
                    current_filters["student_key"] = selected_student_key

            missing = [
                field
                for field in required_fields
                if not current_filters.get(field)
            ]
            for item in table.get_children():
                table.delete(item)
            if missing:
                prompts = {
                    "year_level": "select a year level",
                    "school_year": "select a school year",
                    "semester": "select a semester",
                    "student_key": "select a student",
                }
                current_records = []
                result_status.set(
                    "Please " + " and ".join(prompts[field] for field in missing) + "."
                )
                criteria_status.set("Complete the required questions to preview records.")
                save_button.configure(state="disabled")
                print_button.configure(state="disabled")
                return

            current_records = violation_reports.filter_violation_records(
                records,
                current_filters,
            )
            for record in current_records:
                snapshot_name = " ".join(
                    value
                    for value in (
                        record.get("student_first_name", "").strip(),
                        record.get("student_surname", "").strip(),
                    )
                    if value
                )
                if not snapshot_name:
                    student = students_by_key.get(record.get("student_key", ""), {})
                    snapshot_name = student.get("full_name", "Snapshot unavailable")
                table.insert(
                    "",
                    "end",
                    iid=record["record_id"],
                    values=(
                        record.get("date", ""),
                        snapshot_name,
                        record.get("course", ""),
                        record.get("year_level", ""),
                        record.get("section", ""),
                        record.get("violation_code", ""),
                        record.get("violation_type", ""),
                        record.get("violation_class", ""),
                        record.get("school_year", ""),
                        record.get("semester", ""),
                    ),
                )
            result_status.set(f"{len(current_records)} matching violation records")
            criteria_status.set(
                " | ".join(
                    f"{label}: {value}"
                    for label, value in current_criteria.items()
                )
            )
            save_button.configure(state="normal")
            print_button.configure(state="normal")

        def update_student_options(*_args: object) -> None:
            if student_picker is None:
                return
            query = student_search_var.get().strip().casefold()
            matching_options = [
                label
                for label, (full_name, student_id) in student_fields_by_label.items()
                if not query
                or query in full_name.casefold()
                or query in student_id.casefold()
            ]
            student_picker.configure(values=matching_options)
            if student_var.get() not in matching_options:
                student_var.set("")
            update_preview()

        for widget in filter_widgets:
            widget.bind("<<ComboboxSelected>>", update_preview)
        if student_picker is not None:
            student_picker.bind("<<ComboboxSelected>>", update_preview)
            student_search_var.trace_add("write", update_student_options)
        update_preview()

        def save_report(print_after: bool) -> None:
            if not current_records and any(
                not current_filters.get(field) for field in required_fields
            ):
                return
            destination = filedialog.asksaveasfilename(
                parent=self,
                title="Save violation history report",
                initialfile=violation_reports.suggested_pdf_filename(
                    report_type,
                    current_criteria,
                ),
                defaultextension=".pdf",
                filetypes=(("PDF file", "*.pdf"),),
            )
            if not destination:
                return
            output_path = Path(destination)
            report_records = current_records.copy()
            report_criteria = current_criteria.copy()
            generated_by = (
                self.current_user.get("full_name", "OSA Staff")
                if self.current_user
                else "OSA Staff"
            )
            generated_at = datetime.now().astimezone().strftime(
                "%Y-%m-%d %H:%M %Z"
            )

            def create_pdf() -> Path:
                violation_reports.write_violation_history_pdf(
                    output_path,
                    report_records,
                    title=title,
                    criteria=report_criteria,
                    students_by_key=students_by_key,
                    generated_by=generated_by,
                    generated_at=generated_at,
                )
                return output_path

            def pdf_created(path: Path) -> None:
                if not print_after:
                    messagebox.showinfo(
                        "PDF report saved",
                        f"Report saved to:\n{path}",
                        parent=self,
                    )
                    return
                if not hasattr(os, "startfile"):
                    messagebox.showinfo(
                        "PDF report saved",
                        f"Report saved to:\n{path}\n\nOpen it in a PDF viewer to print.",
                        parent=self,
                    )
                    return
                try:
                    os.startfile(str(path), "print")
                except OSError as error:
                    messagebox.showerror(
                        "PDF saved, but printing failed",
                        f"Report saved to:\n{path}\n\n{error}",
                        parent=self,
                    )
                    return
                messagebox.showinfo(
                    "Print started",
                    f"The saved report was sent to the default PDF print handler:\n{path}",
                    parent=self,
                )

            self._run_with_loading(
                "Creating PDF report...",
                create_pdf,
                pdf_created,
                lambda error: messagebox.showerror(
                    "Could not create PDF report",
                    str(error),
                    parent=self,
                ),
            )

        save_button.configure(command=lambda: save_report(False))
        print_button.configure(command=lambda: save_report(True))

    def show_courses(
        self,
        loaded_courses: list[tuple[dict[str, str], int, int, int]] | None = None,
    ) -> None:
        self._prepare_page(
            "courses",
            "Course Management",
            "Manage courses and the year and semester choices staff can select when recording violations.",
        )
        if self.page_area is None:
            return
        if loaded_courses is None:
            def load_courses() -> list[tuple[dict[str, str], int, int, int]]:
                courses = database.list_courses(self.database_root)
                return [
                    (
                        course,
                        *_course_option_counts(
                            database.get_course_year_levels(course),
                            database.list_course_periods(
                                self.database_root,
                                course["course_key"],
                            ),
                        ),
                    )
                    for course in courses
                ]

            self._run_with_loading(
                "Loading courses...",
                load_courses,
                self.show_courses,
                lambda error: messagebox.showerror(
                    "Could not load courses", str(error), parent=self
                ),
            )
            return
        self.page_area.columnconfigure(0, weight=1)
        self.page_area.rowconfigure(0, weight=1)
        card = ttk.Frame(self.page_area, style="Card.TFrame", padding=16)
        card.grid(row=0, column=0, sticky="nsew")
        card.columnconfigure(0, weight=1)
        card.rowconfigure(2, weight=1)
        ttk.Label(card, text="Courses", style="CardTitle.TLabel").grid(
            row=0, column=0, sticky="w", pady=(0, 10)
        )

        toolbar = ttk.Frame(card, style="Card.TFrame")
        toolbar.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        toolbar.columnconfigure(1, weight=1, uniform="course_toolbar")
        toolbar.columnconfigure(2, weight=1, uniform="course_toolbar")
        ttk.Label(toolbar, text="Search courses", style="Muted.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 8)
        )
        search_var = tk.StringVar(self)
        search = ttk.Entry(
            toolbar,
            textvariable=search_var,
            style="ViolationSearch.TEntry",
        )
        search.grid(row=0, column=1, sticky="ew", padx=(0, 8))

        def add_course() -> None:
            if self._course_dialog() is not None:
                self.show_courses()

        ttk.Button(
            toolbar,
            text="Add course",
            style="ViolationAdd.TButton",
            command=add_course,
        ).grid(row=0, column=2, sticky="ew")

        table = ttk.Treeview(
            card,
            columns=(
                "course_name",
                "year_level_amount",
                "semester_amount",
                "summer_amount",
            ),
            show="headings",
            height=12,
        )
        for column, heading, width in (
            ("course_name", "Course", 420),
            ("year_level_amount", "Year Level Amount", 170),
            ("semester_amount", "Semester Amount", 170),
            ("summer_amount", "Summer Amount", 150),
        ):
            table.heading(column, text=heading)
            table.column(column, width=width, minwidth=100, stretch=True)
        table.grid(row=2, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(card, orient="vertical", command=table.yview)
        scroll.grid(row=2, column=1, sticky="ns")
        table.configure(yscrollcommand=scroll.set)

        def update_course_rows(*_args: object) -> None:
            for item in table.get_children():
                table.delete(item)
            for course, year_level_amount, semester_amount, summer_amount in _filter_courses(
                loaded_courses,
                search_var.get(),
            ):
                table.insert(
                    "",
                    "end",
                    iid=course["course_key"],
                    values=(
                        course["course_name"],
                        year_level_amount,
                        semester_amount,
                        summer_amount,
                    ),
                )

        search_var.trace_add("write", update_course_rows)
        update_course_rows()

        def selected_course() -> dict[str, str] | None:
            selection = table.selection()
            if not selection:
                messagebox.showinfo("Select a course", "Choose a course row first.", parent=self)
                return None
            return database.get_course(self.database_root, selection[0])

        def edit_course() -> None:
            course = selected_course()
            if course is not None:
                self._course_dialog(course, manage_options=True)

        actions = ttk.Frame(card, style="Card.TFrame")
        actions.grid(row=3, column=0, sticky="ew", pady=(12, 0))
        ttk.Button(
            actions,
            text="Edit selected",
            style="Secondary.TButton",
            command=edit_course,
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

    def _course_dialog(
        self,
        course: dict[str, str] | None = None,
        *,
        manage_options: bool = False,
    ) -> str | None:
        dialog = tk.Toplevel(self)
        dialog.title("Edit course" if course else "Add course")
        dialog.transient(self)
        dialog.grab_set()
        dialog.configure(background=COLORS["background"])
        dialog.geometry("560x420" if manage_options and course else "560x360")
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
        existing_levels = database.get_course_year_levels(course)
        levels_var = tk.StringVar(dialog, value=", ".join(existing_levels))
        ttk.Label(
            body,
            text="Allowed year levels (comma separated)",
            style="Muted.TLabel",
        ).pack(anchor="w")
        ttk.Entry(body, textvariable=levels_var).pack(fill="x", pady=(3, 10))
        ttk.Label(
            body,
            text="Configure the course’s allowed year levels here; manage its school years, "
            "semester choices, and optional Summer period manually. Dates do not select a semester.",
            style="Muted.TLabel",
            wraplength=460,
        ).pack(anchor="w")
        result: str | None = None
        calendar_requested = False

        def save() -> None:
            nonlocal result
            try:
                result = database.save_course(
                    self.database_root,
                    name_var.get(),
                    course_key=(course or {}).get("course_key", ""),
                    year_levels=levels_var.get(),
                )
            except (ValueError, OSError, database.DataIntegrityError) as error:
                messagebox.showerror("Could not save course", str(error), parent=dialog)
                return
            dialog.destroy()
            if manage_options and course is not None:
                if calendar_requested:
                    if result is not None:
                        self.show_course_calendar(result)
                else:
                    self.show_courses()
            if course is None and messagebox.askyesno(
                "Set course choices",
                "Course saved. Set its school year and manual semester choices now?",
                parent=self,
            ):
                self._calendar_year_dialog(result)

        def manage_manual_choices() -> None:
            nonlocal calendar_requested
            calendar_requested = True
            save()

        if manage_options and course is not None:
            ttk.Button(
                body,
                text="Manage school years and semester choices",
                style="Secondary.TButton",
                command=manage_manual_choices,
            ).pack(anchor="w", pady=(10, 0))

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
            text="Configure the academic-year semester choices for this course. "
            "Summer is an optional short-term semester; choose the allowed semester manually "
            "when recording an incident. Date ranges are informational only.",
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
                    if column == 0:
                        ttk.Combobox(
                            period_area,
                            textvariable=variable,
                            values=("Semester 1", "Semester 2", "Semester 3", "Summer"),
                            state="normal",
                        ).grid(row=index + 1, column=column, sticky="ew", padx=4, pady=4)
                    else:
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

    def show_data_management(
        self, history: list[dict[str, str]] | None = None
    ) -> None:
        self._prepare_page(
            "data",
            "Data Management",
            "Backups, edit history, and data import/export.",
        )
        if self.page_area is None:
            return
        if history is None:
            self._run_with_loading(
                "Loading edit history...",
                lambda: database.list_audit_history(self.database_root),
                self.show_data_management,
                lambda error: messagebox.showerror(
                    "Could not load edit history", str(error), parent=self
                ),
            )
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
                "Backups are kept in app-managed subfolders. Protected account, student-number, "
                "and edit-history data is encrypted locally; other CSV records rely on the "
                "device's file permissions."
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
                "reference a student already in this database."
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
        source_path = Path(source)
        self._run_with_loading(
            "Checking the import file...",
            lambda: database.preview_import_collection(
                self.database_root, collection, source_path
            ),
            lambda preview: self._confirm_collection_import(
                collection, source_path, preview
            ),
            lambda error: messagebox.showerror(
                "Import preview failed", str(error), parent=self
            ),
        )

    def _confirm_collection_import(
        self,
        collection: str,
        source: Path,
        preview: dict[str, object],
    ) -> None:
        if not self._confirm_import_preview("Data import preview", preview):
            return

        self._run_with_loading(
            "Importing data...",
            lambda: database.import_collection(
                self.database_root,
                collection,
                source,
                expected_fingerprint=str(preview["source_fingerprint"]),
            ),
            self._collection_import_complete,
            lambda error: messagebox.showerror(
                "Import failed", str(error), parent=self
            ),
        )

    def _collection_import_complete(self, count: int) -> None:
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

        self._run_with_loading(
            "Exporting data...",
            lambda: database.export_collection(
                self.database_root,
                collection,
                Path(destination),
                excel=excel,
            ),
            lambda count: messagebox.showinfo(
                "Export complete", f"Exported {count} rows.", parent=self
            ),
            lambda error: messagebox.showerror(
                "Export failed", str(error), parent=self
            ),
        )

    def _create_backup(self) -> None:
        self._run_with_loading(
            "Creating a full data backup...",
            lambda: database.create_backup(self.database_root),
            lambda destination: messagebox.showinfo(
                "Backup created",
                f"Local backup saved to:\n{destination}",
                parent=self,
            ),
            lambda error: messagebox.showerror(
                "Backup failed", str(error), parent=self
            ),
        )

    def _restore_backup(self) -> None:
        source = filedialog.askdirectory(
            parent=self,
            title="Choose a full data backup folder",
            mustexist=True,
        )
        if not source:
            return
        source_path = Path(source)
        self._run_with_loading(
            "Checking the backup...",
            lambda: database.preview_backup(source_path),
            lambda summary: self._confirm_backup_restore(source_path, summary),
            lambda error: messagebox.showerror(
                "Backup preview failed", str(error), parent=self
            ),
        )

    def _confirm_backup_restore(
        self, source: Path, summary: dict[str, int]
    ) -> None:
        contents = "\n".join(
            f"{label.replace('_', ' ').title()}: {count}"
            for label, count in summary.items()
        )
        if not messagebox.askyesno(
            "Confirm backup restore",
            "This will replace the current local tables with the selected "
            "backup. A safety backup of the current data will be created first.\n\n"
            f"Preview:\n{contents}\n\nContinue with restore?",
            parent=self,
        ):
            return
        self._run_with_loading(
            "Restoring the backup...",
            lambda: database.restore_backup(self.database_root, source),
            self._backup_restore_complete,
            lambda error: messagebox.showerror(
                "Restore failed", str(error), parent=self
            ),
        )

    def _backup_restore_complete(self, safety_backup: Path) -> None:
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
    freeze_support()
    ViolationApp().mainloop()
