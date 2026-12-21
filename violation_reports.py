from __future__ import annotations

import re
from html import escape
from pathlib import Path
from typing import Mapping, Sequence


def filter_violation_records(
    records: Sequence[dict[str, str]],
    filters: Mapping[str, str],
) -> list[dict[str, str]]:
    return [
        record
        for record in records
        if all(
            not value or record.get(field, "").strip() == value
            for field, value in filters.items()
        )
    ]


def suggested_pdf_filename(
    category: str,
    criteria: Mapping[str, str],
) -> str:
    parts = [category]
    parts.extend(value for value in criteria.values() if value)
    slug = "-".join(
        re.sub(r"[^a-z0-9]+", "-", part.casefold()).strip("-")
        for part in parts
    )
    return f"{slug or 'violation-history-report'}.pdf"


def write_violation_history_pdf(
    destination: Path,
    records: Sequence[dict[str, str]],
    *,
    title: str,
    criteria: Mapping[str, str],
    students_by_key: Mapping[str, dict[str, str]],
    generated_by: str,
    generated_at: str,
) -> None:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import (
        LongTable,
        Paragraph,
        SimpleDocTemplate,
        Spacer,
        TableStyle,
    )

    styles = getSampleStyleSheet()
    styles.add(
        ParagraphStyle(
            name="ViolationReportTitle",
            parent=styles["Title"],
            fontName="Helvetica-Bold",
            fontSize=16,
            leading=20,
            alignment=TA_CENTER,
            textColor=colors.HexColor("#163252"),
            spaceAfter=8,
        )
    )
    styles.add(
        ParagraphStyle(
            name="ViolationReportBody",
            parent=styles["BodyText"],
            fontName="Helvetica",
            fontSize=8,
            leading=10,
            spaceAfter=3,
        )
    )
    styles.add(
        ParagraphStyle(
            name="ViolationReportCell",
            parent=styles["BodyText"],
            fontName="Helvetica",
            fontSize=6.5,
            leading=8,
            spaceAfter=0,
        )
    )
    styles.add(
        ParagraphStyle(
            name="ViolationReportHeader",
            parent=styles["BodyText"],
            fontName="Helvetica-Bold",
            fontSize=6.5,
            leading=8,
            textColor=colors.white,
            spaceAfter=0,
        )
    )

    def paragraph(value: str, style: ParagraphStyle) -> Paragraph:
        return Paragraph(escape(value).replace("\n", "<br/>") or "--", style)

    story = [
        Paragraph(escape(title), styles["ViolationReportTitle"]),
        Paragraph(
            f"<b>Generated:</b> {escape(generated_at)}"
            f"&nbsp;&nbsp;&nbsp; <b>Prepared by:</b> {escape(generated_by)}"
            f"&nbsp;&nbsp;&nbsp; <b>Records:</b> {len(records)}",
            styles["ViolationReportBody"],
        ),
    ]
    for label, value in criteria.items():
        story.append(
            Paragraph(
                f"<b>{escape(label)}:</b> {escape(value)}",
                styles["ViolationReportBody"],
            )
        )
    story.append(Spacer(1, 5 * mm))

    if not records:
        story.append(
            Paragraph(
                "No violation records matched the selected report criteria.",
                styles["ViolationReportBody"],
            )
        )
    else:
        fields = (
            ("Date", "date"),
            ("Student", "student_name"),
            ("Course", "course"),
            ("Year", "year_level"),
            ("Section", "section"),
            ("School year", "school_year"),
            ("Semester", "semester"),
            ("Offense #", "violation_code"),
            ("Class", "violation_class"),
            ("Violation", "violation_type"),
            ("Details / action", "details"),
        )
        rows = [[paragraph(label, styles["ViolationReportHeader"]) for label, _ in fields]]
        for record in records:
            snapshot_name = " ".join(
                part.strip()
                for part in (
                    record.get("student_first_name", ""),
                    record.get("student_surname", ""),
                )
                if part.strip()
            )
            student = students_by_key.get(record.get("student_key", ""), {})
            snapshot_name = snapshot_name or student.get("full_name", "")
            details = []
            for label, field in (
                ("Additional information", "additional_information"),
                ("Course of action", "course_of_action"),
                ("Subject teacher", "subject_teacher"),
                ("Noted by", "noted_by"),
                ("Staff notes", "notes"),
            ):
                value = record.get(field, "").strip()
                if value:
                    details.append(f"<b>{escape(label)}:</b> {escape(value)}")
            values = {
                "student_name": snapshot_name or "Snapshot unavailable",
                "details": "<br/>".join(details) or "No additional details recorded.",
                **record,
            }
            rows.append(
                [
                    Paragraph(
                        escape(values.get(field, "")) or "--",
                        styles["ViolationReportCell"],
                    )
                    for _, field in fields[:-1]
                ]
                + [
                    Paragraph(
                        values["details"],
                        styles["ViolationReportCell"],
                    )
                ]
            )
        table = LongTable(
            rows,
            colWidths=(
                14 * mm,
                25 * mm,
                22 * mm,
                11 * mm,
                14 * mm,
                20 * mm,
                20 * mm,
                15 * mm,
                16 * mm,
                34 * mm,
                50 * mm,
            ),
            repeatRows=1,
            hAlign="LEFT",
            splitByRow=1,
            splitInRow=1,
        )
        table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#163252")),
                    ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B8C5D1")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 3),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), (colors.white, colors.HexColor("#F0F4F7"))),
                ]
            )
        )
        story.append(table)

    document = SimpleDocTemplate(
        str(destination),
        pagesize=landscape(A4),
        leftMargin=12 * mm,
        rightMargin=12 * mm,
        topMargin=12 * mm,
        bottomMargin=12 * mm,
        title=title,
        author=generated_by,
    )
    document.build(story)
