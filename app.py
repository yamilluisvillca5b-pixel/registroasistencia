from __future__ import annotations

import os
from datetime import date, datetime, time, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

from flask import Flask, flash, redirect, render_template, request, send_file, url_for
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Alignment, Font, PatternFill

BASE_DIR = Path(__file__).resolve().parent
DATA_FILE = Path(os.environ.get("CONTROL_DATA_FILE", BASE_DIR / "control_personal.xlsx"))
TIME_ZONE = ZoneInfo("America/La_Paz")
LUNCH_HOURS = 7
LUNCH_AMOUNT = 17.0

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY") or os.urandom(32)


# ---------- Excel: creación, lectura y guardado ----------
def create_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    book = Workbook()
    attendance = book.active
    attendance.title = "Asistencias"
    attendance.append(["Fecha", "Entrada", "Salida", "Minutos trabajados", "Tiempo trabajado"])

    expenses = book.create_sheet("Gastos")
    expenses.append(["Fecha", "Hora", "Concepto", "Importe (Bs)", "Observación", "Automático"])

    concepts = book.create_sheet("Conceptos")
    concepts.append(["Concepto", "Fecha de creación"])

    header_fill = PatternFill("solid", fgColor="17365D")
    for sheet in book.worksheets:
        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = Font(bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sheet.freeze_panes = "A2"
        sheet.row_dimensions[1].height = 28
    attendance.column_dimensions["A"].width = 16
    attendance.column_dimensions["B"].width = 13
    attendance.column_dimensions["C"].width = 13
    attendance.column_dimensions["D"].width = 22
    attendance.column_dimensions["E"].width = 22
    expenses.column_dimensions["A"].width = 16
    expenses.column_dimensions["B"].width = 13
    expenses.column_dimensions["C"].width = 22
    expenses.column_dimensions["D"].width = 16
    expenses.column_dimensions["E"].width = 34
    expenses.column_dimensions["F"].width = 14
    concepts.column_dimensions["A"].width = 26
    concepts.column_dimensions["B"].width = 20
    book.save(path)


def get_book():
    if not DATA_FILE.exists():
        create_workbook(DATA_FILE)
    book = load_workbook(DATA_FILE)
    required = {
        "Asistencias": ["Fecha", "Entrada", "Salida", "Minutos trabajados", "Tiempo trabajado"],
        "Gastos": ["Fecha", "Hora", "Concepto", "Importe (Bs)", "Observación", "Automático"],
        "Conceptos": ["Concepto", "Fecha de creación"],
    }
    for sheet_name, headers in required.items():
        if sheet_name not in book.sheetnames:
            sheet = book.create_sheet(sheet_name)
            sheet.append(headers)
    return book


def save_book(book) -> None:
    """Save to a temporary file first so an interrupted write is less likely to damage the workbook."""
    DATA_FILE.parent.mkdir(parents=True, exist_ok=True)
    temp_path = DATA_FILE.with_name(DATA_FILE.stem + ".tmp.xlsx")
    book.save(temp_path)
    os.replace(temp_path, DATA_FILE)


def local_now() -> datetime:
    return datetime.now(TIME_ZONE)


def spanish_date_label(day: date) -> str:
    weekdays = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]
    months = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
    return f"{weekdays[day.weekday()]}, {day.day} de {months[day.month - 1]} de {day.year}"


def as_date(value) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        try:
            return date.fromisoformat(value[:10])
        except ValueError:
            return None
    return None


def as_time(value) -> time | None:
    if isinstance(value, datetime):
        return value.time().replace(tzinfo=None)
    if isinstance(value, time):
        return value.replace(tzinfo=None)
    if isinstance(value, str):
        for fmt in ("%H:%M:%S", "%H:%M"):
            try:
                return datetime.strptime(value, fmt).time()
            except ValueError:
                pass
    return None


def find_attendance_row(sheet, target_date: date):
    for row_number in range(2, sheet.max_row + 1):
        if as_date(sheet.cell(row_number, 1).value) == target_date:
            return row_number
    return None


def get_today_attendance():
    book = get_book()
    sheet = book["Asistencias"]
    row_number = find_attendance_row(sheet, local_now().date())
    if row_number is None:
        return None
    return {
        "row": row_number,
        "date": as_date(sheet.cell(row_number, 1).value),
        "entry": as_time(sheet.cell(row_number, 2).value),
        "exit": as_time(sheet.cell(row_number, 3).value),
        "minutes": sheet.cell(row_number, 4).value,
        "duration": sheet.cell(row_number, 5).value,
    }


def get_concepts() -> list[str]:
    book = get_book()
    sheet = book["Conceptos"]
    concepts = []
    seen = set()
    for row in range(2, sheet.max_row + 1):
        value = sheet.cell(row, 1).value
        if value and str(value).strip():
            label = str(value).strip()
            if label.casefold() not in seen:
                concepts.append(label)
                seen.add(label.casefold())
    return sorted(concepts, key=str.casefold)


def remember_concept(sheet, concept: str, today: date) -> None:
    normalized = concept.strip().casefold()
    for row in range(2, sheet.max_row + 1):
        existing = sheet.cell(row, 1).value
        if existing and str(existing).strip().casefold() == normalized:
            return
    next_row = sheet.max_row + 1
    sheet.cell(next_row, 1).value = concept.strip()
    sheet.cell(next_row, 2).value = today
    sheet.cell(next_row, 2).number_format = "dd/mm/yyyy"


def minutes_label(minutes: int) -> str:
    hours, mins = divmod(int(minutes), 60)
    return f"{hours} h {mins:02d} min"


def monthly_minutes(month_value: str) -> int:
    try:
        year, month = (int(part) for part in month_value.split("-", 1))
        selected = (year, month)
    except (ValueError, AttributeError):
        now = local_now()
        selected = (now.year, now.month)

    book = get_book()
    sheet = book["Asistencias"]
    total = 0
    for row in range(2, sheet.max_row + 1):
        day = as_date(sheet.cell(row, 1).value)
        minutes = sheet.cell(row, 4).value
        if day and (day.year, day.month) == selected and isinstance(minutes, (int, float)):
            total += int(minutes)
    return total


# ---------- Pages ----------
@app.get("/")
def index():
    now = local_now()
    attendance = get_today_attendance()
    expenses_today = []
    book = get_book()
    expense_sheet = book["Gastos"]
    for row in range(2, expense_sheet.max_row + 1):
        if as_date(expense_sheet.cell(row, 1).value) == now.date():
            expenses_today.append({
                "time": as_time(expense_sheet.cell(row, 2).value),
                "concept": expense_sheet.cell(row, 3).value,
                "amount": expense_sheet.cell(row, 4).value or 0,
                "automatic": str(expense_sheet.cell(row, 6).value or "No").casefold() == "sí",
            })
    expenses_today.sort(key=lambda item: item["time"] or time(0, 0))
    current_month = now.strftime("%Y-%m")
    total_minutes = monthly_minutes(current_month)
    return render_template(
        "index.html",
        now=now,
        date_label=spanish_date_label(now.date()),
        attendance=attendance,
        concepts=get_concepts(),
        expenses=expenses_today,
        monthly_total=minutes_label(total_minutes),
        lunch_hours=LUNCH_HOURS,
        lunch_amount=LUNCH_AMOUNT,
    )


@app.post("/entrada")
def register_entry():
    now = local_now()
    book = get_book()
    sheet = book["Asistencias"]
    if find_attendance_row(sheet, now.date()) is not None:
        flash("Ya existe un registro de asistencia para hoy. Solo se permite una entrada y una salida al día.", "warning")
        return redirect(url_for("index"))

    row = sheet.max_row + 1
    sheet.cell(row, 1).value = now.date()
    sheet.cell(row, 1).number_format = "dd/mm/yyyy"
    sheet.cell(row, 2).value = now.time().replace(tzinfo=None).replace(microsecond=0)
    sheet.cell(row, 2).number_format = "hh:mm:ss"
    save_book(book)
    flash("Entrada registrada correctamente.", "success")
    return redirect(url_for("index"))


@app.post("/gasto")
def register_expense():
    now = local_now()
    attendance = get_today_attendance()
    if not attendance or attendance["exit"] is not None:
        flash("Los gastos se pueden registrar después de marcar entrada y antes de marcar salida.", "warning")
        return redirect(url_for("index"))

    concept = (request.form.get("concept") or "").strip()
    amount_text = (request.form.get("amount") or "").strip().replace(",", ".")
    note = (request.form.get("note") or "").strip()
    if not concept:
        flash("Escribe o selecciona un concepto para el gasto.", "error")
        return redirect(url_for("index"))
    try:
        amount = round(float(amount_text), 2)
        if amount <= 0:
            raise ValueError
    except ValueError:
        flash("El importe debe ser un número mayor que cero.", "error")
        return redirect(url_for("index"))

    book = get_book()
    expense_sheet = book["Gastos"]
    row = expense_sheet.max_row + 1
    expense_sheet.cell(row, 1).value = now.date()
    expense_sheet.cell(row, 1).number_format = "dd/mm/yyyy"
    expense_sheet.cell(row, 2).value = now.time().replace(tzinfo=None).replace(microsecond=0)
    expense_sheet.cell(row, 2).number_format = "hh:mm:ss"
    expense_sheet.cell(row, 3).value = concept
    expense_sheet.cell(row, 4).value = amount
    expense_sheet.cell(row, 4).number_format = '"Bs "#,##0.00'
    expense_sheet.cell(row, 5).value = note
    expense_sheet.cell(row, 6).value = "No"
    remember_concept(book["Conceptos"], concept, now.date())
    save_book(book)
    flash(f"Gasto de Bs {amount:.2f} registrado.", "success")
    return redirect(url_for("index"))


@app.post("/salida")
def register_exit():
    now = local_now()
    book = get_book()
    attendance_sheet = book["Asistencias"]
    row = find_attendance_row(attendance_sheet, now.date())
    if row is None:
        flash("Primero debes registrar tu entrada.", "warning")
        return redirect(url_for("index"))
    if attendance_sheet.cell(row, 3).value is not None:
        flash("La salida de hoy ya fue registrada.", "warning")
        return redirect(url_for("index"))

    start_time = as_time(attendance_sheet.cell(row, 2).value)
    if start_time is None:
        flash("No se pudo leer la hora de entrada. Revisa el archivo Excel.", "error")
        return redirect(url_for("index"))

    start_dt = datetime.combine(now.date(), start_time)
    end_dt = now.replace(tzinfo=None, microsecond=0)
    if end_dt < start_dt:
        end_dt += timedelta(days=1)
    total_minutes = int((end_dt - start_dt).total_seconds() // 60)
    worked = minutes_label(total_minutes)

    attendance_sheet.cell(row, 3).value = now.time().replace(tzinfo=None).replace(microsecond=0)
    attendance_sheet.cell(row, 3).number_format = "hh:mm:ss"
    attendance_sheet.cell(row, 4).value = total_minutes
    attendance_sheet.cell(row, 5).value = worked

    # Desde 7 horas exactas (inclusive), se añade automáticamente un almuerzo de Bs 17.
    if total_minutes >= LUNCH_HOURS * 60:
        expense_sheet = book["Gastos"]
        lunch_already_registered = any(
            as_date(expense_sheet.cell(r, 1).value) == now.date()
            and str(expense_sheet.cell(r, 3).value or "").strip().casefold() == "almuerzo"
            for r in range(2, expense_sheet.max_row + 1)
        )
        if not lunch_already_registered:
            expense_row = expense_sheet.max_row + 1
            expense_sheet.cell(expense_row, 1).value = now.date()
            expense_sheet.cell(expense_row, 1).number_format = "dd/mm/yyyy"
            expense_sheet.cell(expense_row, 2).value = now.time().replace(tzinfo=None).replace(microsecond=0)
            expense_sheet.cell(expense_row, 2).number_format = "hh:mm:ss"
            expense_sheet.cell(expense_row, 3).value = "Almuerzo"
            expense_sheet.cell(expense_row, 4).value = LUNCH_AMOUNT
            expense_sheet.cell(expense_row, 4).number_format = '"Bs "#,##0.00'
            expense_sheet.cell(expense_row, 5).value = "Añadido automáticamente por trabajar 7 horas o más."
            expense_sheet.cell(expense_row, 6).value = "Sí"
            remember_concept(book["Conceptos"], "Almuerzo", now.date())

    save_book(book)
    if total_minutes >= LUNCH_HOURS * 60:
        flash(f"Salida registrada: {worked}. Se agregó el almuerzo de Bs {LUNCH_AMOUNT:.2f} si no lo habías registrado manualmente.", "success")
    else:
        flash(f"Salida registrada: {worked}.", "success")
    return redirect(url_for("index"))


@app.get("/historial")
def history():
    now = local_now()
    month_value = request.args.get("mes", now.strftime("%Y-%m"))
    try:
        year, month = (int(part) for part in month_value.split("-", 1))
        if not 1 <= month <= 12:
            raise ValueError
    except ValueError:
        month_value = now.strftime("%Y-%m")
        year, month = now.year, now.month

    book = get_book()
    attendance_sheet = book["Asistencias"]
    expense_sheet = book["Gastos"]
    rows = []
    total_minutes = 0
    for row in range(2, attendance_sheet.max_row + 1):
        day = as_date(attendance_sheet.cell(row, 1).value)
        if day and day.year == year and day.month == month:
            minutes = attendance_sheet.cell(row, 4).value
            minutes = int(minutes) if isinstance(minutes, (int, float)) else 0
            total_minutes += minutes
            rows.append({
                "date": day,
                "entry": as_time(attendance_sheet.cell(row, 2).value),
                "exit": as_time(attendance_sheet.cell(row, 3).value),
                "duration": attendance_sheet.cell(row, 5).value or "En curso",
                "minutes": minutes,
            })
    rows.sort(key=lambda item: item["date"], reverse=True)

    expenses = []
    for row in range(2, expense_sheet.max_row + 1):
        day = as_date(expense_sheet.cell(row, 1).value)
        if day and day.year == year and day.month == month:
            expenses.append({
                "date": day,
                "time": as_time(expense_sheet.cell(row, 2).value),
                "concept": expense_sheet.cell(row, 3).value,
                "amount": expense_sheet.cell(row, 4).value or 0,
                "automatic": str(expense_sheet.cell(row, 6).value or "No").casefold() == "sí",
            })
    expenses.sort(key=lambda item: (item["date"], item["time"] or time(0, 0)), reverse=True)

    return render_template(
        "history.html",
        month_value=month_value,
        attendance_rows=rows,
        expenses=expenses,
        monthly_total=minutes_label(total_minutes),
        days_count=len(rows),
    )


@app.get("/descargar-excel")
def download_excel():
    if not DATA_FILE.exists():
        create_workbook(DATA_FILE)
    return send_file(DATA_FILE, as_attachment=True, download_name="control_personal.xlsx")


if __name__ == "__main__":
    # Servidor local de desarrollo: solo accesible desde esta computadora.
    app.run(host="127.0.0.1", port=5000, debug=True)
