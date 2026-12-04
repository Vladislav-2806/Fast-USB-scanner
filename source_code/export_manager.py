import os
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


COLORS = {
    "surface":        (255, 255, 255),
    "primary":        (30, 58, 95),
    "text":           (44, 62, 80),
    "text_secondary": (107, 122, 140),
    "border":         (213, 220, 228),
    "accent":         (74, 107, 77),
    "success":        (46, 125, 50),
    "warning":        (184, 134, 11),
    "danger":         (183, 28, 28),
    "info":           (21, 101, 192),
}

TYPE_TO_REASON = {
    "Автозапуск":         "Файл автозапуска или ссылка на исполняемый/скриптовый файл",
    "Ярлык (LNK)":        "Ярлык ведёт на исполняемый файл, скрипт или подозрительный путь",
    "Исполняемый файл":   "Исполняемый файл в подозрительном месте",
    "Скрипт":             "Скриптовый файл",
    "Макрос":             "Файл с поддержкой макросов",
    "Двойное расширение": "Имя маскируется под документ (двойное расширение)",
    "Скрытая папка":      "Папка со скрытым атрибутом",
    "Скрытый файл":       "Файл со скрытым атрибутом",
}


def _hex(rgb):
    return "{:02X}{:02X}{:02X}".format(*rgb)


TITLE_FONT   = Font(bold=True, size=15, color=_hex(COLORS["primary"]))
SECTION_FONT = Font(bold=True, size=12, color=_hex(COLORS["surface"]))
HEADER_FONT  = Font(bold=True, size=11, color=_hex(COLORS["surface"]))
LABEL_FONT   = Font(bold=True, size=11, color=_hex(COLORS["text"]))
VALUE_FONT   = Font(size=11, color=_hex(COLORS["text"]))
RISK_FONT    = Font(bold=True, size=11, color=_hex(COLORS["surface"]))

_THIN  = Side(style="thin", color=_hex(COLORS["border"]))
BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)

SECTION_FILL = PatternFill("solid", fgColor=_hex(COLORS["primary"]))
HEADER_FILL  = PatternFill("solid", fgColor=_hex(COLORS["primary"]))

RISK_FILL = {
    "высокий": PatternFill("solid", fgColor=_hex(COLORS["danger"])),
    "средний": PatternFill("solid", fgColor=_hex(COLORS["warning"])),
    "низкий":  PatternFill("solid", fgColor=_hex(COLORS["accent"])),
}

VERDICT_FILL = {
    "чисто":         PatternFill("solid", fgColor=_hex(COLORS["success"])),
    "подозрительно": PatternFill("solid", fgColor=_hex(COLORS["warning"])),
    "опасно":        PatternFill("solid", fgColor=_hex(COLORS["danger"])),
    "ошибка":        PatternFill("solid", fgColor=_hex(COLORS["text_secondary"])),
}


def _section_row(ws, row, text, ncols):
    c = ws.cell(row=row, column=1, value=text)
    c.font = SECTION_FONT
    c.fill = SECTION_FILL
    c.alignment = Alignment(vertical="center", horizontal="left", indent=1)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    for col in range(1, ncols + 1):
        ws.cell(row=row, column=col).fill = SECTION_FILL
    ws.row_dimensions[row].height = 26


def _info_row(ws, row, label, value):
    a = ws.cell(row=row, column=1, value=label)
    b = ws.cell(row=row, column=2, value=value)
    a.font = LABEL_FONT
    b.font = VALUE_FONT
    a.alignment = Alignment(vertical="center", indent=1)
    b.alignment = Alignment(vertical="center", wrap_text=True)
    a.border = BORDER
    b.border = BORDER
    ws.row_dimensions[row].height = 22


def _build_report(wb, state):
    ws = wb.create_sheet("Отчёт")
    d = state["drive"]
    counts = state["counts"]
    findings = state["findings"] or []

    # ─── Заголовок ─────────────────────────────────────────────────────
    ws["A1"] = "Отчёт экспресс-сканирования съёмного носителя"
    ws["A1"].font = TITLE_FONT
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells("A1:D1")
    ws.row_dimensions[1].height = 34

    ws["A2"] = f"Сформирован: {datetime.now().strftime('%d.%m.%Y %H:%M:%S')}"
    ws["A2"].font = Font(italic=True, size=10, color=_hex(COLORS["text_secondary"]))
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells("A2:D2")
    ws.row_dimensions[2].height = 18

    row = 4

    # ─── Носитель ──────────────────────────────────────────────────────
    _section_row(ws, row, "Носитель", 4)
    row += 1
    for label, value in [
        ("Буква", d["letter"]),
        ("Метка", d["label"]),
        ("Тип",   d["type"]),
        ("Объём", d["total"]),
    ]:
        _info_row(ws, row, label, value)
        row += 1

    # ─── Сканирование ──────────────────────────────────────────────────
    row += 1
    _section_row(ws, row, "Сканирование", 4)
    row += 1
    for label, value in [
        ("Файлов проверено", str(state["scanned"])),
        ("Время",            f'{state["elapsed"]:.2f} с'),
    ]:
        _info_row(ws, row, label, value)
        row += 1

    # ─── Результат ─────────────────────────────────────────────────────
    row += 1
    _section_row(ws, row, "Результат", 4)
    row += 1

    _info_row(ws, row, "Вердикт", state["verdict"])
    c = ws.cell(row=row, column=2)
    fill = VERDICT_FILL.get(state["verdict"])
    if fill:
        c.fill = fill
        c.font = RISK_FONT
        c.alignment = Alignment(vertical="center", horizontal="left", indent=1)
    row += 1

    _info_row(ws, row, "Рекомендация", state["recommendation"])
    row += 1

    for label, n, fill in [
        ("Высокий риск", counts["высокий"], RISK_FILL["высокий"]),
        ("Средний риск", counts["средний"], RISK_FILL["средний"]),
        ("Низкий риск",  counts["низкий"],  RISK_FILL["низкий"]),
    ]:
        _info_row(ws, row, label, str(n))
        c = ws.cell(row=row, column=2)
        c.fill = fill
        c.font = RISK_FONT
        c.alignment = Alignment(vertical="center", horizontal="left", indent=1)
        row += 1

    # ─── Находки ───────────────────────────────────────────────────────
    row += 1
    _section_row(ws, row, "Находки", 4)
    row += 1

    headers = ["Риск", "Тип угрозы", "Путь", "Пояснение"]
    header_row = row
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=col, value=h)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 24
    row += 1

    if not findings:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        c = ws.cell(row=row, column=1, value="Находок не обнаружено")
        c.font = Font(italic=True, size=11, color=_hex(COLORS["text_secondary"]))
        c.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(1, 5):
            ws.cell(row=row, column=col).border = BORDER
        ws.row_dimensions[row].height = 24
    else:
        for f in findings:
            type_ = f["type"]
            reason = ""
            for t in type_.split(","):
                t = t.strip()
                if t in TYPE_TO_REASON:
                    reason = TYPE_TO_REASON[t]
                    break

            ws.cell(row=row, column=1, value=f["risk"].upper())
            ws.cell(row=row, column=2, value=type_)
            ws.cell(row=row, column=3, value=f["path"])
            ws.cell(row=row, column=4, value=reason)

            rc = ws.cell(row=row, column=1)
            fill = RISK_FILL.get(f["risk"])
            if fill:
                rc.fill = fill
                rc.font = RISK_FONT

            for col in range(1, 5):
                cell = ws.cell(row=row, column=col)
                cell.border = BORDER
                cell.alignment = Alignment(
                    vertical="center",
                    horizontal="center" if col == 1 else "left",
                    wrap_text=(col >= 2),
                )
            ws.row_dimensions[row].height = 20
            row += 1

        ws.auto_filter.ref = f"A{header_row}:D{row-1}"

    # ─── Ширины и вид ──────────────────────────────────────────────────
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 38
    ws.column_dimensions["C"].width = 52
    ws.column_dimensions["D"].width = 42
    ws.sheet_view.showGridLines = False


def _build_errors(wb, state):
    ws = wb.create_sheet("Ошибки")
    ws["A1"] = "Ошибки и предупреждения сканирования"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells("A1:B1")
    ws.row_dimensions[1].height = 28

    c = ws.cell(row=3, column=1, value="Описание")
    c.fill = HEADER_FILL
    c.font = HEADER_FONT
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.border = BORDER
    ws.row_dimensions[3].height = 22

    ws.cell(row=4, column=1, value=state["error"])
    c = ws.cell(row=4, column=1)
    c.font = VALUE_FONT
    c.alignment = Alignment(wrap_text=True, vertical="top")
    c.border = BORDER
    ws.row_dimensions[4].height = 30

    ws.column_dimensions["A"].width = 80
    ws.sheet_view.showGridLines = False


def export_report(state, filepath):
    """Сохраняет отчёт по результатам сканирования в .xlsx."""
    if not state.get("done"):
        return False, "Сканирование ещё не завершено"

    wb = Workbook()
    wb.remove(wb.active)

    _build_report(wb, state)
    if state.get("error"):
        _build_errors(wb, state)

    try:
        wb.save(filepath)
    except PermissionError:
        return False, f"Не удалось сохранить: закройте файл в Excel\n{filepath}"
    except OSError as e:
        return False, f"Ошибка записи файла: {e}"

    return True, os.path.abspath(filepath)