"""Упаковочный лист — 4fencingPackingList."""

from __future__ import annotations

import html as html_lib
import json
import os
import re
import tempfile
import tkinter as tk
import webbrowser
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

import pandas as pd
import pdfplumber
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

PLACE_COLUMN = "Место"
PLACE_SENT_EARLIER = "Отправлено ранее"
PLACE_EXPECTED = "Ожидается"
SPECIAL_PLACE_LABELS = (PLACE_SENT_EARLIER, PLACE_EXPECTED)
FILTER_ALL = "Все места"
CHECKED_SYMBOL = "☑"
UNCHECKED_SYMBOL = "☐"
SESSION_VERSION = 3
APP_NAME = "Упаковочный лист"
APP_VERSION = "1.0.0"
APP_PUBLISHER = "FisherVC"
APP_EXE_NAME = "4fencingPackingList"
ORG_COLUMN_HINTS = (
    "наименование организации получателя",
    "организация получателя",
    "получатель",
)
CONTRACT_COLUMN_HINTS = ("номер договора", "договор")
STANDARD_DATA_COLUMNS = ["№", "Наименование товара", "Кол-во", "Ед. изм."]
QTY_COLUMN = "Кол-во"
NAME_COLUMN = "Наименование товара"
EXPORT_COLUMNS = [*STANDARD_DATA_COLUMNS, PLACE_COLUMN]
PDF_FONT = "AppArial"
PDF_FONT_BOLD = "AppArialBold"
LABEL_PAGE_SIZE = (100 * mm, 70 * mm)

def _clean_cell(value: Any) -> str:
    if value is None:
        return ""
    return " ".join(str(value).split())


def _parse_quantity(text: str) -> float | None:
    cleaned = _clean_cell(text).replace("\u00a0", "").replace(" ", "").replace(",", ".")
    match = re.match(r"^([\d.]+)", cleaned)
    if not match:
        return None
    try:
        value = float(match.group(1))
    except ValueError:
        return None
    return value if value > 0 else None


def _format_quantity(value: float, template: str = "") -> str:
    if abs(value - round(value)) < 1e-9:
        result = str(int(round(value)))
    else:
        result = f"{value:.4f}".rstrip("0").rstrip(".")
    if "," in template and "." not in template.split(",")[0]:
        result = result.replace(".", ",")
    return result


def enable_entry_clipboard(entry: tk.Entry | ttk.Entry) -> None:
    """Копирование, вырезание и вставка в поле ввода (Ctrl+C/X/V и контекстное меню)."""

    def copy(_event: tk.Event | None = None) -> str:
        try:
            text = entry.selection_get()
            entry.clipboard_clear()
            entry.clipboard_append(text)
        except tk.TclError:
            pass
        return "break"

    def cut(_event: tk.Event | None = None) -> str:
        try:
            text = entry.selection_get()
            entry.clipboard_clear()
            entry.clipboard_append(text)
            entry.delete("sel.first", "sel.last")
        except tk.TclError:
            pass
        return "break"

    def paste(_event: tk.Event | None = None) -> str:
        try:
            text = entry.clipboard_get()
        except tk.TclError:
            return "break"
        try:
            entry.delete("sel.first", "sel.last")
        except tk.TclError:
            pass
        entry.insert("insert", text)
        return "break"

    def select_all(_event: tk.Event | None = None) -> str:
        entry.select_range(0, "end")
        entry.icursor("end")
        return "break"

    for sequence in ("<Control-c>", "<Control-C>", "<Control-Insert>"):
        entry.bind(sequence, copy)
    for sequence in ("<Control-x>", "<Control-X>", "<Shift-Delete>"):
        entry.bind(sequence, cut)
    for sequence in ("<Control-v>", "<Control-V>", "<Shift-Insert>"):
        entry.bind(sequence, paste)
    for sequence in ("<Control-a>", "<Control-A>"):
        entry.bind(sequence, select_all)

    menu = tk.Menu(entry, tearoff=0)
    menu.add_command(label="Копировать", command=copy)
    menu.add_command(label="Вырезать", command=cut)
    menu.add_command(label="Вставить", command=paste)
    menu.add_separator()
    menu.add_command(label="Выделить всё", command=select_all)

    def show_menu(event: tk.Event) -> None:
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    entry.bind("<Button-3>", show_menu)


def _unique_headers(raw_headers: list[str]) -> list[str]:
    """Делает имена колонок уникальными (Столбец1, Название, Название_2, …)."""
    result: list[str] = []
    seen: dict[str, int] = {}
    for i, name in enumerate(raw_headers):
        base = name or f"Столбец{i + 1}"
        count = seen.get(base, 0) + 1
        seen[base] = count
        result.append(base if count == 1 else f"{base}_{count}")
    return result


def _table_to_records(raw: list[list[Any]]) -> tuple[list[dict[str, str]], list[str]]:
    """Первая строка — заголовки; иначе Столбец1, Столбец2, …"""
    if not raw:
        return [], []

    width = max((len(row) for row in raw if row), default=0)
    if width == 0:
        return [], []

    def pad(row: list[Any] | None) -> list[str]:
        cells = [_clean_cell(c) for c in (row or [])]
        if len(cells) < width:
            cells.extend([""] * (width - len(cells)))
        return cells[:width]

    first = pad(raw[0])
    has_headers = any(first)
    if has_headers:
        columns = _unique_headers(first)
        body = raw[1:]
    else:
        columns = [f"Столбец{i + 1}" for i in range(width)]
        body = raw

    records: list[dict[str, str]] = []
    for row in body:
        values = pad(row)
        if not any(values):
            continue
        records.append(dict(zip(columns, values)))
    return records, columns


def _normalize_header_key(name: str) -> str:
    return re.sub(r"[\s.]+", "", _clean_cell(name).casefold())


COLUMN_MATCH_RULES: list[tuple[str, tuple[str, ...]]] = [
    ("№", ("№", "no", "номер", "n", "num", "#", "п/п", "pp", "пп")),
    (
        "Наименование товара",
        ("наименованиетовара", "наименование", "товар", "название", "номенклатура"),
    ),
    ("Кол-во", ("колво", "количество", "кол")),
    ("Ед. изм.", ("едизм", "единицаизмерения", "ед")),
]


def map_source_columns(source_columns: list[str]) -> dict[str, str]:
    """Сопоставляет стандартные столбцы с именами из PDF."""
    mapping: dict[str, str] = {}
    for src in source_columns:
        if src in EXPORT_COLUMNS:
            mapping[src] = src
            continue
        key = _normalize_header_key(src)
        for standard, patterns in COLUMN_MATCH_RULES:
            if standard in mapping:
                continue
            for pattern in patterns:
                pkey = _normalize_header_key(pattern)
                if key == pkey or pkey in key or key in pkey:
                    mapping[standard] = src
                    break
    return mapping


def normalize_packing_data(
    rows: list[dict[str, str]], source_columns: list[str]
) -> tuple[list[dict[str, str]], list[str]]:
    """Оставляет только №, Наименование товара, Кол-во, Ед. изм."""
    mapping = map_source_columns(source_columns)
    normalized: list[dict[str, str]] = []

    for index, row in enumerate(rows):
        item: dict[str, str] = {}
        for standard in STANDARD_DATA_COLUMNS:
            source = mapping.get(standard)
            if source:
                item[standard] = _clean_cell(row.get(source, ""))
            elif standard == "№":
                item[standard] = str(index + 1)
            else:
                item[standard] = ""
        if PLACE_COLUMN in row:
            item[PLACE_COLUMN] = _clean_cell(row[PLACE_COLUMN])
        normalized.append(item)

    return normalized, list(STANDARD_DATA_COLUMNS)


def prepare_export_rows(rows: list[dict[str, str]]) -> tuple[list[dict[str, str]], list[str]]:
    """Строки экспорта: только №, Наименование, Кол-во, Ед. изм., Место."""
    prepared: list[dict[str, str]] = []
    for row in rows:
        prepared.append({col: _clean_cell(row.get(col, "")) for col in EXPORT_COLUMNS})
    return prepared, list(EXPORT_COLUMNS)


def extract_tables_from_pdf(filepath: str) -> tuple[list[dict[str, str]], list[str]]:
    """
    Извлекает таблицы из PDF через pdfplumber.page.extract_tables().

    Возвращает (список строк-словарей, список названий колонок).
    При разной структуре таблиц берётся самая крупная группа
    с одинаковым набором колонок (строки внутри группы объединяются).
    """
    frames: list[pd.DataFrame] = []

    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            for raw in page.extract_tables() or []:
                records, columns = _table_to_records(raw)
                if not records or not columns:
                    continue
                frames.append(pd.DataFrame.from_records(records, columns=columns))

    if not frames:
        return [], []

    groups: dict[tuple[str, ...], list[pd.DataFrame]] = defaultdict(list)
    for frame in frames:
        groups[tuple(frame.columns)].append(frame)

    def group_size(key: tuple[str, ...]) -> tuple[int, int]:
        parts = groups[key]
        return (sum(len(df) for df in parts), len(key))

    best_key = max(groups, key=group_size)
    combined = pd.concat(groups[best_key], ignore_index=True)
    columns = list(best_key)
    records = [
        {col: _clean_cell(row[col]) for col in columns}
        for row in combined.to_dict(orient="records")
    ]
    return records, columns


def export_packing_list_to_excel(
    rows: list[dict[str, str]],
    columns: list[str],
    filepath: str | Path,
    *,
    total_places: int | None = None,
) -> None:
    """Экспорт Excel: отдельный лист на каждое место."""
    filepath = Path(filepath)
    rows, export_columns = prepare_export_rows(rows)
    df = pd.DataFrame(rows, columns=export_columns)

    with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
        if PLACE_COLUMN in df.columns and not df.empty:
            grouped: dict[str, list[dict[str, str]]] = defaultdict(list)
            for row in rows:
                grouped[row.get(PLACE_COLUMN, "Без места")].append(row)
            for label in get_export_place_order(rows, total_places):
                subset = df[df[PLACE_COLUMN] == label]
                if not subset.empty:
                    subset[export_columns].to_excel(
                        writer, sheet_name=_safe_sheet_name(label), index=False
                    )

            summary = (
                df.groupby(PLACE_COLUMN, sort=False)
                .size()
                .reset_index(name="Количество позиций")
            )
            summary.to_excel(writer, sheet_name="Сводка по местам", index=False)
        elif not df.empty:
            df.to_excel(writer, sheet_name="Упаковочный лист", index=False)


def _safe_sheet_name(name: str) -> str:
    cleaned = re.sub(r'[\/*?:\[\]]', "_", name).strip() or "Лист"
    return cleaned[:31]


def _ensure_pdf_fonts() -> tuple[str, str]:
    """Регистрирует Arial (кириллица) из системных шрифтов Windows."""
    if PDF_FONT in pdfmetrics.getRegisteredFontNames():
        return PDF_FONT, PDF_FONT_BOLD if PDF_FONT_BOLD in pdfmetrics.getRegisteredFontNames() else PDF_FONT

    fonts_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    regular = fonts_dir / "arial.ttf"
    bold = fonts_dir / "arialbd.ttf"
    if not regular.exists():
        raise RuntimeError(
            "Не найден шрифт Arial (C:\\Windows\\Fonts\\arial.ttf). "
            "PDF-экспорт требует системный шрифт с поддержкой кириллицы."
        )

    pdfmetrics.registerFont(TTFont(PDF_FONT, str(regular)))
    if bold.exists():
        pdfmetrics.registerFont(TTFont(PDF_FONT_BOLD, str(bold)))
        return PDF_FONT, PDF_FONT_BOLD
    return PDF_FONT, PDF_FONT


def _pdf_paragraph_style(name: str, font: str, *, size: int, leading: int, bold: bool = False) -> ParagraphStyle:
    return ParagraphStyle(
        name,
        fontName=PDF_FONT_BOLD if bold else font,
        fontSize=size,
        leading=leading,
    )


def _pdf_table(rows: list[dict[str, str]], columns: list[str], available_width: float) -> Table:
    font, font_bold = _ensure_pdf_fonts()
    header_style = _pdf_paragraph_style("PdfHeader", font, size=9, leading=11, bold=True)
    cell_style = _pdf_paragraph_style("PdfCell", font, size=8, leading=10)

    col_width = available_width / max(len(columns), 1)
    col_widths = [col_width] * len(columns)

    data: list[list[Any]] = [[Paragraph(col, header_style) for col in columns]]
    for row in rows:
        data.append([Paragraph(_clean_cell(row.get(col, "")), cell_style) for col in columns])

    table = Table(data, colWidths=col_widths, repeatRows=1)
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#f0f0f0")),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#fafafa")]),
            ]
        )
    )
    return table


def export_packing_list_to_pdf(
    rows: list[dict[str, str]],
    columns: list[str],
    filepath: str | Path,
    *,
    total_places: int | None = None,
) -> None:
    """PDF упаковочного листа, сгруппированного по местам."""
    font, _font_bold = _ensure_pdf_fonts()
    filepath = Path(filepath)

    doc = SimpleDocTemplate(
        str(filepath),
        pagesize=A4,
        leftMargin=15 * mm,
        rightMargin=15 * mm,
        topMargin=15 * mm,
        bottomMargin=15 * mm,
    )

    title_style = _pdf_paragraph_style("PdfTitle", font, size=16, leading=20, bold=True)
    meta_style = _pdf_paragraph_style("PdfMeta", font, size=9, leading=12)
    section_style = _pdf_paragraph_style("PdfSection", font, size=12, leading=15, bold=True)

    story: list[Any] = [
        Paragraph("Упаковочный лист", title_style),
        Paragraph(f"Сформировано: {datetime.now().strftime('%d.%m.%Y %H:%M')}", meta_style),
    ]
    story.append(Spacer(1, 6 * mm))

    rows, export_columns = prepare_export_rows(rows)

    if rows:
        grouped: dict[str, list[dict[str, str]]] = defaultdict(list)
        for row in rows:
            grouped[row.get(PLACE_COLUMN, "Без места")].append(row)
        for label in get_export_place_order(rows, total_places):
            items = grouped.get(label, [])
            story.append(Paragraph(f"{label} ({len(items)} поз.)", section_style))
            story.append(Spacer(1, 2 * mm))
            if items:
                story.append(_pdf_table(items, export_columns, doc.width))
            else:
                story.append(Paragraph("Нет позиций.", meta_style))
            story.append(Spacer(1, 6 * mm))
    else:
        story.append(Paragraph("Нет данных.", meta_style))

    doc.build(story)


def export_place_labels_to_pdf(
    filepath: str | Path,
    *,
    recipient_org: str,
    contract_number: str,
    total_places: int,
) -> None:
    """PDF этикеток: 3 строки на каждое место, формат 100×70 мм."""
    font, font_bold = _ensure_pdf_fonts()
    filepath = Path(filepath)
    page_w, page_h = LABEL_PAGE_SIZE

    pdf = canvas.Canvas(str(filepath), pagesize=LABEL_PAGE_SIZE)
    pdf.setTitle("Этикетки по местам")

    for place_num in range(1, total_places + 1):
        pdf.setLineWidth(0.8)
        pdf.rect(2 * mm, 2 * mm, page_w - 4 * mm, page_h - 4 * mm)

        line1 = recipient_org or "—"
        line2 = contract_number or "—"
        line3 = f"Место {place_num} / {total_places}"

        pdf.setFont(font, 11)
        pdf.drawCentredString(page_w / 2, page_h - 18 * mm, line1)

        pdf.setFont(font, 10)
        pdf.drawCentredString(page_w / 2, page_h - 32 * mm, line2)

        pdf.setFont(font_bold, 16)
        pdf.drawCentredString(page_w / 2, page_h - 50 * mm, line3)

        pdf.showPage()

    pdf.save()


def save_session_to_json(
    filepath: str | Path,
    *,
    pdf_path: str | None,
    columns: list[str],
    rows: list[dict[str, str]],
    total_places: int | None,
    place_assignments: list[str],
    row_checked: list[bool] | None = None,
    recipient_org: str = "",
    contract_number: str = "",
) -> None:
    payload = {
        "version": SESSION_VERSION,
        "saved_at": datetime.now().isoformat(timespec="seconds"),
        "pdf_path": pdf_path,
        "columns": columns,
        "rows": rows,
        "total_places": total_places,
        "place_assignments": place_assignments,
        "row_checked": row_checked,
        "recipient_org": recipient_org,
        "contract_number": contract_number,
    }
    Path(filepath).write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def load_session_from_json(filepath: str | Path) -> dict[str, Any]:
    data = json.loads(Path(filepath).read_text(encoding="utf-8"))
    version = data.get("version", 1)
    if version not in (1, 2, SESSION_VERSION):
        raise ValueError("Неподдерживаемая версия файла сессии.")
    return data


def _first_nonempty_column_value(rows: list[dict[str, str]], column: str) -> str:
    for row in rows:
        value = _clean_cell(row.get(column, ""))
        if value:
            return value
    return ""


def extract_label_defaults(
    columns: list[str], rows: list[dict[str, str]]
) -> tuple[str, str]:
    """Пытается взять организацию и договор из колонок PDF."""
    org = ""
    contract = ""
    lowered = {col: col.lower().strip() for col in columns}

    for col, col_lower in lowered.items():
        if not org and any(hint in col_lower for hint in ORG_COLUMN_HINTS):
            org = _first_nonempty_column_value(rows, col)
        if not contract and any(hint in col_lower for hint in CONTRACT_COLUMN_HINTS):
            contract = _first_nonempty_column_value(rows, col)

    return org, contract


def get_empty_place_numbers(counts: Counter, total_places: int) -> list[int]:
    """Номера мест без ни одной позиции (только «Место N»)."""
    empty: list[int] = []
    for n in range(1, total_places + 1):
        if counts.get(f"Место {n}", 0) == 0:
            empty.append(n)
    return empty


def all_places_filled(counts: Counter, total_places: int) -> bool:
    return len(get_empty_place_numbers(counts, total_places)) == 0


def get_export_place_order(
    rows: list[dict[str, str]], total_places: int | None
) -> list[str]:
    """Порядок разделов экспорта: физические места, затем особые статусы."""
    present = {row.get(PLACE_COLUMN, "") for row in rows if row.get(PLACE_COLUMN)}
    order: list[str] = []
    if total_places and total_places > 0:
        for i in range(1, total_places + 1):
            label = f"Место {i}"
            if label in present:
                order.append(label)
    for label in SPECIAL_PLACE_LABELS:
        if label in present:
            order.append(label)
    for label in sorted(present - set(order)):
        order.append(label)
    return order


def generate_print_html(
    rows: list[dict[str, str]],
    columns: list[str],
    *,
    total_places: int | None = None,
) -> str:
    """HTML-отчёт для печати, сгруппированный по местам."""
    table_columns = [c for c in EXPORT_COLUMNS if c in columns] or list(EXPORT_COLUMNS)
    has_places = PLACE_COLUMN in columns and any(r.get(PLACE_COLUMN) for r in rows)

    def render_table(items: list[dict[str, str]]) -> str:
        if not items:
            return "<p>Нет позиций.</p>"
        head = "".join(f"<th>{col}</th>" for col in table_columns)
        body_rows = []
        for row in items:
            cells = "".join(f"<td>{row.get(col, '')}</td>" for col in table_columns)
            body_rows.append(f"<tr>{cells}</tr>")
        return f"<table><thead><tr>{head}</tr></thead><tbody>{''.join(body_rows)}</tbody></table>"

    sections: list[str] = []
    if has_places:
        grouped: dict[str, list[dict[str, str]]] = defaultdict(list)
        for row in rows:
            grouped[row.get(PLACE_COLUMN, "Без места")].append(row)
        for label in get_export_place_order(rows, total_places):
            items = grouped.get(label, [])
            sections.append(
                f"<section><h2>{label} ({len(items)} поз.)</h2>{render_table(items)}</section>"
            )
    else:
        sections.append(f"<section><h2>Упаковочный лист</h2>{render_table(rows)}</section>")

    title = "Упаковочный лист"
    return f"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<title>{title}</title>
<style>
body {{ font-family: Segoe UI, Arial, sans-serif; margin: 24px; color: #111; }}
h1 {{ margin-bottom: 8px; }}
section {{ margin-top: 24px; page-break-inside: avoid; }}
table {{ border-collapse: collapse; width: 100%; margin-top: 8px; }}
th, td {{ border: 1px solid #ccc; padding: 6px 8px; text-align: left; font-size: 13px; }}
th {{ background: #f0f0f0; }}
@media print {{ body {{ margin: 12px; }} section {{ page-break-inside: avoid; }} }}
</style>
</head>
<body>
<h1>{title}</h1>
<p>Сформировано: {datetime.now().strftime("%d.%m.%Y %H:%M")}</p>
{''.join(sections)}
</body>
</html>"""


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(f"{APP_NAME} — {APP_PUBLISHER} v{APP_VERSION}")
        self.geometry("1100x700")
        self.minsize(800, 480)

        self._pdf_path: str | None = None
        self._rows: list[dict[str, str]] = []
        self._columns: list[str] = []
        self._tree_columns: list[str] = []

        self._total_places: int | None = None
        self._places_active = False
        self._place_combos: dict[str, ttk.Combobox] = {}
        self._place_values: dict[str, str] = {}
        self._row_checked: dict[str, bool] = {}
        self._item_order: list[str] = []
        self._session_path: str | None = None

        self._cell_editor: ttk.Entry | None = None
        self._editing_item: str | None = None
        self._editing_col: str | None = None
        self._finishing_edit = False

        self._total_places_var = tk.StringVar(value="")
        self._filter_var = tk.StringVar(value=FILTER_ALL)
        self._search_var = tk.StringVar(value="")
        self._recipient_org_var = tk.StringVar(value="")
        self._contract_number_var = tk.StringVar(value="")
        self._register_place_trace()
        self._search_var.trace_add("write", self._on_search_changed)

        self._build_ui()

    def _register_place_trace(self) -> None:
        self._total_places_var.trace_add("write", self._on_total_places_var_changed)

    def _build_ui(self) -> None:
        top = ttk.Frame(self, padding=(12, 12, 12, 8))
        top.pack(fill="x")

        toolbar = ttk.Frame(top)
        toolbar.pack(anchor="w")
        ttk.Button(toolbar, text="Загрузить PDF", command=self._on_load_pdf).pack(
            side="left"
        )
        ttk.Button(toolbar, text="Загрузить сессию", command=self._on_load_session).pack(
            side="left", padx=(8, 0)
        )
        ttk.Button(toolbar, text="Сохранить сессию", command=self._on_save_session).pack(
            side="left", padx=(8, 0)
        )
        ttk.Button(toolbar, text="Экспорт в Excel", command=self._on_export_excel).pack(
            side="left", padx=(8, 0)
        )
        ttk.Button(toolbar, text="Экспорт PDF", command=self._on_export_pdf).pack(
            side="left", padx=(8, 0)
        )
        ttk.Button(toolbar, text="Печать", command=self._on_print).pack(
            side="left", padx=(8, 0)
        )
        ttk.Button(toolbar, text="Этикетки", command=self._on_print_labels).pack(
            side="left", padx=(8, 0)
        )

        self._path_label = ttk.Label(top, text="Файл не выбран", foreground="#555")
        self._path_label.pack(anchor="w", pady=(8, 0))

        content = ttk.Panedwindow(self, orient="horizontal")
        content.pack(fill="both", expand=True, padx=12, pady=(0, 4))

        table_area = ttk.Frame(content)
        table_area.rowconfigure(1, weight=1)
        table_area.columnconfigure(0, weight=1)

        search_frame = ttk.Frame(table_area)
        search_frame.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))
        search_frame.columnconfigure(1, weight=1)

        ttk.Label(search_frame, text="Поиск:").grid(row=0, column=0, sticky="w")
        search_entry = ttk.Entry(search_frame, textvariable=self._search_var)
        search_entry.grid(row=0, column=1, sticky="ew", padx=(6, 6))
        search_entry.bind("<Escape>", lambda _e: self._clear_search())
        ttk.Button(search_frame, text="Сбросить", command=self._clear_search, width=10).grid(
            row=0, column=2, sticky="e"
        )
        ttk.Button(search_frame, text="Все", command=self._select_all_rows, width=6).grid(
            row=0, column=3, sticky="e", padx=(8, 0)
        )
        ttk.Button(search_frame, text="Снять", command=self._deselect_all_rows, width=6).grid(
            row=0, column=4, sticky="e", padx=(4, 0)
        )
        ttk.Button(search_frame, text="Разделить", command=self._on_split_row, width=10).grid(
            row=0, column=6, sticky="e", padx=(8, 0)
        )
        self._search_status_label = ttk.Label(search_frame, text="", foreground="#555")
        self._search_status_label.grid(row=0, column=5, sticky="w", padx=(8, 0))

        self._tree = ttk.Treeview(table_area, show="tree headings", selectmode="browse")
        self._ysb = ttk.Scrollbar(
            table_area, orient="vertical", command=self._on_tree_yscroll
        )
        self._xsb = ttk.Scrollbar(
            table_area, orient="horizontal", command=self._tree.xview
        )
        self._tree.configure(yscrollcommand=self._ysb.set, xscrollcommand=self._xsb.set)
        self._tree.heading("#0", text="✓", anchor="center")
        self._tree.column("#0", width=40, stretch=False, anchor="center")

        self._tree.grid(row=1, column=0, sticky="nsew")
        self._ysb.grid(row=1, column=1, sticky="ns")
        self._xsb.grid(row=2, column=0, sticky="ew")

        self._tree.bind("<Configure>", self._position_place_combos)
        self._tree.bind("<Button-1>", self._on_tree_click, add="+")
        self._tree.bind("<Double-1>", self._on_tree_double_click, add="+")
        self._tree.bind("<Button-3>", self._on_tree_context_menu, add="+")

        places_panel = ttk.LabelFrame(
            content, text="Управление местами", padding=(12, 10)
        )
        places_panel.columnconfigure(0, weight=1)

        ttk.Label(places_panel, text="Общее количество мест:").grid(
            row=0, column=0, sticky="w"
        )
        vcmd = (self.register(self._validate_places_input), "%P")
        self._total_places_entry = ttk.Entry(
            places_panel,
            textvariable=self._total_places_var,
            validate="key",
            validatecommand=vcmd,
            width=12,
        )
        self._total_places_entry.grid(row=1, column=0, sticky="ew", pady=(4, 8))

        self._apply_places_btn = ttk.Button(
            places_panel,
            text="Применить количество мест",
            command=self._on_apply_places,
        )
        self._apply_places_btn.grid(row=2, column=0, sticky="ew", pady=(0, 12))

        self._distribution_label = ttk.Label(
            places_panel,
            text="Распределено позиций: 0 / всего 0",
            wraplength=200,
        )
        self._distribution_label.grid(row=3, column=0, sticky="w", pady=(0, 4))

        self._places_validation_label = ttk.Label(
            places_panel,
            text="",
            wraplength=200,
        )
        self._places_validation_label.grid(row=4, column=0, sticky="w", pady=(0, 8))

        labels_frame = ttk.LabelFrame(
            places_panel, text="Этикетки по местам", padding=(8, 8)
        )
        labels_frame.grid(row=5, column=0, sticky="ew", pady=(0, 8))
        labels_frame.columnconfigure(0, weight=1)

        ttk.Label(labels_frame, text="Получатель:").grid(row=0, column=0, sticky="w")
        self._recipient_org_entry = ttk.Entry(
            labels_frame, textvariable=self._recipient_org_var
        )
        self._recipient_org_entry.grid(row=1, column=0, sticky="ew", pady=(4, 6))
        enable_entry_clipboard(self._recipient_org_entry)

        ttk.Label(labels_frame, text="Договор:").grid(row=2, column=0, sticky="w")
        self._contract_number_entry = ttk.Entry(
            labels_frame, textvariable=self._contract_number_var
        )
        self._contract_number_entry.grid(row=3, column=0, sticky="ew", pady=(4, 8))
        enable_entry_clipboard(self._contract_number_entry)

        ttk.Button(
            labels_frame,
            text="Печать этикеток",
            command=self._on_print_labels,
        ).grid(row=4, column=0, sticky="ew", pady=(0, 4))

        ttk.Button(
            labels_frame,
            text="Экспорт этикеток PDF",
            command=self._on_export_labels_pdf,
        ).grid(row=5, column=0, sticky="ew")

        ttk.Separator(places_panel, orient="horizontal").grid(
            row=6, column=0, sticky="ew", pady=(0, 8)
        )

        self._auto_distribute_btn = ttk.Button(
            places_panel,
            text="Распределить автоматически",
            command=self._on_auto_distribute,
            state="disabled",
        )
        self._auto_distribute_btn.grid(row=7, column=0, sticky="ew", pady=(0, 8))

        ttk.Label(places_panel, text="Фильтр по месту:").grid(row=8, column=0, sticky="w")
        self._filter_combo = ttk.Combobox(
            places_panel,
            textvariable=self._filter_var,
            state="disabled",
            width=18,
        )
        self._filter_combo.grid(row=9, column=0, sticky="ew", pady=(4, 8))
        self._filter_combo.bind("<<ComboboxSelected>>", self._on_filter_changed)

        ttk.Label(places_panel, text="Сводка по местам:").grid(row=10, column=0, sticky="w")
        summary_frame = ttk.Frame(places_panel)
        summary_frame.grid(row=11, column=0, sticky="nsew", pady=(4, 0))
        summary_frame.rowconfigure(0, weight=1)
        summary_frame.columnconfigure(0, weight=1)
        places_panel.rowconfigure(11, weight=1)

        self._places_summary = tk.Text(
            summary_frame,
            height=8,
            width=24,
            state="disabled",
            wrap="word",
            font=("Segoe UI", 9),
        )
        summary_scroll = ttk.Scrollbar(
            summary_frame, orient="vertical", command=self._places_summary.yview
        )
        self._places_summary.configure(yscrollcommand=summary_scroll.set)
        self._places_summary.grid(row=0, column=0, sticky="nsew")
        summary_scroll.grid(row=0, column=1, sticky="ns")

        content.add(table_area, weight=3)
        content.add(places_panel, weight=0)

        bottom_info = ttk.Frame(self, padding=(12, 0, 12, 8))
        bottom_info.pack(fill="x")
        self._count_label = ttk.Label(bottom_info, text="Загружено позиций: 0")
        self._count_label.pack(anchor="w")

        status = ttk.Frame(self, relief="sunken", padding=(8, 4))
        status.pack(fill="x", side="bottom")
        self._status_label = ttk.Label(status, text="Готов")
        self._status_label.pack(anchor="w")

    def _validate_places_input(self, proposed: str) -> bool:
        return proposed == "" or proposed.isdigit()

    def _set_places_controls_enabled(self, enabled: bool) -> None:
        state = "readonly" if enabled else "disabled"
        self._auto_distribute_btn.config(state="normal" if enabled else "disabled")
        self._filter_combo.config(state=state)

    def _place_label(self, number: int) -> str:
        return f"Место {number}"

    def _place_options(self) -> list[str]:
        options = list(SPECIAL_PLACE_LABELS)
        if self._total_places:
            options.extend(self._place_label(i) for i in range(1, self._total_places + 1))
        return options

    def _normalize_assignment(self, value: Any) -> str:
        if isinstance(value, str):
            text = value.strip()
            if text in SPECIAL_PLACE_LABELS:
                return text
            match = re.fullmatch(r"Место\s+(\d+)", text)
            if match and self._total_places:
                num = max(1, min(int(match.group(1)), self._total_places))
                return self._place_label(num)
            if text:
                return text
        if isinstance(value, int) and self._total_places:
            num = max(1, min(value, self._total_places))
            return self._place_label(num)
        return self._place_label(1)

    def _get_item_place_label(self, item_id: str) -> str:
        if item_id in self._place_values:
            return self._place_values[item_id]
        return self._place_label(1)

    def _is_row_checked(self, item_id: str) -> bool:
        return self._row_checked.get(item_id, True)

    def _set_row_checked(self, item_id: str, checked: bool) -> None:
        self._row_checked[item_id] = checked
        self._tree.item(item_id, text=CHECKED_SYMBOL if checked else UNCHECKED_SYMBOL)

    def _toggle_row_checked(self, item_id: str) -> None:
        self._set_row_checked(item_id, not self._is_row_checked(item_id))

    def _select_all_rows(self) -> None:
        for item_id in self._item_order:
            self._set_row_checked(item_id, True)

    def _deselect_all_rows(self) -> None:
        for item_id in self._item_order:
            self._set_row_checked(item_id, False)

    def _get_focus_item_id(self) -> str | None:
        selected = self._tree.selection()
        if selected:
            return selected[0]
        focus = self._tree.focus()
        return focus if focus else None

    def _get_row_values(self, item_id: str) -> list[str]:
        values = list(self._tree.item(item_id, "values"))
        while len(values) < len(self._tree_columns):
            values.append("")
        return values[: len(self._tree_columns)]

    def _set_row_values(self, item_id: str, values: list[str]) -> None:
        padded = list(values)
        while len(padded) < len(self._tree_columns):
            padded.append("")
        self._tree.item(item_id, values=padded[: len(self._tree_columns)])

    def _default_split_place(self, source_item_id: str) -> str:
        current = self._get_item_place_label(source_item_id)
        match = re.fullmatch(r"Место\s+(\d+)", current)
        if match and self._total_places:
            place_num = int(match.group(1))
            if place_num < self._total_places:
                return self._place_label(place_num + 1)
        return current

    def _attach_place_combo(self, item_id: str, label: str) -> None:
        existing = self._place_combos.pop(item_id, None)
        if existing is not None:
            existing.destroy()

        place_options = self._place_options()
        combo = ttk.Combobox(
            self._tree,
            values=place_options,
            state="readonly",
            width=18,
        )
        combo.set(label)
        combo.bind(
            "<<ComboboxSelected>>",
            lambda _event, iid=item_id: self._on_place_changed(iid),
        )
        self._place_combos[item_id] = combo

    def _insert_row_after(
        self,
        after_item_id: str,
        values: list[str],
        *,
        place_label: str | None = None,
        checked: bool | None = None,
    ) -> str:
        index = self._item_order.index(after_item_id)
        if checked is None:
            checked = self._is_row_checked(after_item_id)

        item_id = self._tree.insert(
            "",
            index + 1,
            text=CHECKED_SYMBOL if checked else UNCHECKED_SYMBOL,
            values=values,
        )
        self._item_order.insert(index + 1, item_id)
        self._row_checked[item_id] = checked

        if self._places_active:
            label = place_label or self._get_item_place_label(after_item_id)
            self._apply_place_to_item(item_id, label)
            self._attach_place_combo(item_id, label)

        return item_id

    def _show_split_row_dialog(
        self,
        *,
        product_name: str,
        total_qty: float,
        qty_template: str,
        default_place: str,
    ) -> tuple[float, str] | None:
        dialog = tk.Toplevel(self)
        dialog.title("Разделить строку")
        dialog.transient(self)
        dialog.grab_set()
        dialog.resizable(False, False)

        frame = ttk.Frame(dialog, padding=(16, 14))
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="Товар:").grid(row=0, column=0, sticky="nw")
        name_label = ttk.Label(frame, text=product_name or "—", wraplength=360)
        name_label.grid(row=0, column=1, sticky="w", padx=(8, 0))

        ttk.Label(frame, text="Всего:").grid(row=1, column=0, sticky="w", pady=(8, 0))
        ttk.Label(
            frame,
            text=f"{_format_quantity(total_qty, qty_template)}",
        ).grid(row=1, column=1, sticky="w", padx=(8, 0), pady=(8, 0))

        ttk.Label(frame, text="Кол-во в новой строке:").grid(
            row=2, column=0, sticky="w", pady=(8, 0)
        )
        default_split = _format_quantity(max(total_qty / 2, 1), qty_template)
        if _parse_quantity(default_split) is not None and _parse_quantity(default_split) >= total_qty:
            default_split = _format_quantity(max(total_qty - 1, 1), qty_template)

        qty_var = tk.StringVar(value=default_split)
        qty_entry = ttk.Entry(frame, textvariable=qty_var, width=16)
        qty_entry.grid(row=2, column=1, sticky="w", padx=(8, 0), pady=(8, 0))
        qty_entry.select_range(0, "end")
        qty_entry.focus_set()

        place_var = tk.StringVar(value=default_place)
        place_combo: ttk.Combobox | None = None
        if self._places_active:
            ttk.Label(frame, text="Место новой строки:").grid(
                row=3, column=0, sticky="w", pady=(8, 0)
            )
            place_combo = ttk.Combobox(
                frame,
                values=self._place_options(),
                textvariable=place_var,
                state="readonly",
                width=22,
            )
            place_combo.grid(row=3, column=1, sticky="w", padx=(8, 0), pady=(8, 0))

        result: dict[str, Any] = {"value": None}

        def submit() -> None:
            split_qty = _parse_quantity(qty_var.get())
            if split_qty is None:
                messagebox.showwarning(
                    "Некорректное количество",
                    "Укажите положительное число.",
                    parent=dialog,
                )
                return
            if split_qty >= total_qty:
                messagebox.showwarning(
                    "Некорректное количество",
                    f"Количество в новой строке должно быть меньше {_format_quantity(total_qty, qty_template)}.",
                    parent=dialog,
                )
                return

            place_label = place_var.get().strip() if self._places_active else ""
            if self._places_active and not place_label:
                messagebox.showwarning(
                    "Место не выбрано",
                    "Выберите место для новой строки.",
                    parent=dialog,
                )
                return

            result["value"] = (split_qty, place_label)
            dialog.destroy()

        def cancel() -> None:
            dialog.destroy()

        buttons = ttk.Frame(frame)
        buttons.grid(row=4, column=0, columnspan=2, sticky="e", pady=(14, 0))
        ttk.Button(buttons, text="Отмена", command=cancel).pack(side="right")
        ttk.Button(buttons, text="Разделить", command=submit).pack(side="right", padx=(0, 8))

        dialog.bind("<Return>", lambda _e: submit())
        dialog.bind("<Escape>", lambda _e: cancel())
        dialog.protocol("WM_DELETE_WINDOW", cancel)

        self.update_idletasks()
        dialog.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dialog.winfo_reqwidth()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dialog.winfo_reqheight()) // 2
        dialog.geometry(f"+{x}+{y}")

        self.wait_window(dialog)
        value = result["value"]
        if value is None:
            return None
        return float(value[0]), str(value[1])

    def _split_row(self, item_id: str) -> None:
        if QTY_COLUMN not in self._tree_columns:
            messagebox.showwarning(
                "Нет столбца количества",
                f"В таблице отсутствует столбец «{QTY_COLUMN}».",
            )
            return

        values = self._get_row_values(item_id)
        qty_index = self._tree_columns.index(QTY_COLUMN)
        qty_text = values[qty_index]
        total_qty = _parse_quantity(qty_text)
        if total_qty is None:
            messagebox.showwarning(
                "Некорректное количество",
                "Не удалось определить количество в строке.\n"
                "Сначала укажите число в столбце «Кол-во».",
            )
            return
        if total_qty <= 1:
            messagebox.showinfo(
                "Разделение невозможно",
                "Разделить можно только строку с количеством больше 1.",
            )
            return

        name_index = (
            self._tree_columns.index(NAME_COLUMN)
            if NAME_COLUMN in self._tree_columns
            else None
        )
        product_name = values[name_index] if name_index is not None else ""

        default_place = self._default_split_place(item_id)
        dialog_result = self._show_split_row_dialog(
            product_name=product_name,
            total_qty=total_qty,
            qty_template=qty_text,
            default_place=default_place,
        )
        if dialog_result is None:
            return

        split_qty, new_place = dialog_result
        remain_qty = total_qty - split_qty

        values[qty_index] = _format_quantity(remain_qty, qty_text)
        self._set_row_values(item_id, values)

        new_values = list(values)
        new_values[qty_index] = _format_quantity(split_qty, qty_text)
        self._insert_row_after(
            item_id,
            new_values,
            place_label=new_place if self._places_active else None,
        )

        self._sync_rows_from_tree()
        self._apply_view_filters()
        self._update_distribution_summary()
        self._update_places_summary()
        self._count_label.config(text=f"Загружено позиций: {len(self._item_order)}")
        self._status_label.config(text="Строка разделена")

    def _on_split_row(self) -> None:
        if not self._item_order:
            messagebox.showwarning("Нет данных", "Сначала загрузите PDF или сессию.")
            return

        item_id = self._get_focus_item_id()
        if not item_id or item_id not in self._item_order:
            messagebox.showinfo(
                "Выберите строку",
                "Выделите строку в таблице, которую нужно разделить.",
            )
            return

        self._split_row(item_id)

    def _on_tree_context_menu(self, event: tk.Event) -> None:
        item_id = self._tree.identify_row(event.y)
        if not item_id or item_id not in self._item_order:
            return

        self._tree.selection_set(item_id)
        self._tree.focus(item_id)

        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Разделить строку…", command=lambda: self._split_row(item_id))
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _sync_rows_from_tree(self) -> list[dict[str, str]]:
        return self._sync_rows_from_tree_filtered(selected_only=False)

    def _sync_selected_rows_from_tree(self) -> list[dict[str, str]]:
        return self._sync_rows_from_tree_filtered(selected_only=True)

    def _sync_rows_from_tree_filtered(self, *, selected_only: bool) -> list[dict[str, str]]:
        rows: list[dict[str, str]] = []
        data_columns = [c for c in self._tree_columns if c != PLACE_COLUMN]

        for item_id in self._item_order:
            if selected_only and not self._is_row_checked(item_id):
                continue
            values = list(self._tree.item(item_id, "values"))
            row: dict[str, str] = {}
            for i, col in enumerate(data_columns):
                row[col] = values[i] if i < len(values) else ""

            if self._places_active and PLACE_COLUMN in self._tree_columns:
                row[PLACE_COLUMN] = self._get_item_place_label(item_id)
            rows.append(row)

        if not selected_only:
            self._rows = rows
        return rows

    def _ensure_rows_selected_for_export(self) -> list[dict[str, str]] | None:
        rows = self._sync_selected_rows_from_tree()
        if not rows:
            messagebox.showwarning(
                "Нет выбранных позиций",
                "Отметьте галочками строки для экспорта или печати.",
            )
            return None
        return rows

    def _apply_place_to_item(self, item_id: str, label: str) -> None:
        self._place_values[item_id] = label

        values = list(self._tree.item(item_id, "values"))
        if PLACE_COLUMN in self._tree_columns:
            idx = self._tree_columns.index(PLACE_COLUMN)
            while len(values) <= idx:
                values.append("")
            values[idx] = label
            self._tree.item(item_id, values=values)

        combo = self._place_combos.get(item_id)
        if combo is not None:
            combo.set(label)

    def _get_place_counts(self, *, selected_only: bool = False) -> Counter:
        item_ids = (
            [iid for iid in self._item_order if self._is_row_checked(iid)]
            if selected_only
            else self._item_order
        )
        return Counter(self._get_item_place_label(iid) for iid in item_ids)

    def _get_empty_places(self, *, selected_only: bool = False) -> list[int]:
        if not self._places_active or not self._total_places:
            return []
        return get_empty_place_numbers(
            self._get_place_counts(selected_only=selected_only),
            self._total_places,
        )

    def _update_filter_options(self) -> None:
        if not self._places_active or not self._total_places:
            self._filter_combo.config(values=[FILTER_ALL])
            self._filter_var.set(FILTER_ALL)
            self._filter_combo.config(state="disabled")
            return

        options = [FILTER_ALL, *self._place_options()]
        self._filter_combo.config(values=options)
        if self._filter_var.get() not in options:
            self._filter_var.set(FILTER_ALL)
        self._filter_combo.config(state="readonly")

    def _update_places_validation(self) -> None:
        if not self._places_active or not self._total_places:
            self._places_validation_label.config(text="", foreground="#555")
            return

        empty = self._get_empty_places()
        if not empty:
            self._places_validation_label.config(
                text="Все места заполнены",
                foreground="#1a7f37",
            )
            return

        places_text = ", ".join(str(n) for n in empty)
        self._places_validation_label.config(
            text=f"Пустые места: {places_text}",
            foreground="#b3261e",
        )

    def _ensure_all_places_filled(self, action: str, *, selected_only: bool = False) -> bool:
        if selected_only:
            return True

        empty = self._get_empty_places()
        if not empty:
            return True

        places_text = ", ".join(str(n) for n in empty)
        return messagebox.askyesno(
            "Не все места заполнены",
            f"В местах {places_text} нет ни одной позиции.\n\n"
            f"Продолжить: {action}?",
        )

    def _update_places_summary(self) -> None:
        self._places_summary.config(state="normal")
        self._places_summary.delete("1.0", "end")

        if not self._places_active or not self._total_places:
            self._places_summary.insert("end", "Места не назначены.")
            self._places_summary.config(state="disabled")
            self._update_places_validation()
            return

        counts = self._get_place_counts()
        empty_set = set(get_empty_place_numbers(counts, self._total_places))
        lines: list[str] = []
        for label in self._place_options():
            count = counts.get(label, 0)
            suffix = ""
            if label.startswith("Место "):
                match = re.fullmatch(r"Место\s+(\d+)", label)
                if match and int(match.group(1)) in empty_set:
                    suffix = " ← пусто"
            lines.append(f"{label}: {count} поз.{suffix}")

        lines.extend([
            "",
            f"Всего позиций: {len(self._item_order)}",
            f"Пустых мест: {len(empty_set)}",
        ])
        self._places_summary.insert("end", "\n".join(lines))
        self._places_summary.config(state="disabled")
        self._update_places_validation()

    def _row_matches_place_filter(self, item_id: str) -> bool:
        selected = self._filter_var.get()
        if selected == FILTER_ALL:
            return True
        return self._get_item_place_label(item_id) == selected

    def _row_matches_search(self, item_id: str, query: str) -> bool:
        if not query:
            return True
        needle = query.casefold()
        for value in self._tree.item(item_id, "values"):
            if needle in str(value).casefold():
                return True
        return False

    def _apply_view_filters(self) -> None:
        query = self._search_var.get().strip()
        visible = 0
        for item_id in self._item_order:
            show = self._row_matches_place_filter(item_id) and self._row_matches_search(
                item_id, query
            )
            if show:
                self._tree.reattach(item_id, "", "end")
                visible += 1
            else:
                self._tree.detach(item_id)

        self._update_search_status(visible, query)
        self._position_place_combos()

    def _update_search_status(self, visible: int, query: str) -> None:
        total = len(self._item_order)
        if not query:
            self._search_status_label.config(text="")
            return
        self._search_status_label.config(
            text=f"Найдено: {visible} из {total}",
            foreground="#555" if visible else "#b3261e",
        )

    def _on_search_changed(self, *_args: str) -> None:
        self._apply_view_filters()

    def _clear_search(self) -> None:
        self._search_var.set("")

    def _on_filter_changed(self, _event: tk.Event | None = None) -> None:
        self._apply_view_filters()

    def _on_auto_distribute(self) -> None:
        if not self._places_active or not self._total_places:
            messagebox.showinfo(
                "Места",
                "Сначала укажите количество мест и нажмите «Применить количество мест».",
            )
            return

        if not self._item_order:
            return

        if not messagebox.askyesno(
            "Автораспределение",
            "Распределить все позиции по местам по очереди?\n"
            "Текущие назначения будут заменены.",
        ):
            return

        for index, item_id in enumerate(self._item_order):
            label = self._place_label((index % self._total_places) + 1)
            self._apply_place_to_item(item_id, label)

        self._sync_rows_from_tree()
        self._apply_view_filters()
        self._update_distribution_summary()
        self._update_places_summary()
        self._status_label.config(text="Автораспределение выполнено")

    def _on_export_excel(self) -> None:
        if not self._item_order:
            messagebox.showwarning("Нет данных", "Сначала загрузите PDF с таблицей.")
            return

        if not self._places_active:
            messagebox.showwarning(
                "Места не назначены",
                "Перед экспортом укажите количество мест и распределите позиции.",
            )
            return

        rows = self._ensure_rows_selected_for_export()
        if rows is None:
            return

        if not self._ensure_all_places_filled("экспорт в Excel", selected_only=True):
            return

        export_rows, export_columns = prepare_export_rows(rows)

        default_name = "упаковочный_лист.xlsx"
        if self._pdf_path:
            default_name = f"{Path(self._pdf_path).stem}_упаковочный_лист.xlsx"

        path = filedialog.asksaveasfilename(
            title="Сохранить упаковочный лист",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel", "*.xlsx")],
        )
        if not path:
            return

        try:
            export_packing_list_to_excel(
                export_rows,
                export_columns,
                path,
                total_places=self._total_places,
            )
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Ошибка экспорта", f"Не удалось сохранить файл:\n{exc}")
            return

        self._status_label.config(text=f"Экспортировано: {path}")
        messagebox.showinfo("Готово", f"Упаковочный лист сохранён:\n{path}")

    def _on_export_pdf(self) -> None:
        if not self._item_order:
            messagebox.showwarning("Нет данных", "Сначала загрузите PDF с таблицей.")
            return

        if not self._places_active:
            messagebox.showwarning(
                "Места не назначены",
                "Перед экспортом укажите количество мест и распределите позиции.",
            )
            return

        rows = self._ensure_rows_selected_for_export()
        if rows is None:
            return

        if not self._ensure_all_places_filled("экспорт PDF", selected_only=True):
            return

        export_rows, export_columns = prepare_export_rows(rows)

        default_name = "упаковочный_лист.pdf"
        if self._pdf_path:
            default_name = f"{Path(self._pdf_path).stem}_упаковочный_лист.pdf"

        path = filedialog.asksaveasfilename(
            title="Сохранить упаковочный лист PDF",
            defaultextension=".pdf",
            initialfile=default_name,
            filetypes=[("PDF", "*.pdf")],
        )
        if not path:
            return

        try:
            export_packing_list_to_pdf(
                export_rows,
                export_columns,
                path,
                total_places=self._total_places,
            )
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Ошибка экспорта", f"Не удалось сохранить PDF:\n{exc}")
            return

        self._status_label.config(text=f"PDF экспортирован: {path}")
        messagebox.showinfo("Готово", f"PDF сохранён:\n{path}")

    def _on_export_labels_pdf(self) -> None:
        if not self._places_active or not self._total_places:
            messagebox.showwarning(
                "Этикетки",
                "Сначала укажите количество мест и нажмите «Применить количество мест».",
            )
            return

        recipient_org = self._recipient_org_var.get().strip()
        contract_number = self._contract_number_var.get().strip()
        if not recipient_org or not contract_number:
            messagebox.showwarning(
                "Этикетки",
                "Заполните «Получатель» и «Договор».",
            )
            return

        default_name = "этикетки.pdf"
        if self._pdf_path:
            default_name = f"{Path(self._pdf_path).stem}_этикетки.pdf"

        path = filedialog.asksaveasfilename(
            title="Сохранить этикетки PDF",
            defaultextension=".pdf",
            initialfile=default_name,
            filetypes=[("PDF", "*.pdf")],
        )
        if not path:
            return

        try:
            export_place_labels_to_pdf(
                path,
                recipient_org=recipient_org,
                contract_number=contract_number,
                total_places=self._total_places,
            )
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Ошибка экспорта", f"Не удалось сохранить PDF:\n{exc}")
            return

        self._status_label.config(text=f"Этикетки PDF: {path}")
        messagebox.showinfo("Готово", f"Этикетки сохранены:\n{path}")

    def _get_row_checked_state(self) -> list[bool]:
        return [self._is_row_checked(iid) for iid in self._item_order]

    def _get_place_assignments(self) -> list[str]:
        return [self._get_item_place_label(iid) for iid in self._item_order]

    def _on_save_session(self) -> None:
        if not self._item_order:
            messagebox.showwarning("Нет данных", "Нечего сохранять — загрузите PDF или сессию.")
            return

        rows = self._sync_rows_from_tree()
        default_name = "упаковочный_лист.json"
        if self._pdf_path:
            default_name = f"{Path(self._pdf_path).stem}_сессия.json"

        path = filedialog.asksaveasfilename(
            title="Сохранить сессию",
            defaultextension=".json",
            initialfile=default_name,
            filetypes=[("JSON", "*.json")],
        )
        if not path:
            return

        try:
            save_session_to_json(
                path,
                pdf_path=self._pdf_path,
                columns=list(self._columns),
                rows=rows,
                total_places=self._total_places,
                place_assignments=self._get_place_assignments()
                if self._places_active
                else [],
                row_checked=self._get_row_checked_state(),
                recipient_org=self._recipient_org_var.get().strip(),
                contract_number=self._contract_number_var.get().strip(),
            )
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Ошибка", f"Не удалось сохранить сессию:\n{exc}")
            return

        self._session_path = path
        self._status_label.config(text=f"Сессия сохранена: {path}")
        messagebox.showinfo("Готово", f"Сессия сохранена:\n{path}")

    def _on_load_session(self) -> None:
        path = filedialog.askopenfilename(
            title="Загрузить сессию",
            filetypes=[("JSON", "*.json")],
        )
        if not path:
            return

        try:
            data = load_session_from_json(path)
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Ошибка", f"Не удалось загрузить сессию:\n{exc}")
            return

        rows = data.get("rows", [])
        columns = data.get("columns", [])
        if not rows or not columns:
            messagebox.showerror("Ошибка", "Файл сессии не содержит данных.")
            return

        rows, columns = normalize_packing_data(rows, columns)
        self._session_path = path
        self._pdf_path = data.get("pdf_path")
        self._path_label.config(
            text=self._pdf_path or f"Сессия: {path}",
            foreground="#000",
        )
        self._rows = rows
        self._columns = columns
        self._fill_tree(rows, columns)
        self._count_label.config(text=f"Загружено позиций: {len(rows)}")

        total_places = data.get("total_places")
        assignments = data.get("place_assignments", [])
        if total_places and int(total_places) > 0:
            self._total_places_var.set(str(int(total_places)))
            self._setup_places(int(total_places), assignments or None)

        row_checked = data.get("row_checked")
        if isinstance(row_checked, list):
            for index, item_id in enumerate(self._item_order):
                if index < len(row_checked):
                    self._set_row_checked(item_id, bool(row_checked[index]))

        self._recipient_org_var.set(data.get("recipient_org", ""))
        self._contract_number_var.set(data.get("contract_number", ""))

        self._status_label.config(text=f"Сессия загружена: {path}")

    def _on_print_labels(self) -> None:
        if not self._places_active or not self._total_places:
            messagebox.showwarning(
                "Этикетки",
                "Сначала укажите количество мест и нажмите «Применить количество мест».",
            )
            return

        recipient_org = self._recipient_org_var.get().strip()
        contract_number = self._contract_number_var.get().strip()
        if not recipient_org or not contract_number:
            messagebox.showwarning(
                "Этикетки",
                "Заполните «Получатель» и «Договор».",
            )
            return

        tmp = Path(tempfile.gettempdir()) / "upakovochnye_etiketki_print.pdf"
        try:
            export_place_labels_to_pdf(
                tmp,
                recipient_org=recipient_org,
                contract_number=contract_number,
                total_places=self._total_places,
            )
            os.startfile(str(tmp), "print")
        except OSError:
            webbrowser.open(tmp.as_uri())
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Ошибка печати", f"Не удалось отправить этикетки на печать:\n{exc}")
            return

        self._status_label.config(
            text=f"Этикетки PDF ({self._total_places} шт.) отправлены на печать"
        )

    def _apply_label_defaults(self, rows: list[dict[str, str]], columns: list[str]) -> None:
        org, contract = extract_label_defaults(columns, rows)
        if org:
            self._recipient_org_var.set(org)
        if contract:
            self._contract_number_var.set(contract)

    def _on_print(self) -> None:
        if not self._item_order:
            messagebox.showwarning("Нет данных", "Сначала загрузите PDF или сессию.")
            return

        if not self._places_active:
            messagebox.showwarning(
                "Места не назначены",
                "Перед печатью укажите количество мест и распределите позиции.",
            )
            return

        if not self._ensure_all_places_filled("печать упаковочного листа", selected_only=True):
            return

        rows = self._ensure_rows_selected_for_export()
        if rows is None:
            return

        export_rows, export_columns = prepare_export_rows(rows)

        html = generate_print_html(
            export_rows,
            export_columns,
            total_places=self._total_places,
        )

        tmp = Path(tempfile.gettempdir()) / "упаковочный_лист_print.html"
        tmp.write_text(html, encoding="utf-8")
        webbrowser.open(tmp.as_uri())
        self._status_label.config(text="Открыт отчёт для печати")

    def _cancel_cell_edit(self) -> None:
        if self._cell_editor is not None:
            self._finishing_edit = True
            self._cell_editor.destroy()
            self._cell_editor = None
            self._finishing_edit = False
        self._editing_item = None
        self._editing_col = None
        self._position_place_combos()

    def _on_tree_double_click(self, event: tk.Event) -> None:
        region = self._tree.identify_region(event.x, event.y)
        if region != "cell":
            return

        column_id = self._tree.identify_column(event.x)
        try:
            col_index = int(column_id.replace("#", "")) - 1
        except ValueError:
            return

        if col_index < 0 or col_index >= len(self._tree_columns):
            return

        column = self._tree_columns[col_index]
        if column == PLACE_COLUMN:
            return

        item_id = self._tree.identify_row(event.y)
        if not item_id:
            return

        self._start_cell_edit(item_id, column)

    def _start_cell_edit(self, item_id: str, column: str) -> None:
        self._cancel_cell_edit()
        bbox = self._tree.bbox(item_id, column)
        if not bbox:
            return

        col_index = self._tree_columns.index(column)
        values = list(self._tree.item(item_id, "values"))
        current = values[col_index] if col_index < len(values) else ""

        x, y, width, height = bbox
        editor = ttk.Entry(self._tree, width=max(width // 8, 10))
        editor.insert(0, current)
        editor.select_range(0, "end")
        editor.place(x=x, y=y, width=max(width, 80), height=height)
        editor.focus_set()

        self._cell_editor = editor
        self._editing_item = item_id
        self._editing_col = column

        editor.bind("<Return>", lambda _e: self._finish_cell_edit(save=True))
        editor.bind("<Escape>", lambda _e: self._finish_cell_edit(save=False))
        editor.bind("<FocusOut>", lambda _e: self._finish_cell_edit(save=True))

    def _finish_cell_edit(self, save: bool) -> None:
        if self._finishing_edit or self._cell_editor is None:
            return
        if self._editing_item is None or self._editing_col is None:
            return

        self._finishing_edit = True
        item_id = self._editing_item
        column = self._editing_col
        col_index = self._tree_columns.index(column)

        if save:
            new_value = self._cell_editor.get().strip()
            values = list(self._tree.item(item_id, "values"))
            while len(values) <= col_index:
                values.append("")
            values[col_index] = new_value
            self._tree.item(item_id, values=values)
            self._sync_rows_from_tree()

        self._cell_editor.destroy()
        self._cell_editor = None
        self._editing_item = None
        self._editing_col = None
        self._finishing_edit = False
        self._position_place_combos()

    def _on_total_places_var_changed(self, *_args: str) -> None:
        raw = self._total_places_var.get().strip()
        if raw == "" or raw == "0":
            self._hide_places()

    def _on_tree_yscroll(self, *args: str) -> None:
        self._tree.yview(*args)
        self._position_place_combos()

    def _clear_tree(self) -> None:
        self._cancel_cell_edit()
        self._destroy_place_combos()
        self._tree.delete(*self._tree.get_children())
        self._tree["columns"] = ()
        self._tree_columns = []
        self._item_order = []
        self._place_values.clear()
        self._row_checked.clear()
        self._search_var.set("")
        self._search_status_label.config(text="")

    def _reset_places_state(self) -> None:
        self._total_places = None
        self._places_active = False
        self._total_places_var.set("")
        self._hide_places()
        self._update_distribution_summary()
        self._update_places_summary()

    def _destroy_place_combos(self) -> None:
        for combo in self._place_combos.values():
            combo.destroy()
        self._place_combos.clear()

    def _hide_places(self) -> None:
        self._destroy_place_combos()
        self._places_active = False
        self._total_places = None
        self._place_values.clear()

        if PLACE_COLUMN in self._tree_columns:
            self._tree.column(PLACE_COLUMN, width=0, minwidth=0, stretch=False)
            self._tree.heading(PLACE_COLUMN, text="")

        self._filter_var.set(FILTER_ALL)
        self._set_places_controls_enabled(False)
        self._update_filter_options()
        self._update_distribution_summary()
        self._update_places_summary()

    def _ensure_place_column(self) -> None:
        if PLACE_COLUMN in self._columns:
            self._tree_columns = list(self._columns)
        elif PLACE_COLUMN not in self._tree_columns:
            self._tree_columns = [*self._columns, PLACE_COLUMN]

        self._tree["columns"] = self._tree_columns
        for col in self._tree_columns:
            if col == PLACE_COLUMN:
                continue
            self._tree.heading(col, text=col)
            self._tree.column(col, width=120, minwidth=60, stretch=True)

    def _fill_tree(self, rows: list[dict[str, str]], columns: list[str]) -> None:
        self._clear_tree()
        self._columns = list(columns)
        self._tree_columns = list(columns)

        self._tree["columns"] = self._tree_columns
        for col in self._tree_columns:
            if col == PLACE_COLUMN:
                self._tree.heading(col, text="")
                self._tree.column(col, width=0, minwidth=0, stretch=False)
            else:
                self._tree.heading(col, text=col)
                self._tree.column(col, width=120, minwidth=60, stretch=True)

        self._item_order = []
        for row in rows:
            item_id = self._tree.insert(
                "",
                "end",
                text=CHECKED_SYMBOL,
                values=[row.get(col, "") for col in self._tree_columns],
            )
            self._item_order.append(item_id)
            self._row_checked[item_id] = True

        self._total_places_var.set("")
        self._total_places = None
        self._places_active = False
        self._place_values.clear()
        self._recipient_org_var.set("")
        self._contract_number_var.set("")
        self._filter_var.set(FILTER_ALL)
        self._set_places_controls_enabled(False)
        self._update_filter_options()
        self._update_distribution_summary()
        self._update_places_summary()

    def _setup_places(
        self,
        total: int,
        assignments: list[Any] | None = None,
    ) -> None:
        """Создаёт столбец «Место» и combobox."""
        if not self._item_order or total <= 0:
            return

        self._total_places = total
        self._places_active = True
        self._ensure_place_column()

        self._tree.heading(PLACE_COLUMN, text=PLACE_COLUMN)
        self._tree.column(PLACE_COLUMN, width=150, minwidth=120, stretch=False)

        self._destroy_place_combos()
        self._place_values.clear()

        for index, item_id in enumerate(self._item_order):
            if assignments and index < len(assignments):
                label = self._normalize_assignment(assignments[index])
            else:
                label = self._place_label(1)

            values = list(self._tree.item(item_id, "values"))
            data_len = len(self._tree_columns)
            if len(values) < data_len:
                values.extend([""] * (data_len - len(values)))
            elif len(values) > data_len:
                values = values[:data_len]

            idx = self._tree_columns.index(PLACE_COLUMN)
            if idx < len(values):
                values[idx] = label
            else:
                values.append(label)

            self._tree.item(item_id, values=values)
            self._place_values[item_id] = label
            self._attach_place_combo(item_id, label)

        self._position_place_combos()
        self._filter_var.set(FILTER_ALL)
        self._set_places_controls_enabled(True)
        self._update_filter_options()
        self._apply_view_filters()
        self._sync_rows_from_tree()
        self._update_distribution_summary()
        self._update_places_summary()

    def _on_apply_places(self) -> None:
        if not self._item_order:
            messagebox.showwarning("Нет данных", "Сначала загрузите PDF с таблицей.")
            return

        raw = self._total_places_var.get().strip()
        if not raw:
            self._hide_places()
            return

        total = int(raw)
        if total <= 0:
            self._hide_places()
            return

        self._setup_places(total)

    def _position_place_combos(self, _event: tk.Event | None = None) -> None:
        if not self._places_active or PLACE_COLUMN not in self._tree_columns:
            return

        for item_id, combo in self._place_combos.items():
            bbox = self._tree.bbox(item_id, PLACE_COLUMN)
            if bbox:
                x, y, width, height = bbox
                combo.place(x=x, y=y, width=max(width, 120), height=height)
            else:
                combo.place_forget()

    def _on_place_changed(self, item_id: str) -> None:
        combo = self._place_combos.get(item_id)
        if combo is None:
            return

        label = combo.get().strip()
        if not label:
            return

        self._apply_place_to_item(item_id, label)
        self._sync_rows_from_tree()
        self._update_distribution_summary()
        self._update_places_summary()

    def _on_tree_click(self, event: tk.Event) -> None:
        region = self._tree.identify_region(event.x, event.y)
        if region == "tree":
            item_id = self._tree.identify_row(event.y)
            if item_id:
                self._toggle_row_checked(item_id)
            return

        if self._places_active:
            return

        if region != "cell":
            return

        column_id = self._tree.identify_column(event.x)
        try:
            col_index = int(column_id.replace("#", "")) - 1
        except ValueError:
            return

        if col_index < 0 or col_index >= len(self._tree_columns):
            return

        if self._tree_columns[col_index] == PLACE_COLUMN:
            messagebox.showinfo(
                "Количество мест",
                "Сначала укажите общее количество мест и нажмите "
                "«Применить количество мест».",
            )
            return

    def _update_distribution_summary(self) -> None:
        total_rows = len(self._item_order)
        if not self._places_active or self._total_places is None:
            self._distribution_label.config(
                text=f"Распределено позиций: 0 / всего {total_rows}"
            )
            return

        assigned = sum(1 for item_id in self._item_order if self._get_item_place_label(item_id))
        self._distribution_label.config(
            text=f"Распределено позиций: {assigned} / всего {total_rows}"
        )

    def _on_load_pdf(self) -> None:
        path = filedialog.askopenfilename(
            title="Выберите PDF",
            filetypes=[("PDF-файлы", "*.pdf")],
        )
        if not path:
            return

        self._pdf_path = path
        self._path_label.config(text=path, foreground="#000")
        self._status_label.config(text="Чтение PDF…")
        self.update_idletasks()

        try:
            raw_rows, raw_columns = extract_tables_from_pdf(path)
        except Exception as exc:  # noqa: BLE001
            self._clear_tree()
            self._rows = []
            self._columns = []
            self._count_label.config(text="Загружено позиций: 0")
            self._reset_places_state()
            self._status_label.config(text="Ошибка чтения")
            messagebox.showerror(
                "Ошибка",
                f"Не удалось прочитать PDF:\n{exc}",
            )
            return

        if not raw_rows or not raw_columns:
            self._clear_tree()
            self._rows = []
            self._columns = []
            self._count_label.config(text="Загружено позиций: 0")
            self._reset_places_state()
            self._status_label.config(text="Таблицы не найдены")
            messagebox.showerror(
                "Ошибка",
                "В выбранном PDF таблицы не найдены.",
            )
            return

        self._apply_label_defaults(raw_rows, raw_columns)
        mapping = map_source_columns(raw_columns)
        rows, columns = normalize_packing_data(raw_rows, raw_columns)
        if "Наименование товара" not in mapping:
            messagebox.showwarning(
                "Столбцы PDF",
                "Не найден столбец «Наименование товара». "
                "Проверьте заголовки в PDF.",
            )

        self._rows = rows
        self._columns = columns
        self._fill_tree(rows, columns)
        self._count_label.config(text=f"Загружено позиций: {len(rows)}")
        self._status_label.config(text="Готов")


def main() -> None:
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
