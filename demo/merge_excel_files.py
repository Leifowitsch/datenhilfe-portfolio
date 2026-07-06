from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "sample_data"
OUTPUT_FILE = DATA_DIR / "bereinigte_bestellungen.xlsx"

GREEN = "2F6A58"
DARK_GREEN = "26332F"
LIGHT_GREEN = "E9F0EA"
LINE = "D8D3C6"
AMBER = "B26A1F"
LIGHT_AMBER = "FFF3DF"
TEXT = "202123"
MUTED = "626865"


def load_required_file(filename: str) -> pd.DataFrame:
    path = DATA_DIR / filename
    if not path.exists():
        raise FileNotFoundError(f"{path} fehlt. Bitte zuerst generate_demo_data.py ausführen.")
    return pd.read_excel(path)


def build_note(row: pd.Series) -> str:
    notes = []

    if pd.isna(row.get("kunde")):
        notes.append("Kundendaten fehlen")
    if pd.isna(row.get("email")) or row.get("email") == "":
        notes.append("E-Mail fehlt")
    if pd.isna(row.get("produkt")):
        notes.append("Produktdaten fehlen")
    if pd.isna(row.get("menge")):
        notes.append("Menge fehlt")

    return "; ".join(notes) if notes else "OK"


def display_result_frame(result: pd.DataFrame) -> pd.DataFrame:
    output = result.copy()
    output["datum"] = pd.to_datetime(output["datum"]).dt.date
    output["kunde"] = output["kunde"].fillna("nicht gefunden")
    output["stadt"] = output["stadt"].fillna("")
    output["email"] = output["email"].replace("", pd.NA).fillna("fehlt")
    output["produkt"] = output["produkt"].fillna("nicht gefunden")
    output["kategorie"] = output["kategorie"].fillna("")
    output["menge"] = output["menge"].where(output["menge"].notna(), "")
    output["preis"] = output["preis"].where(output["preis"].notna(), "")
    output["gesamtpreis"] = output["gesamtpreis"].where(output["gesamtpreis"].notna(), "")

    return output.rename(
        columns={
            "bestell_id": "Bestellung",
            "datum": "Datum",
            "kunden_id": "Kunden-ID",
            "kunde": "Kunde",
            "stadt": "Stadt",
            "email": "E-Mail",
            "produkt_id": "Produkt-ID",
            "produkt": "Produkt",
            "kategorie": "Kategorie",
            "menge": "Menge",
            "preis": "Einzelpreis",
            "gesamtpreis": "Gesamtpreis",
            "datenhinweis": "Datenhinweis",
        }
    )[
        [
            "Bestellung",
            "Datum",
            "Kunden-ID",
            "Kunde",
            "Stadt",
            "E-Mail",
            "Produkt-ID",
            "Produkt",
            "Kategorie",
            "Menge",
            "Einzelpreis",
            "Gesamtpreis",
            "Datenhinweis",
        ]
    ]


def normalized_frame(df: pd.DataFrame, columns: dict[str, str]) -> pd.DataFrame:
    output = df.rename(columns=columns).copy()
    return output.where(pd.notna(output), "")


def append_dataframe(ws, df: pd.DataFrame, start_row: int, start_col: int = 1) -> tuple[int, int]:
    for col_index, column in enumerate(df.columns, start_col):
        ws.cell(start_row, col_index, column)

    for row_offset, row in enumerate(df.itertuples(index=False), start_row + 1):
        for col_offset, value in enumerate(row, start_col):
            ws.cell(row_offset, col_offset, value)

    return start_row, start_row + len(df)


def style_table(ws, table_name: str, start_row: int, end_row: int, end_col: int) -> None:
    ref = f"A{start_row}:{get_column_letter(end_col)}{end_row}"
    table = Table(displayName=table_name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium4",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(table)

    header_fill = PatternFill("solid", fgColor=DARK_GREEN)
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[start_row]:
        if cell.column <= end_col:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(vertical="center")


def apply_sheet_layout(ws, widths: dict[str, float]) -> None:
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A5"

    for column, width in widths.items():
        ws.column_dimensions[column].width = width

    thin = Side(style="thin", color=LINE)
    for row in ws.iter_rows():
        for cell in row:
            cell.border = Border(bottom=thin)
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def add_title(ws, title: str, subtitle: str, end_col: int) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    ws["A1"] = title
    ws["A1"].font = Font(size=20, bold=True, color=TEXT)
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 32

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=end_col)
    ws["A2"] = subtitle
    ws["A2"].font = Font(size=11, color=MUTED)
    ws["A2"].alignment = Alignment(wrap_text=True)
    ws.row_dimensions[2].height = 34


def add_summary_card(ws, cell: str, label: str, value: str) -> None:
    label_cell = ws[cell]
    value_cell = ws.cell(label_cell.row + 1, label_cell.column)
    ws.merge_cells(start_row=label_cell.row, start_column=label_cell.column, end_row=label_cell.row, end_column=label_cell.column + 1)
    ws.merge_cells(start_row=value_cell.row, start_column=value_cell.column, end_row=value_cell.row, end_column=value_cell.column + 1)

    label_cell.value = label
    value_cell.value = value

    for row in range(label_cell.row, label_cell.row + 2):
        for col in range(label_cell.column, label_cell.column + 2):
            cell_obj = ws.cell(row, col)
            cell_obj.fill = PatternFill("solid", fgColor=LIGHT_GREEN)
            cell_obj.border = Border(
                top=Side(style="thin", color=LINE),
                right=Side(style="thin", color=LINE),
                bottom=Side(style="thin", color=LINE),
                left=Side(style="thin", color=LINE),
            )

    label_cell.font = Font(color=MUTED, bold=True, size=10)
    value_cell.font = Font(color=TEXT, bold=True, size=16)


def build_workbook(
    result: pd.DataFrame,
    customers: pd.DataFrame,
    products: pd.DataFrame,
    raw_orders: pd.DataFrame,
    duplicate_orders: pd.DataFrame,
    duplicate_count: int,
) -> None:
    wb = Workbook()
    ws_overview = wb.active
    ws_overview.title = "Übersicht"
    ws_overview.sheet_view.showGridLines = False
    ws_overview.freeze_panes = "A10"
    ws_overview.sheet_properties.pageSetUpPr.fitToPage = True

    warning_count = int((result["datenhinweis"] != "OK").sum())
    total_revenue = float(result["gesamtpreis"].fillna(0).sum())

    add_title(
        ws_overview,
        "Demo-Ergebnis: Bereinigte Bestellungen",
        "Fiktive Beispieldaten: Mehrere Tabellen wurden zusammengeführt, Duplikate entfernt und fehlende Angaben sichtbar gemacht.",
        8,
    )
    add_summary_card(ws_overview, "A4", "Eingelesen", f"{len(raw_orders)} Bestellungen")
    add_summary_card(ws_overview, "C4", "Entfernt", f"{duplicate_count} Duplikat")
    add_summary_card(ws_overview, "E4", "Exportiert", f"{len(result)} Zeilen")
    add_summary_card(ws_overview, "G4", "Markiert", f"{warning_count} Hinweise")

    ws_overview["A8"] = "Was gemacht wurde"
    ws_overview["A8"].font = Font(size=14, bold=True, color=TEXT)
    tasks = [
        "Bestellungen aus Januar und Februar zusammengeführt",
        "doppelte Bestellnummern entfernt",
        "Kunden- und Produktdaten ergänzt",
        "fehlende E-Mail-Adressen, Mengen und Zuordnungen markiert",
        "bereinigte Übersicht als eigenes Tabellenblatt erstellt",
    ]
    for index, task in enumerate(tasks, 9):
        ws_overview.cell(index, 1, "•")
        ws_overview.cell(index, 2, task)

    ws_overview["E8"] = "Kurzergebnis"
    ws_overview["E8"].font = Font(size=14, bold=True, color=TEXT)
    overview_values = [
        ("Bestellsumme aus vollständigen Zeilen", total_revenue),
        ("Zeilen ohne Hinweis", int((result["datenhinweis"] == "OK").sum())),
        ("Zeilen mit Datenhinweis", warning_count),
        ("Quelle", "nur fiktive Demo-Daten"),
    ]
    for offset, (label, value) in enumerate(overview_values, 9):
        ws_overview.cell(offset, 5, label)
        ws_overview.cell(offset, 6, value)
    ws_overview["F9"].number_format = '#,##0.00 "€"'

    ws_overview["A16"] = "Blätter in dieser Arbeitsmappe"
    ws_overview["A16"].font = Font(size=14, bold=True, color=TEXT)
    sheets = [
        ("Bereinigte Daten", "fertiges Ergebnis mit Datenhinweisen"),
        ("Bestellungen Rohdaten", "zusammengeführte Original-Bestelllisten"),
        ("Kunden", "Original-Kundenliste"),
        ("Produkte", "Original-Produktliste"),
        ("Entfernte Duplikate", "Bestellungen, die doppelt vorkamen"),
    ]
    for row, (name, note) in enumerate(sheets, 17):
        ws_overview.cell(row, 1, name)
        ws_overview.cell(row, 2, note)

    apply_sheet_layout(ws_overview, {"A": 5, "B": 44, "C": 16, "D": 4, "E": 34, "F": 22, "G": 18, "H": 4})

    result_display = display_result_frame(result)
    ws_result = wb.create_sheet("Bereinigte Daten")
    add_title(
        ws_result,
        "Bereinigte Bestellungen",
        "Zusammengeführt aus Bestell-, Kunden- und Produktdaten. Auffälligkeiten stehen in der Spalte Datenhinweis.",
        len(result_display.columns),
    )
    start_row, end_row = append_dataframe(ws_result, result_display, 4)
    style_table(ws_result, "BereinigteBestellungen", start_row, end_row, len(result_display.columns))
    apply_sheet_layout(
        ws_result,
        {
            "A": 14,
            "B": 13,
            "C": 12,
            "D": 22,
            "E": 14,
            "F": 26,
            "G": 12,
            "H": 22,
            "I": 14,
            "J": 10,
            "K": 12,
            "L": 13,
            "M": 28,
        },
    )
    for row in range(start_row + 1, end_row + 1):
        ws_result.cell(row, 2).number_format = "yyyy-mm-dd"
        ws_result.cell(row, 11).number_format = '#,##0.00 "€"'
        ws_result.cell(row, 12).number_format = '#,##0.00 "€"'
        note_cell = ws_result.cell(row, 13)
        if note_cell.value == "OK":
            note_cell.font = Font(color=GREEN, bold=True)
        else:
            note_cell.fill = PatternFill("solid", fgColor=LIGHT_AMBER)
            note_cell.font = Font(color=AMBER, bold=True)

    raw_display = normalized_frame(
        raw_orders,
        {
            "quelle": "Datei",
            "bestell_id": "Bestellung",
            "datum": "Datum",
            "kunden_id": "Kunden-ID",
            "produkt_id": "Produkt-ID",
            "menge": "Menge",
        },
    )
    raw_display["Datum"] = pd.to_datetime(raw_display["Datum"]).dt.date
    raw_display["Menge"] = raw_display["Menge"].where(raw_display["Menge"].notna(), "")
    ws_raw = wb.create_sheet("Bestellungen Rohdaten")
    add_title(ws_raw, "Originale Bestelllisten", "Unveränderte Bestellungen aus Januar und Februar vor der Bereinigung.", len(raw_display.columns))
    start_row, end_row = append_dataframe(ws_raw, raw_display, 4)
    style_table(ws_raw, "BestellungenRohdaten", start_row, end_row, len(raw_display.columns))
    apply_sheet_layout(ws_raw, {"A": 16, "B": 14, "C": 13, "D": 12, "E": 12, "F": 10})
    for row in range(start_row + 1, end_row + 1):
        ws_raw.cell(row, 3).number_format = "yyyy-mm-dd"

    customers_display = normalized_frame(
        customers,
        {"kunden_id": "Kunden-ID", "kunde": "Kunde", "stadt": "Stadt", "email": "E-Mail"},
    )
    customers_display["E-Mail"] = customers_display["E-Mail"].replace("", "fehlt")
    ws_customers = wb.create_sheet("Kunden")
    add_title(ws_customers, "Originale Kundenliste", "Stammdaten, die den Bestellungen über die Kunden-ID zugeordnet werden.", len(customers_display.columns))
    start_row, end_row = append_dataframe(ws_customers, customers_display, 4)
    style_table(ws_customers, "Kunden", start_row, end_row, len(customers_display.columns))
    apply_sheet_layout(ws_customers, {"A": 14, "B": 24, "C": 14, "D": 28})

    products_display = normalized_frame(
        products,
        {"produkt_id": "Produkt-ID", "produkt": "Produkt", "kategorie": "Kategorie", "preis": "Preis"},
    )
    ws_products = wb.create_sheet("Produkte")
    add_title(ws_products, "Originale Produktliste", "Produktdaten und Preise, die den Bestellungen über die Produkt-ID zugeordnet werden.", len(products_display.columns))
    start_row, end_row = append_dataframe(ws_products, products_display, 4)
    style_table(ws_products, "Produkte", start_row, end_row, len(products_display.columns))
    apply_sheet_layout(ws_products, {"A": 14, "B": 24, "C": 16, "D": 12})
    for row in range(start_row + 1, end_row + 1):
        ws_products.cell(row, 4).number_format = '#,##0.00 "€"'

    duplicate_display = normalized_frame(
        duplicate_orders,
        {
            "quelle": "Datei",
            "bestell_id": "Bestellung",
            "datum": "Datum",
            "kunden_id": "Kunden-ID",
            "produkt_id": "Produkt-ID",
            "menge": "Menge",
        },
    )
    if not duplicate_display.empty:
        duplicate_display["Datum"] = pd.to_datetime(duplicate_display["Datum"]).dt.date
    ws_duplicates = wb.create_sheet("Entfernte Duplikate")
    add_title(ws_duplicates, "Entfernte Duplikate", "Bestellungen, die wegen doppelter Bestellnummer nicht erneut übernommen wurden.", max(len(duplicate_display.columns), 6))
    if duplicate_display.empty:
        duplicate_display = pd.DataFrame([{"Hinweis": "Keine Duplikate gefunden"}])
    start_row, end_row = append_dataframe(ws_duplicates, duplicate_display, 4)
    style_table(ws_duplicates, "EntfernteDuplikate", start_row, end_row, len(duplicate_display.columns))
    apply_sheet_layout(ws_duplicates, {"A": 16, "B": 14, "C": 13, "D": 12, "E": 12, "F": 10})
    for row in range(start_row + 1, end_row + 1):
        ws_duplicates.cell(row, 3).number_format = "yyyy-mm-dd"

    for ws in wb.worksheets:
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    wb.save(OUTPUT_FILE)


def main() -> None:
    customers = load_required_file("kunden.xlsx")
    products = load_required_file("produkte.xlsx")

    order_files = sorted(DATA_DIR.glob("bestellungen_*.xlsx"))
    if not order_files:
        raise FileNotFoundError("Keine Bestell-Dateien gefunden. Bitte zuerst generate_demo_data.py ausführen.")

    raw_frames = []
    for path in order_files:
        frame = pd.read_excel(path)
        frame.insert(0, "quelle", path.name)
        raw_frames.append(frame)

    orders_with_source = pd.concat(raw_frames, ignore_index=True)
    orders = orders_with_source.drop(columns=["quelle"])
    original_count = len(orders)
    duplicate_mask = orders.duplicated(subset=["bestell_id"], keep="first")
    duplicate_orders = orders_with_source.loc[duplicate_mask].reset_index(drop=True)
    orders = orders.loc[~duplicate_mask].copy()
    duplicate_count = original_count - len(orders)

    result = (
        orders.merge(customers, on="kunden_id", how="left")
        .merge(products, on="produkt_id", how="left")
        .sort_values("bestell_id")
        .reset_index(drop=True)
    )

    result["gesamtpreis"] = result["menge"] * result["preis"]
    result["datenhinweis"] = result.apply(build_note, axis=1)

    build_workbook(
        result=result,
        customers=customers,
        products=products,
        raw_orders=orders_with_source,
        duplicate_orders=duplicate_orders,
        duplicate_count=duplicate_count,
    )

    print(f"{len(result)} bereinigte Bestellungen exportiert: {OUTPUT_FILE}")
    print(f"{duplicate_count} doppelte Bestellung(en) entfernt.")
    print(f"{(result['datenhinweis'] != 'OK').sum()} Zeile(n) mit Datenhinweis markiert.")


if __name__ == "__main__":
    main()
