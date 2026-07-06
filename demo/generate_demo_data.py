from pathlib import Path

import pandas as pd


OUTPUT_DIR = Path(__file__).resolve().parent / "sample_data"


def write_excel_file(data: list[dict], filename: str) -> None:
    df = pd.DataFrame(data)
    df.to_excel(OUTPUT_DIR / filename, index=False)


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    customers = [
        {"kunden_id": "K-1001", "kunde": "Meyer Bürobedarf", "stadt": "Hamburg", "email": "kontakt@meyer-demo.de"},
        {"kunden_id": "K-1002", "kunde": "Studio Nord", "stadt": "Hamburg", "email": ""},
        {"kunden_id": "K-1003", "kunde": "Kiez Café", "stadt": "Hamburg", "email": "info@kiezcafe-demo.de"},
        {"kunden_id": "K-1004", "kunde": "Elbe Werkstatt", "stadt": "Lüneburg", "email": "auftrag@elbe-demo.de"},
    ]

    products = [
        {"produkt_id": "P-2001", "produkt": "Ordner A4", "kategorie": "Büro", "preis": 3.40},
        {"produkt_id": "P-2002", "produkt": "Etikettenbogen", "kategorie": "Büro", "preis": 6.90},
        {"produkt_id": "P-2003", "produkt": "Kaffeebohnen 1 kg", "kategorie": "Gastro", "preis": 18.50},
        {"produkt_id": "P-2004", "produkt": "Reinigungstücher", "kategorie": "Betrieb", "preis": 9.20},
    ]

    orders_january = [
        {"bestell_id": "B-3001", "datum": "2026-01-05", "kunden_id": "K-1001", "produkt_id": "P-2001", "menge": 12},
        {"bestell_id": "B-3002", "datum": "2026-01-09", "kunden_id": "K-1002", "produkt_id": "P-2002", "menge": 4},
        {"bestell_id": "B-3003", "datum": "2026-01-15", "kunden_id": "K-1003", "produkt_id": "P-2003", "menge": 3},
        {"bestell_id": "B-3004", "datum": "2026-01-21", "kunden_id": "K-9999", "produkt_id": "P-2004", "menge": 8},
    ]

    orders_february = [
        {"bestell_id": "B-3003", "datum": "2026-01-15", "kunden_id": "K-1003", "produkt_id": "P-2003", "menge": 3},
        {"bestell_id": "B-3005", "datum": "2026-02-03", "kunden_id": "K-1004", "produkt_id": "P-2004", "menge": 10},
        {"bestell_id": "B-3006", "datum": "2026-02-11", "kunden_id": "K-1001", "produkt_id": "P-9999", "menge": 2},
        {"bestell_id": "B-3007", "datum": "2026-02-18", "kunden_id": "K-1002", "produkt_id": "P-2001", "menge": None},
    ]

    write_excel_file(customers, "kunden.xlsx")
    write_excel_file(products, "produkte.xlsx")
    write_excel_file(orders_january, "bestellungen_januar.xlsx")
    write_excel_file(orders_february, "bestellungen_februar.xlsx")

    print(f"Demo-Daten wurden in {OUTPUT_DIR} erstellt.")


if __name__ == "__main__":
    main()
