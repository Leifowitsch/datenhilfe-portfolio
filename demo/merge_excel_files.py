from pathlib import Path

import pandas as pd


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "sample_data"
OUTPUT_FILE = DATA_DIR / "bereinigte_bestellungen.xlsx"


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


def main() -> None:
    customers = load_required_file("kunden.xlsx")
    products = load_required_file("produkte.xlsx")

    order_files = sorted(DATA_DIR.glob("bestellungen_*.xlsx"))
    if not order_files:
        raise FileNotFoundError("Keine Bestell-Dateien gefunden. Bitte zuerst generate_demo_data.py ausführen.")

    orders = pd.concat((pd.read_excel(path) for path in order_files), ignore_index=True)
    original_count = len(orders)
    orders = orders.drop_duplicates(subset=["bestell_id"], keep="first")
    duplicate_count = original_count - len(orders)

    result = (
        orders.merge(customers, on="kunden_id", how="left")
        .merge(products, on="produkt_id", how="left")
        .sort_values("bestell_id")
        .reset_index(drop=True)
    )

    result["gesamtpreis"] = result["menge"] * result["preis"]
    result["datenhinweis"] = result.apply(build_note, axis=1)

    columns = [
        "bestell_id",
        "datum",
        "kunden_id",
        "kunde",
        "stadt",
        "email",
        "produkt_id",
        "produkt",
        "kategorie",
        "menge",
        "preis",
        "gesamtpreis",
        "datenhinweis",
    ]
    result[columns].to_excel(OUTPUT_FILE, index=False)

    print(f"{len(result)} bereinigte Bestellungen exportiert: {OUTPUT_FILE}")
    print(f"{duplicate_count} doppelte Bestellung(en) entfernt.")
    print(f"{(result['datenhinweis'] != 'OK').sum()} Zeile(n) mit Datenhinweis markiert.")


if __name__ == "__main__":
    main()
