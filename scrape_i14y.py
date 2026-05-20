"""
Scraper für den I14Y Metadatenkatalog (https://www.i14y.admin.ch/de/catalog/all)
Nutzt die interne REST-API direkt — kein Browser-Rendering nötig.
"""

import urllib.request
import json
import xlsxwriter

API_URL = "https://input-backend.i14y.c.bfs.admin.ch/api/Catalog/search"
BASE_URL = "https://www.i14y.admin.ch/de/catalog"
OUTPUT_FILE = "i14y_catalog.xlsx"

TYPE_PATH = {
    "Dataset":      "datasets",
    "PublicService": "publicservices",
    "DataService":  "dataservices",
    "Concept":      "concepts",
    "MappingTable": "mappingtables",
}

# --- Hilfsfunktionen ---

def fetch_all_items() -> list[dict]:
    """Lädt alle Katalogobjekte in einem einzigen API-Request."""
    url = f"{API_URL}?page=1&pageSize=10000"
    req = urllib.request.Request(url, headers={"Accept": "application/json"})
    with urllib.request.urlopen(req, timeout=60) as r:
        return json.loads(r.read())


def ml(field: dict | None, lang: str) -> str:
    """Extrahiert einen Sprachwert aus einem mehrsprachigen Objekt."""
    if not field:
        return ""
    return field.get(lang) or ""


def build_url(item: dict) -> str:
    path = TYPE_PATH.get(item["type"], "datasets")
    identifier = item["identifiers"][0] if item.get("identifiers") else item["id"]
    return f"{BASE_URL}/{path}/{identifier}"


def join_names(items: list[dict], lang: str = "de") -> str:
    """Gibt Listenelemente mit name-Feld als kommagetrennte Zeichenkette zurück."""
    return ", ".join(
        ml(i.get("name"), lang) or i.get("code", "")
        for i in items
        if i
    )


# --- Zeilenextraktion pro Typ ---

def common_row(item: dict) -> dict:
    return {
        "ID":                  item["id"],
        "Titel_DE":            ml(item.get("title"), "de"),
        "Titel_EN":            ml(item.get("title"), "en"),
        "Titel_FR":            ml(item.get("title"), "fr"),
        "Beschreibung_DE":     ml(item.get("description"), "de"),
        "Beschreibung_EN":     ml(item.get("description"), "en"),
        "Herausgeber_DE":      ml(item.get("publisherName"), "de"),
        "Identifier":          item["identifiers"][0] if item.get("identifiers") else "",
        "URL":                 build_url(item),
        "Registrierungsstatus": item.get("registrationStatus", ""),
        "Themen_DE":           join_names(item.get("themes") or []),
    }


def row_dataset(item: dict) -> dict:
    row = common_row(item)
    ar = item.get("accessRights") or {}
    row["Zugriffsrechte"] = ar.get("code", "")
    row["Struktur"]       = item.get("structure", "")
    row["Version"]        = item.get("version", "")
    return row


def row_concept(item: dict) -> dict:
    row = common_row(item)
    row["Konzeptwerttyp"] = item.get("conceptValueType", "")
    row["Version"]        = item.get("version", "")
    row["Gültig_ab"]      = (item.get("validFrom") or "")[:10]
    row["Gültig_bis"]     = (item.get("validTo") or "")[:10]
    return row


def row_publicservice(item: dict) -> dict:
    row = common_row(item)
    row["Geschäftsereignisse_DE"] = join_names(item.get("businessEvents") or [])
    row["Lebensereignisse_DE"]    = join_names(item.get("lifeEvents") or [])
    return row


def row_dataservice(item: dict) -> dict:
    row = common_row(item)
    ar = item.get("accessRights") or {}
    row["Zugriffsrechte"] = ar.get("code", "")
    row["Version"]        = item.get("version", "")
    return row


def row_mappingtable(item: dict) -> dict:
    row = common_row(item)
    row["Version"]   = item.get("version", "")
    row["Gültig_ab"] = (item.get("validFrom") or "")[:10]
    row["Gültig_bis"] = (item.get("validTo") or "")[:10]
    return row


ROW_BUILDER = {
    "Dataset":       row_dataset,
    "Concept":       row_concept,
    "PublicService": row_publicservice,
    "DataService":   row_dataservice,
    "MappingTable":  row_mappingtable,
}

SHEET_CONFIG = [
    ("Datensätze",        "Dataset",       [
        "ID", "Titel_DE", "Titel_EN", "Titel_FR",
        "Beschreibung_DE", "Beschreibung_EN",
        "Herausgeber_DE", "Identifier", "URL",
        "Registrierungsstatus", "Themen_DE",
        "Zugriffsrechte", "Struktur", "Version",
    ]),
    ("Konzepte",          "Concept",       [
        "ID", "Titel_DE", "Titel_EN", "Titel_FR",
        "Beschreibung_DE", "Beschreibung_EN",
        "Herausgeber_DE", "Identifier", "URL",
        "Registrierungsstatus", "Themen_DE",
        "Konzeptwerttyp", "Version", "Gültig_ab", "Gültig_bis",
    ]),
    ("Behördenleistungen","PublicService", [
        "ID", "Titel_DE", "Titel_EN", "Titel_FR",
        "Beschreibung_DE", "Beschreibung_EN",
        "Herausgeber_DE", "Identifier", "URL",
        "Registrierungsstatus", "Themen_DE",
        "Geschäftsereignisse_DE", "Lebensereignisse_DE",
    ]),
    ("APIs",              "DataService",   [
        "ID", "Titel_DE", "Titel_EN", "Titel_FR",
        "Beschreibung_DE", "Beschreibung_EN",
        "Herausgeber_DE", "Identifier", "URL",
        "Registrierungsstatus", "Themen_DE",
        "Zugriffsrechte", "Version",
    ]),
    ("Mapping-Tabellen",  "MappingTable",  [
        "ID", "Titel_DE", "Titel_EN", "Titel_FR",
        "Beschreibung_DE", "Beschreibung_EN",
        "Herausgeber_DE", "Identifier", "URL",
        "Registrierungsstatus", "Themen_DE",
        "Version", "Gültig_ab", "Gültig_bis",
    ]),
]

COL_WIDTHS = {
    "ID":                    36,
    "Titel_DE":              45,
    "Titel_EN":              45,
    "Titel_FR":              45,
    "Beschreibung_DE":       70,
    "Beschreibung_EN":       70,
    "Herausgeber_DE":        45,
    "Identifier":            30,
    "URL":                   60,
    "Registrierungsstatus":  18,
    "Themen_DE":             40,
    "Zugriffsrechte":        16,
    "Struktur":              18,
    "Version":               10,
    "Konzeptwerttyp":        14,
    "Gültig_ab":             12,
    "Gültig_bis":            12,
    "Geschäftsereignisse_DE": 50,
    "Lebensereignisse_DE":   50,
}


def write_xlsx(by_type: dict[str, list[dict]], filename: str) -> None:
    wb = xlsxwriter.Workbook(filename)

    hdr_fmt = wb.add_format({
        "bold": True, "bg_color": "#003366", "font_color": "#FFFFFF",
        "border": 1, "valign": "vcenter",
    })
    cell_fmt = wb.add_format({"text_wrap": True, "valign": "top", "border": 1})
    url_fmt  = wb.add_format({
        "text_wrap": False, "valign": "top", "border": 1,
        "font_color": "#0563C1", "underline": True,
    })

    for sheet_name, type_key, columns in SHEET_CONFIG:
        rows = by_type.get(type_key, [])
        ws = wb.add_worksheet(sheet_name)
        ws.freeze_panes(1, 0)
        ws.set_row(0, 20)

        for col, name in enumerate(columns):
            ws.write(0, col, name, hdr_fmt)
            ws.set_column(col, col, COL_WIDTHS.get(name, 20))

        for r, row in enumerate(rows, start=1):
            for col, key in enumerate(columns):
                val = row.get(key, "")
                if key == "URL" and val:
                    ws.write_url(r, col, val, url_fmt, row.get("Titel_DE") or val)
                else:
                    ws.write(r, col, val, cell_fmt)

        print(f"  Sheet '{sheet_name}': {len(rows)} Zeilen")

    wb.close()


def main() -> None:
    print("Lade alle Katalogobjekte von der API …")
    items = fetch_all_items()
    print(f"  {len(items)} Objekte geladen")

    by_type: dict[str, list[dict]] = {}
    for item in items:
        t = item.get("type", "Unknown")
        builder = ROW_BUILDER.get(t)
        if builder:
            by_type.setdefault(t, []).append(builder(item))
        else:
            print(f"  Unbekannter Typ: {t}")

    print("\nTypen-Übersicht:")
    for t, rows in by_type.items():
        print(f"  {t}: {len(rows)}")

    print(f"\nSchreibe '{OUTPUT_FILE}' …")
    write_xlsx(by_type, OUTPUT_FILE)
    print("Fertig.")


if __name__ == "__main__":
    main()
