# PimcoreImport

Konvertierungsskript für DAV-Pimcore-Importe: Excel-Abfrageformulare werden anhand der Konvertierungsregeln in Pimcore-kompatible Arbeitsmappen umgewandelt.

## Voraussetzungen

- Python 3 mit `openpyxl` und `python-dateutil`
- Optional: PyInstaller und 7-Zip für den Build (`compile.bat`)

## Verzeichnisstruktur

| Ordner | Zweck |
|--------|--------|
| `in/` | Eingangsdateien (Kurse, Touren, Veranstaltungen) |
| `out/` | Konvertierte Ausgabe (lokal, nicht versioniert) |
| `done/` | Archivierte Eingangsdateien (lokal, nicht versioniert) |

## Nutzung

```bash
python Konvertierung.py
```

Build der ausführbaren Version:

```bat
compile.bat
```
