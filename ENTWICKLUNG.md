# Entwicklung – PimcoreImport

Hinweise für die Weiterentwicklung des Projekts (Stand: Mai 2026).

## Komponenten

| Datei / Ordner | Rolle |
|----------------|--------|
| `Konvertierung.py` | Kernlogik: Excel-Eingaben lesen, nach Regeln transformieren, nach `out\` schreiben, Eingaben nach `done\` archivieren |
| `Konvertierung_gui.py` | GUI: Drag & Drop, Live-Log, Start der Konvertierung |
| `Konvertierungsregeln *.xlsx`, `Lexikon.xlsx` | Konfiguration und Datentyp-Wörterbuch (im Repo) |
| `in\`, `out\`, `done\` | Laufzeitordner (lokal, in `.gitignore`) |
| `compile.bat` | PyInstaller-Build für Verteilung |
| `Konvertierung.spec`, `Konvertierung_gui.spec` | PyInstaller-Spezifikationen |
| `docs\` | Planungsdokumentation (z. B. OneDrive/SharePoint-Sync) |
| `.cursor\rules\` | Cursor-Projektregeln (u. a. Änderungsfreigabe) |

## Voraussetzungen (Entwicklung)

```bat
py -m pip install openpyxl python-dateutil windnd
```

Optional für PDF-Dokumentation in `docs\`:

```bat
py -m pip install reportlab
py docs\md_to_pdf.py
```

Optional für Build:

```bat
py -m pip install pyinstaller
```

## Lokale Ausführung

**Konsole:**

```bat
py Konvertierung.py
```

**GUI:**

```bat
start_gui.bat
```

bzw. `py Konvertierung_gui.py`

### GUI-Modus (`Konvertierung.py`)

Wenn die GUI die Konvertierung startet, setzt sie die Umgebungsvariable `PIMCORE_GUI=1`. Dann entfallen `cls` und `pause` am Ende des Skripts; die Ausgabe wird ins GUI-Log geleitet.

## Verzeichnisstruktur (Laufzeit)

```
PimcoreImport/
  in/Kurse|Touren|Veranstaltungen/   ← Eingabe-.xlsx
  out/...                             ← konvertierte Ausgabe
  done/...                            ← archivierte Eingaben nach erfolgreicher Verarbeitung
```

Die GUI kopiert per Drag & Drop nur Dateien mit Endung `.xlsx` nach `in\<Kategorie>\`. Der Basisordner ist immer das Verzeichnis von `Konvertierung_gui.py` bzw. bei der kompilierten Version der Ordner der `.exe`.

## Build (PyInstaller)

```bat
compile.bat
```

Erzeugt `dist\Konvertierung_gui\` mit folgender Struktur:

```
Konvertierung_gui.exe          ← GUI
_internal\                   ← Laufzeitbibliotheken der GUI
Konvertierung\
  Konvertierung.exe            ← Konverter (Subprozess)
  _internal\                   ← Laufzeitbibliotheken des Konverters
Konvertierungsregeln *.xlsx
Lexikon.xlsx
in\Kurse|...
```

**Wichtig für den Code:**

- `application_dir()` in `Konvertierung_gui.py` nutzt bei frozen Builds `sys.executable.parent`, nicht `__file__` (sonst landet alles unter `_internal\`).
- Die Konvertierung wird als `Konvertierung\Konvertierung.exe` mit `cwd` = GUI-Ordner gestartet, damit relative Pfade in `Konvertierung.py` (`.\in\`, `.\out\`, Regel-Excel im Projektroot) stimmen.

`Konvertierung.zip` wird erstellt, ist in `.gitignore` und wird nicht versioniert.

## Vereinbarte Arbeitsweise

### Änderungsfreigabe

In `.cursor/rules/aenderungsfreigabe.mdc` ist festgelegt:

- Änderungen an **bestehenden** Dateien (besonders `Konvertierung.py`) nur nach **ausdrücklicher Freigabe** durch den Nutzer.
- **Neue** Dateien (Hilfsskripte, GUI-Erweiterungen, Doku) dürfen ohne diese Freigabe angelegt werden, sofern nicht anders abgesprochen.

### Technische Stolpersteine (GUI)

- **windnd** (Drag & Drop unter Windows): Callbacks dürfen kein Tkinter und kein `after()` aus Hintergrundthreads aufrufen; Kommunikation über `queue` + Polling im Hauptthread.
- **Python 3.14 / GIL:** Konvertierungs-`stdout` nur in einem Reader-Thread lesen; UI-Updates ausschließlich im Tkinter-Hauptthread.
- Nach der Konvertierung sind `in\`-Ordner oft leer (Dateien in `done\`); der Button „Konvertierung starten“ ist erst wieder aktiv, wenn neue `.xlsx` in `in\` liegen.

## Geplante Erweiterungen (Dokumentation)

Siehe `docs/OneDrive-SharePoint-Sync-Ansatz.md` (und PDF) für den Ansatz, Microsoft-Forms-Antworten über OneDrive/SharePoint statt manuellen Browser-Download in den Workflow zu integrieren (z. B. GUI-Button „Forms-Excel übernehmen“).

## Repository

- Öffentliches Repo: [github.com/AndreasReim/PimcoreImport](https://github.com/AndreasReim/PimcoreImport)
- Nicht versioniert: `Archiv/`, `build/`, `dist/`, `out/`, `done/`, `*.zip`, `__pycache__/`
- `Konvertierung.spec` (lokale PyInstaller-Konfiguration für `Konvertierung.py`) ist **versioniert**; bei Anpassungen am Build beide Spec-Dateien und `compile.bat` konsistent halten.

## Kurz-Checkliste vor einem Release

1. Konvertierung mit Test-.xlsx in allen drei Kategorien prüfen.
2. GUI: Drag & Drop, Button-Aktivierung, Log, zweiter Durchlauf nach Archivierung.
3. `compile.bat` ausführen und `dist\Konvertierung_gui\Konvertierung_gui.exe` testen.
4. Bei Änderungen an `Konvertierung.py`: Freigabe und Rückwärtskompatibilität der Excel-Regeln beachten.
