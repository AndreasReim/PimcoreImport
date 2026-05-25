# OneDrive/SharePoint-Sync – Ansatz für PimcoreImport

Dokumentation zur späteren Entwicklung (Stand: Mai 2026)

---

## Kernidee

Microsoft Forms speichert Antworten nicht nur als Download im Browser, sondern kann eine **lebende Excel-Arbeitsmappe** in **OneDrive for Business** oder **SharePoint** anlegen. PimcoreImport arbeitet mit **dieser Datei** – nicht mit der Forms-Webseite.

---

## Was Microsoft im Hintergrund macht

Auf der Responses-Seite gibt es typischerweise:

- **„In Excel öffnen“** / **„Kopie in Excel herunterladen“**

Beim ersten Mal (bzw. bei Verknüpfung):

1. Forms erstellt oder verknüpft eine **`.xlsx` in der Cloud** (OneDrive des Formular-Besitzers oder Dokumentbibliothek einer Microsoft-365-Gruppe).
2. Jede **neue Antwort** aktualisiert diese Datei (Zeilen werden angehängt bzw. die Tabelle wächst).
3. Der Button im Browser öffnet/downloadet im Grunde **diese Cloud-Datei** – nicht eine anonyme URL ohne Login.

**Ablauf (Übersicht):**

```
Microsoft Formular → neue Antworten → OneDrive/SharePoint (Antworten.xlsx)
    → OneDrive-Client (Sync-Ordner) → Kopie nach in\Kurse|... → GUI → Konvertierung.py
```

Referenz: [Microsoft Support – Formularantworten exportieren](https://support.microsoft.com/en-us/forms/how-do-i-export-my-form-responses)

---

## Einmalige Einrichtung (pro Formular / Kategorie)

### 1. Excel-Verknüpfung herstellen

- Formular in Microsoft Forms öffnen (Design- oder Antworten-Ansicht).
- Tab **Antworten** → **In Excel öffnen** (oder vergleichbarer Export).
- Merken, **wo** die Datei landet, z. B.:
  - `OneDrive – DAV\Microsoft Forms\Kurse 2026\…xlsx`
  - oder SharePoint: `https://…/sites/…/Shared Documents/Forms/…xlsx`

**Wichtig:** Pfad und Dateiname **festhalten** – die GUI braucht später eine klare Quelle.

### 2. OneDrive-Sync auf dem PC aktivieren

- **OneDrive for Business**-Client (mit dem DAV-Konto angemeldet).
- Der Cloud-Ordner erscheint lokal, z. B.:
  - `C:\Users\<Benutzer>\OneDrive - DAV\…`

Ohne Sync: Datei nur im Browser sichtbar, **kein** zuverlässiger lokaler Pfad für `Konvertierung.py`.

### 3. Bezug zu den `in\`-Ordnern

`Konvertierung.py` erwartet Dateien in:

| Kategorie        | Ordner                    |
|------------------|---------------------------|
| Kurse            | `.\in\Kurse\*.xlsx`       |
| Touren           | `.\in\Touren\*.xlsx`      |
| Veranstaltungen  | `.\in\Veranstaltungen\*.xlsx` |

Die Forms-Excel-Datei liegt **nicht** automatisch dort. Es braucht einen **Übergangsschritt**:

| Variante | Beschreibung |
|----------|--------------|
| **A – Manuell** | Nach Sync: Datei aus OneDrive-Ordner in `in\Kurse` kopieren (Explorer oder Drag & Drop in die GUI). |
| **B – Kopier-Skript** | Kleines Skript/Button: „Aktuelle Forms-Excel nach `in\Kurse` kopieren“ (Quellpfad in Config). |
| **C – Überwachung** | Datei-Watcher: bei Änderung der OneDrive-`.xlsx` → Kopie nach `in\…` (Vorsicht: Dateisperre durch Excel). |
| **D – Symlink/Junction** | Technisch möglich, aber riskant – für Excel meist **nicht** empfohlen. |

Für den Start reicht **A oder B**; **C** erst bei häufigem, wiederkehrendem Abruf.

---

## Typischer Arbeitsablauf (Alltag)

1. Vereinsmitglied füllt **Microsoft Forms** aus.
2. Antwort erscheint in Forms; die **Cloud-Excel** wird aktualisiert (nach Sync-Verzögerung, oft Sekunden bis Minuten).
3. OneDrive-Client synchronisiert die `.xlsx` lokal.
4. Datei **kopieren** nach `in\Kurse` (oder Skript/GUI macht das).
5. **PimcoreImport-GUI**: Button „Konvertierung starten“.
6. `Konvertierung.py` verarbeitet alle `.xlsx` in `in\…`, schreibt nach `out\…`, verschiebt Eingaben nach `done\…`.

Der manuelle Schritt ist dann nur noch **Kopieren** (oder ein Klick „Übernehmen“), nicht mehr Login auf Forms + Download im Browser.

---

## Mehrere Formulare (Kurse / Touren / Veranstaltungen)

Pro Kategorie typischerweise:

- **ein Formular** → **eine** Antworten-Excel in OneDrive
- in einer `config.json` oder GUI-Einstellung z. B.:

```
forms_excel_kurse   = C:\Users\...\OneDrive - DAV\...\Kurse-Antworten.xlsx
forms_excel_touren  = ...\Touren-Antworten.xlsx
ziel_in_kurse       = .\in\Kurse\
```

Beim „Übernehmen“: Kopie mit festem Zielnamen oder mit Datum im Namen (analog zu Archivierung in `done\`).

---

## SharePoint statt persönliches OneDrive

Wenn das Formular einer **M365-Gruppe** / **Team** gehört:

- Excel liegt in einer **SharePoint-Dokumentbibliothek**.
- Sync über „**Zu OneDrive hinzufügen**“ oder Zugriff online.
- Für Automatisierung: **lokaler Sync-Pfad** oder später **Microsoft Graph** (`/drive/items/{id}/content`).

Vorteil SharePoint: mehrere Berechtigte, zentrale Ablage für den DAV.

---

## Optional: Graph statt OneDrive-Client

Statt Desktop-Sync kann ein Skript mit **Microsoft Graph** die Datei laden:

- App-Registrierung mit `Files.Read` / `Sites.Read.All`
- Datei per Pfad oder Item-ID aus OneDrive/SharePoint holen
- nach `in\…` speichern

Offiziell und stabiler als undokumentierte Forms-API. Referenz: [Microsoft Graph – Excel](https://learn.microsoft.com/en-us/graph/api/resources/excel?view=graph-rest-1.0)

---

## Vorteile

| Punkt | Nutzen |
|--------|--------|
| **Offiziell von Microsoft** | Entspricht „In Excel öffnen“ – kein undokumentiertes Forms-API. |
| **Gleiches Excel-Layout** | Spalten/Struktur wie Forms-Export – passt oft zu Konvertierungsregeln. |
| **Weniger manueller Aufwand** | Mit Kopier-Skript: nur noch „Übernehmen“ + Konvertierung. |
| **Weniger Mapping als Forms-JSON** | Kein Nachbau der Excel-Struktur aus JSON. |
| **IT-freundlich** | Standard M365, Speicher im Tenant. |

---

## Nachteile

| Punkt | Risiko |
|--------|--------|
| **Sync-Verzögerung** | Datei lokal noch nicht aktuell. |
| **Datei gesperrt** | Excel/OneDrive hält `.xlsx` offen → Kopie schlägt fehl. |
| **Pfad pro Rechner** | OneDrive-Pfad benutzerabhängig → Config pro Arbeitsplatz. |
| **Mehrere Formulare** | Drei Cloud-Dateien, drei Quellpfade pflegen. |
| **Einmalige Einrichtung** | „In Excel öffnen“ muss einmal eingerichtet sein. |
| **Konflikte** | Gleichzeitiges Bearbeiten + Kopie kann Sync-Warnungen erzeugen. |

---

## Vergleich: Sync vs. Forms-API

| | OneDrive/SharePoint-Sync | Forms-API + OAuth |
|--|--------------------------|-------------------|
| Excel-Format | wie UI-Export | selbst bauen |
| API-Stabilität | hoch (Speicher) | mittel (inoffiziell) |
| Setup | OneDrive + Pfade | Azure App + Token |
| Automatisierung | Kopier-Skript reicht oft | vollständig headless möglich |
| Abhängigkeit | Sync-Client / Netz | nur HTTPS |

---

## Empfohlene Stufen für PimcoreImport

1. **Stufe 1:** Pro Kategorie Forms-Excel in OneDrive verknüpfen, Sync prüfen, manuell nach `in\…` kopieren, bestehende GUI nutzen.
2. **Stufe 2:** Button in der GUI: „Forms-Excel übernehmen“ (Config-Pfad → Kopie nach `in\…`, Button „Konvertierung starten“ aktivieren).
3. **Stufe 3 (optional):** Graph-Download ohne lokalen Sync, wenn IT das bevorzugt.

---

## Offene Klärungspunkte

- Liegt jedes Formular (Kurse/Touren/Veranstaltungen) in **einem** DAV-OneDrive/SharePoint?
- Wer ist **Besitzer** des Formulars (bestimmt Speicherort)?
- Soll die übernommene Datei **immer überschrieben** werden oder mit Datum im Namen archiviert werden?

---

*Erstellt im Rahmen der PimcoreImport-Entwicklung.*
