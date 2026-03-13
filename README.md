# SP TreeSize – SharePoint Speicher & Management Tool

Eigenständiges Python/PySide6-Tool zum Analysieren von SharePoint-Speicher,
Erstellen von Management-Reports und Identifizieren von Archivierungskandidaten.

---

## Features

- **Site-Übersicht** – alle SharePoint-Sites des Tenants laden (via Graph API)
- **TreeSize-Analyse** – alle Bibliotheken einer Site analysieren (Ordner, Dateien, Größen)
- **Interaktiver Ordnerbaum** – aufklappbar, sortierbar, Suche
- **Top-Dateien-Ansicht** – größte Dateien auf einen Blick
- **Management Report** (Excel) mit 4 Sheets:
  - Übersicht / KPIs
  - Verzeichnisse nach Größe
  - Auswertung nach Bibliothek
  - Altersanalyse (wann zuletzt geändert, Archivierungskandidaten)
- **Rohdaten-Export** – Excel + CSV (alle Dateien inkl. Datumfelder)
- **Windows EXE** – via PyInstaller als Einzeldatei verteilbar

---

## Voraussetzungen

### Python
- Python 3.11 oder 3.12

### PowerShell
- **PowerShell 7+** (`pwsh`) muss installiert sein
- Modul **PnP.PowerShell** wird für die Ordner-Analyse benötigt:
  ```powershell
  Install-Module PnP.PowerShell -Scope CurrentUser
  ```

### Azure App Registration
In deinem Azure-Tenant eine App Registration anlegen:

| Einstellung | Wert |
|---|---|
| Typ | Public Client / Native |
| Redirect URI | `https://login.microsoftonline.com/common/oauth2/nativeclient` |
| Berechtigungen | `User.Read`, `Sites.Read.All` (Graph Delegated) |
| | `AllSites.Manage` (SharePoint Delegated, für Versionsgrößen) |

---

## Installation

```bash
# Repository klonen / entpacken
cd SharePointReport

# Virtuelle Umgebung
python -m venv .venv
.venv\Scripts\activate        # Windows
source .venv/bin/activate     # macOS/Linux

# Abhängigkeiten
pip install -r requirements.txt

# Konfiguration
copy .env.example .env        # Windows
cp .env.example .env          # macOS/Linux
# → Tenant-ID und Client-ID in .env eintragen
```

---

## Starten

```bash
python app.py
```

---

## Windows EXE bauen

```bash
pip install pyinstaller
pyinstaller SPTreeSize.spec --noconfirm
```

Die fertige EXE liegt unter `dist/SPTreeSize.exe`.  
Neben der EXE muss ein `scripts/`-Ordner mit den `.ps1`-Dateien liegen
(wird vom Spec-File automatisch kopiert).  
Die `.env`-Datei ebenfalls neben die EXE legen.

---

## Projektstruktur

```
sp_treesize/
├── app.py                        # Einstiegspunkt
├── SPTreeSize.spec               # PyInstaller Build
├── requirements.txt
├── .env.example                  # Konfigurations-Vorlage
├── core/
│   ├── config.py                 # .env Loader, Konstanten
│   ├── auth.py                   # MSAL Device-Flow Auth
│   ├── sharepoint_treesize.py    # Datenklassen + PS-Runner
│   └── report_export.py          # Excel-Export (Rohdaten + Management Report)
├── ui/
│   ├── main_window.py            # Hauptfenster
│   ├── tabs/
│   │   └── sharepoint_tab.py     # Haupt-Tab (TreeSize + Reports)
│   └── widgets/
│       └── workers.py            # QThread Worker
└── scripts/
    ├── sharepoint_treesize.ps1   # Ordner+Datei-Analyse via Graph API
    ├── sharepoint_sites.ps1      # Sites-Liste
    └── sharepoint_diagnose.ps1   # Diagnose (Drives/Listen)
```

---

## Erweiterungsideen

- **Multi-Site-Vergleich** – mehrere Sites gleichzeitig analysieren
- **Scheduled Reports** – geplante Ausführung ohne GUI (CLI-Modus)
- **E-Mail-Versand** – Report automatisch per Mail verschicken
- **Delta-Tracking** – Veränderungen über Zeit verfolgen
- **Power BI Export** – Daten für Power BI aufbereiten
