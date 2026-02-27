# csv2xlsx

Ein Rust-basiertes Konsolenprogramm zur Konvertierung von CSV-Dateien in das Microsoft Excel-Format (.xlsx).

## Funktionen

- **Automatische Erkennung**: Erkennt automatisch Zeichenkodierung, Feldtrennzeichen und Anführungszeichen.
- **Header-Unterstützung**: Verwendet standardmäßig die erste Zeile als Feldnamen und formatiert sie fett.
- **Dynamische Blattbenennung**: Das Excel-Arbeitsblatt wird automatisch nach der Eingabe-CSV-Datei benannt.
- **Excel-Limits**: Verarbeitet Dateien, die größer als die maximalen Limits von Excel sind (1.048.576 Zeilen und 16.384 Spalten) mit einer Warnung und Kürzung.
- **Anpassbare Formatierung**: Unterstützt die automatische Anpassung der Spaltenbreite und optionale Tabellenstile.
- **Typerkennung**: Erkennt automatisch numerische Datentypen, um eine korrekte Formatierung in Excel sicherzustellen.

## Installation

Um das Programm zu erstellen, stellen Sie sicher, dass Rust installiert ist, und führen Sie folgenden Befehl aus:

```bash
cargo build --release
```

Die ausführbare Datei finden Sie unter `target/release/csv2xlsx`.

## Verwendung

Grundlegende Verwendung (standardmäßig fette Kopfzeile und automatische Spaltengröße):

```bash
./csv2xlsx input.csv output.xlsx
```

So wenden Sie einen bestimmten Tabellenstil an:

```bash
./csv2xlsx input.csv --table-style medium
```

Wenn keine Ausgabedatei angegeben wird, wird standardmäßig `input.xlsx` verwendet.

### Optionen

| Option | Kürzel | Beschreibung |
|--------|-----------|-------------|
| `--delimiter` | `-d` | Legt das Feldtrennzeichen explizit fest (z. B. `,`, `;`, `	`). |
| `--quote-char`| `-q` | Legt das Anführungszeichen explizit fest (z. B. `"`). |
| `--encoding` | `-e` | Legt die Zeichenkodierung explizit fest (z. B. `utf-8`, `latin1`). |
| `--no-header` | | Behandelt die erste Zeile als Daten anstelle von Spaltenüberschriften. |
| `--escape-char`| `-x` | Legt das Escape-Zeichen fest. |
| `--skip-lines` | `-s` | Anzahl der am Anfang der Datei zu überspringenden Zeilen. |
| `--table-style`| | Wendet einen Standard-Excel-Tabellenstil an. Auswahl: `light`, `medium`, `dark`. |
| `--help` | `-h` | Zeigt die Hilfenachricht an. |

### Beispiele

Konvertieren einer durch Semikolon getrennten Datei:

```bash
./csv2xlsx data.csv data.xlsx --delimiter ";"
```

Konvertieren einer Datei und Anwenden eines dunklen Tabellen-Designs:

```bash
./csv2xlsx data.csv --table-style dark
```

## Lizenz

MIT
