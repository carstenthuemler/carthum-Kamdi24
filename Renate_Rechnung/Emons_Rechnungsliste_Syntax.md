# Emons Rechnungsliste (CSV) – Syntaxbeschreibung für die automatische Rechnungsprüfung

> Diese Datei beschreibt Aufbau und Bedeutung der von Emons gelieferten Rechnungslisten
> im CSV-Format, damit eine KI die einzelnen Sendungen auslesen und gegen den vereinbarten
> Tarif (siehe `Emons_Tarif_822992_Pruefgrundlage.md`) prüfen kann.

---

## 1. Technische Eckdaten

| Eigenschaft | Wert |
|---|---|
| Format | CSV |
| Trennzeichen (Delimiter) | Semikolon `;` |
| Textqualifizierer | keiner (Felder sind **nicht** in Anführungszeichen) |
| Zeichenkodierung | **ISO-8859-1 (Latin-1)** – nicht UTF-8 |
| Zeilenende | CRLF (`\r\n`) |
| Kopfzeile | Ja, genau 1 Kopfzeile mit Spaltennamen |
| Spaltenanzahl | **53** (fix) |
| Datensatz je Zeile | **eine Sendung** (= ein Beleg/eine Position) |
| Datei = | eine Rechnungsliste, die mehrere Sendungen/Belege enthalten kann |

**Dateiname:** `Emons_Rechnungsliste_<Zeitstempel>_<Listen-ID>.CSV`
z. B. `Emons_Rechnungsliste_17062026060021_0004415962.CSV`
- `<Zeitstempel>` = Export-Zeitpunkt im Format `TTMMJJJJhhmmss` (hier: 17.06.2026, 06:00:21)
- `<Listen-ID>` = laufende 10-stellige Nummer der Rechnungsliste
*(Interpretation aus den Beispielen abgeleitet.)*

---

## 2. Werteformate (wichtig für das Parsing)

- **Dezimaltrennzeichen:** Komma (`,`). Beispiel: `43,9` = 43,90 €. **Kein** Tausendertrennzeichen in den Beispielen.
- **Ganze Beträge** werden ohne Nachkommastellen geschrieben: `0`, `75`, `40`.
- **Währung:** EUR (nicht im Feld ausgewiesen).
- **Gewichte:** in kg, ganzzahlig (`GEWICHT_WIRK`, `GEWICHT_FPFL`).
- **Volumen (`AUSLASTUNG`):** Format `' 0000,960 CBM'` – führendes Leerzeichen, 4-stellig nullgefüllt, Komma als Dezimaltrennzeichen, Einheit `CBM` (= m³).
- **Leere Felder:** kommen vor (z. B. `PROJEKTNUMMER`, `PRODUKT`, teils `REFERENZ`).
- **Negative Werte / Gutschriften:** in den Beispielen nicht vorhanden.

### Achtung: zwei verschiedene Datumsformate in derselben Datei
| Spalte | Format | Beispiel |
|---|---|---|
| `BELEGDATUM` | `TT.MM.JJJJ` (deutsch) | `12.06.2026` |
| `AUFTRAGSDATUM` | `JJJJ-MM-TT` (ISO) | `2026-05-08` |

---

## 3. Spaltenreferenz (in Dateireihenfolge)

| # | Spalte | Bedeutung | Format / Beispiel | Hinweis |
|---|---|---|---|---|
| 1 | `BELEGNR` | Rechnungs-/Belegnummer | 10-stellig, führende Nullen, z. B. `0230867994` | |
| 2 | `BELEGDATUM` | Rechnungsdatum | `TT.MM.JJJJ` | |
| 3 | `AUFTRAGSNR` | Auftragsnummer (Emons) | 10-stellig, z. B. `2308444379` | |
| 4 | `AUFTRAGSDATUM` | Auftragsdatum | `JJJJ-MM-TT` (ISO) | |
| 5 | `PROJEKTNUMMER` | Projektnummer | in Beispielen leer | |
| 6 | `VERSENDER` | Versender | Text | **Richtungskennung** – siehe Abschnitt 4 |
| 7 | `VERS_LKZ` | Versenderland | nationales Kfz-Kürzel, z. B. `D` | nicht ISO – siehe Abschnitt 6 |
| 8 | `VERS_PLZ` | Versender-PLZ | 5-stellig inkl. führender 0, z. B. `01237` | als Text einlesen (Excel blendet 0 aus) – siehe Abschnitt 6 |
| 9 | `VERS_ORT` | Versenderort | Text | |
| 10 | `EMPFAENGER` | Empfänger | Text | bei Retoure = „Schindler + Hofmann GmbH & Co.KG" |
| 11 | `EMPF_LKZ` | Empfängerland | nationales Kfz-Kürzel, z. B. `F`, `A`, `H`, `DK`, `D` | nicht ISO – siehe Abschnitt 6 |
| 12 | `EMPF_PLZ` | Empfänger-PLZ | landesüblich, z. B. `64140`, `2120`; innerdeutsch 5-stellig inkl. führender 0 | als Text einlesen |
| 13 | `EMPF_ORT` | Empfängerort | Text | |
| 14 | `ENTFERNUNG` | Entfernung in km | ganzzahlig, z. B. `673` | |
| 15 | `MARKIERUNG` | Markierung/Kennzeichen | Freitext | |
| 16 | `REFERENZ` | Referenz | meist `#`+Bestell-/Auftrags-ID | |
| 17 | `REFERENZ_2` | Zweite Referenz | meist `#`+Artikel/SKU | |
| 18 | `PRODUKT` | Premium-/Terminprodukt-Name | z. B. `Roter Punkt`; **leer = Standardversand** | Zuschlag steht in `TERMINPRODUKT` |
| 19 | `FRANKATUR` | Frankatur/Lieferkondition | Ausgang: `DDU`, `Frei Haus` oder `DAP`; Retoure: `unfrei` | korreliert mit Richtung – Abschnitt 4 |
| 20 | `ANZAHL` | Anzahl Packstücke/Einheiten | ganzzahlig | **Fracht-Multiplikator:** `FRACHT` = `ANZAHL` × Einheitspreis; Gewichtsklasse bestimmt sich aus `GEWICHT_FPFL / ANZAHL` |
| 21 | `AUSLASTUNG` | Volumen | `' 0000,960 CBM'` (m³) | nur teils befüllt |
| 22 | `INHALT` | Inhaltsbeschreibung | Freitext | Format in der Praxis: `<Artikelnummer>/<Marke Modell>`, z. B. `END8044/Enders Hyde` oder nur Marke+Modell, z. B. `WEBER GASGRILL SPIRIT EPX-325`. Enthält **keine** generischen Produktbegriffe wie „Kaminofen" – Klassifikation erfolgt über Stichworte **und** Markennamen (siehe Prüflogik Abschnitt 6.3) |
| 23 | `GEWICHT_WIRK` | tatsächliches Gewicht | kg | |
| 24 | `GEWICHT_FPFL` | **frachtpflichtiges Gewicht** | kg | **maßgeblich für die Gewichtsklasse im Tarif** (≥ `GEWICHT_WIRK`) |
| 25 | `FRACHT` | Grundfracht | EUR | **Abgleichswert gegen vereinbarten Tarif.** Enthält die Gesamtfracht der Zeile: `FRACHT = ANZAHL × Einheitspreis laut Tarif` |
| 26 | `HAUSFRACHT` | Hausfracht | EUR | |
| 27 | `TERMINPRODUKT` | Zuschlag Termin-/Premiumprodukt | EUR | gehört zu `PRODUKT` |
| 28 | `DIESELZUSCHLAG` | Dieselzuschlag | EUR | variabel; in der Prüflogik separat behandelt |
| 29 | `TAUSCHGEBÜHR` | Palettentauschgebühr | EUR | |
| 30 | `GEFAHRGUTZUSCHLAG` | Gefahrgutzuschlag | EUR | |
| 31 | `NACHNAHME` | Nachnahmegebühr | EUR | |
| 32 | `LANGGUT` | Langgutzuschlag | EUR | |
| 33 | `COMPLIANCE` | Compliance-Prüfgebühr | EUR | |
| 34 | `AVISGEBÜHR` | Avisgebühr | EUR, z. B. `3,95` | |
| 35 | `UMSCHLAG` | Umschlag | EUR | |
| 36 | `UMVERFUEGUNG` | Umverfügung | EUR | |
| 37 | `ADMINISTRATION` | Administrationsgebühr | EUR | |
| 38 | `VERSICHERUNG` | Versicherung | EUR | |
| 39 | `2.ZUSTELLUNG` | Zweite Zustellung | EUR | |
| 40 | `ZUS.ZUSTELLUNG` | Zusätzliche Zustellung | EUR | |
| 41 | `VERG.ANFAHRT` | Vergebliche Anfahrt | EUR | |
| 42 | `EIN-AUSLAGERUNG` | Ein-/Auslagerung | EUR | |
| 43 | `HAUPTLAUF` | Hauptlauf | EUR | |
| 44 | `FRACHTZUSCHLAG` | Frachtzuschlag | EUR | |
| 45 | `INSELZUSCHLAG` | Inselzuschlag | EUR | |
| 46 | `PRIVATKUNDENZUSCHLAG` | Privatkundenzuschlag | EUR | |
| 47 | `SONDERFAHRT` | Sonderfahrt | EUR | |
| 48 | `SONDERLEISTUNG_HANDLING` | Sonderleistung Handling | EUR | |
| 49 | `WAEHRUNGSFLOATER` | Währungsfloater | EUR | für CHF-Sendungen |
| 50 | `ZOLL` | Zoll | EUR | |
| 51 | `EUST` | Einfuhrumsatzsteuer | EUR | |
| 52 | `MAUT` | Maut | EUR | national `0`, da im Tarif inkludiert |
| 53 | `NETTOBETRAG` | Rechnungs-Nettobetrag der Sendung | EUR | **= Summe der Spalten 25–52** (siehe Abschnitt 5) |

---

## 4. Richtungslogik (Versand vs. Retoure/Abholung)

Aus `VERSENDER` lässt sich die Sendungsrichtung ableiten; sie korreliert eindeutig mit `FRANKATUR` und `EMPF_LKZ`:

| Richtung | Bedingung `VERSENDER` | `FRANKATUR` (gültige Werte) | `EMPFAENGER` / `EMPF_LKZ` |
|---|---|---|---|
| **Ausgehende Ware** | = „Schindler + Hofmann GmbH & Co.KG" | `DDU`, `Frei Haus`, `DAP` | Kunde im Ausland (z. B. `F`, `A`, `H`, `DK`) oder national (`D`) |
| **Retoure / beauftragte Abholung** | ≠ „Schindler + Hofmann GmbH & Co.KG" | `unfrei` | Empfänger = „Schindler + Hofmann GmbH & Co.KG", `EMPF_LKZ` = `D` |

> Hinweis: Bei Retouren/Abholungen ist der externe Absender der `VERSENDER`, und Schindler + Hofmann steht als `EMPFAENGER`.
>
> Hinweis zu `FRANKATUR`: Im Massenversand (nationale Sendungen, großer Rechnungslisten-Export) ist `Frei Haus` die dominierende Frankatur-Angabe. `DDU` und `DAP` kommen bei internationalen Sendungen vor. Alle drei Werte sind für Ausgangssendungen korrekt und dürfen **nicht** als Befund gewertet werden.

---

## 5. Kostenstruktur & zentrale Prüfbeziehung

**`NETTOBETRAG` (Spalte 53) ist die Summe aller Kostenspalten 25–52.**
In allen Beispieldatensätzen gilt exakt (Differenz 0,00 €):

```
NETTOBETRAG
  = FRACHT + HAUSFRACHT + TERMINPRODUKT + DIESELZUSCHLAG + TAUSCHGEBÜHR
  + GEFAHRGUTZUSCHLAG + NACHNAHME + LANGGUT + COMPLIANCE + AVISGEBÜHR
  + UMSCHLAG + UMVERFUEGUNG + ADMINISTRATION + VERSICHERUNG + 2.ZUSTELLUNG
  + ZUS.ZUSTELLUNG + VERG.ANFAHRT + EIN-AUSLAGERUNG + HAUPTLAUF + FRACHTZUSCHLAG
  + INSELZUSCHLAG + PRIVATKUNDENZUSCHLAG + SONDERFAHRT + SONDERLEISTUNG_HANDLING
  + WAEHRUNGSFLOATER + ZOLL + EUST + MAUT
```

- Alle Beträge sind **netto** (ohne MwSt.).
- Damit lässt sich pro Zeile zweistufig prüfen:
  1. **Rechnerische Integrität:** Summe der Einzelpositionen = `NETTOBETRAG`.
  2. **Tariftreue:** `FRACHT` (und ggf. Zuschläge) gegen den vereinbarten Tarif abgleichen.

### Verbindung zum Tarif (`Emons_Tarif_822992_Pruefgrundlage.md`)
- **Gewichtsklasse:** `GEWICHT_FPFL` (frachtpflichtiges Gewicht), **nicht** `GEWICHT_WIRK`, bestimmt die Tarifstufe (z. B. „bis 270 kg" / „ab 271 kg bis 500 kg").
- **Land:** `EMPF_LKZ` (bei Ausgang) → wählt die Länderspalte der Auslandstabelle. Bei `D` (national) gilt der Deutschland-Tarif.
- **Sendungstyp:** aus `INHALT`/Produktart ableitbar (Kamin, Pufferspeicher, Grill, Glasplatte, Solarthermie).
- **`DIESELZUSCHLAG`** ist nicht Teil des Grundtarifs und wird in der Prüflogik gesondert behandelt.

---

## 6. Länderkürzel und PLZ

**a) `EMPF_LKZ` / `VERS_LKZ` – nationale Kfz-Kürzel (nicht ISO)**
Die Länder werden über **nationale Kfz-Nationalitätskennzeichen** abgebildet, **nicht** über ISO-3166-Alpha-2. Beispiele aus den Daten:

| Kürzel (CSV) | Land | (ISO-3166 zum Vergleich) |
|---|---|---|
| `D` | Deutschland | DE |
| `A` | Österreich | AT |
| `F` | Frankreich | FR |
| `H` | Ungarn | HU |
| `DK` | Dänemark | DK |

Zuordnung der Kürzel zu den Tarifländern (`Emons_Tarif_822992_Pruefgrundlage.md`):

| Kürzel | Tarifland | | Kürzel | Tarifland |
|---|---|---|---|---|
| `D` | Deutschland (national) | | `NL` | Niederlande |
| `B` | Belgien | | `I` | Italien |
| `DK` | Dänemark | | `A` | Österreich |
| `F` | Frankreich | | `PL` | Polen |
| `GB` | Großbritannien | | `S` | Schweden |
| `L` | Luxemburg | | `CH` | Schweiz |
| `E` | Spanien | | `CZ` | Tschechien |

*Hinweis:* `H` (Ungarn) kommt in den Daten vor, hat aber **keine** Spalte im Tarif – solche Länder müssen in der Prüflogik gesondert behandelt werden (Tarif „auf Anfrage").

**b) `VERS_PLZ` / `EMPF_PLZ` – führende 0 ist vorhanden**
Innerdeutsche PLZ im 0er-Bereich sind in der Roh-CSV **korrekt fünfstellig inklusive führender 0** gespeichert (z. B. `01237` für Dresden). Das vermeintliche Fehlen der 0 ist lediglich ein **Anzeigeeffekt in Excel** (numerische Interpretation blendet führende Nullen aus) und betrifft die Datei selbst nicht.
**Empfehlung für die Prüfung:** PLZ-Felder als **Text/String** einlesen (nicht numerisch), damit die führende 0 erhalten bleibt.

---

*Quelle: 10 Emons-Rechnungslisten-CSV (Kundennummer 822992), Belegdaten 31.05.2026 und 12.–17.06.2026, 273 Datensätze. Aktualisiert nach Auswertung des ersten Produktivlaufs (17.06.2026, 250 Sendungen): FRANKATUR-Werte ergänzt, INHALT-Format präzisiert, ANZAHL-Multiplikator dokumentiert.*
