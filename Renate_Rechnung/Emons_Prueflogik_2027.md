# Prüflogik – automatische Prüfung der Emons-Rechnungslisten

> Diese Datei definiert die Regeln, nach denen die Emons-Rechnungslisten (CSV) gegen den
> vereinbarten Tarif geprüft werden. Sie greift auf drei Referenzdateien zu:
> - **Soll-Konditionen bis 31.01.2027:** `Emons_Tarif_822992_Pruefgrundlage.md`
> - **Soll-Konditionen ab 01.02.2027:** `Emons_Tarif_822992_Pruefgrundlage_2027.md`
> - **Aufbau der Ist-Rechnungen:** `Emons_Rechnungsliste_Syntax.md`
>
> Prüfeinheit ist grundsätzlich **eine CSV-Zeile = eine Sendung**. Zusätzlich gibt es
> dateiübergreifende Prüfungen (Dubletten, Retouren-Abgleich).

---

## 1. Grundprinzipien

### 1.1 Prüfschwerpunkte

Meldepflichtig sind nur Befunde, die sich in der manuellen Nachprüfung als tatsächlich fehlerhaft erwiesen haben. In dieser Reihenfolge:

| Priorität | Schwerpunkt | Regeln |
|---|---|---|
| 1 | Retoure mit falscher Tarifierung, vor allem als EW statt HP, KP usw. | R40, R41, R50 |
| 2 | Dubletten | R11 |
| 3 | Nicht hinterlegte Konditionen | R20, R21, R62 |

Alle übrigen inhaltlichen Prüfungen laufen weiter, erzeugen aber höchstens einen `HINWEIS`. Ausnahme sind die Strukturprüfungen R01–R04, weil ohne sie keine verlässliche Prüfung möglich ist.

### 1.2 Rechenregeln

- **Beträge** sind netto, Dezimaltrennzeichen ist Komma (`43,9` → 43,90). Vor der Berechnung in Dezimalzahl umwandeln.
- **Toleranz** für rechnerische Vergleiche: ±0,01 € (Rundung).
- **Felder als Text einlesen** (PLZ, Kürzel, Nummern), um führende Nullen zu erhalten.

### 1.3 Schweregrade

| Grad | Bedeutung | meldepflichtig |
|---|---|---|
| `FEHLER` | klare Abweichung mit Geldfolge (Retoure falsch tarifiert, Dublette, Doppelberechnung) | ja |
| `WARNUNG` | nicht hinterlegte Kondition, abweichender Konditionsbetrag, Verdacht auf falsche Retourentarifierung | ja |
| `HINWEIS` | auffällig, nach bisheriger Erfahrung aber in Ordnung | nein (eigenes Blatt) |

### 1.4 Tarifauswahl nach Datum

Maßgeblich ist das `AUFTRAGSDATUM` der Sendung. Fehlt es oder ist es ungültig, gilt das `BELEGDATUM`.

| Datum der Sendung | Tarif | Zusatzkonditionen (R20) |
|---|---|---|
| bis 31.01.2027 | bisherige Prüfgrundlage | Solarthermie-Positionen (8.2), TRG-Ausgleich ab 01.10.2026 (R23) |
| ab 01.02.2027 | Prüfgrundlage 2027 | vollständig, Abschnitte 4, 6, 7 und 8 der Prüfgrundlage 2027 |

Nationale Tarifsätze zur Orientierung (verbindlich ist die jeweilige Prüfgrundlage):

| Kürzel | Position | bis 31.01.2027 | ab 01.02.2027 |
|---|---|---|---|
| HP | Grill bis 60 kg | 36,40 € | 37,70 € |
| KP | Kamin bis 270 kg | 43,90 € | 45,50 € |
| KP | Kamin 271–500 kg | 50,00 € | 51,80 € |
| CL | Pufferspeicher je 1000 L | 55,40 € | 57,30 € |
| EW | Solarthermie | 100,00 € | 103,50 € |
| ST | Platte, Einzelkarton | 22,80 € | 23,60 € |

---

## 2. Ablauf (Pipeline)

1. **Einlesen & Strukturprüfung** je Datei (R01–R04).
2. **Tarifauswahl** je Zeile nach Datum (1.4).
3. **Richtungsbestimmung** (Ausgang / Retoure) je Zeile (6.1).
4. **Produkt- und Länderzuordnung** je Zeile (6.2, 6.3).
5. **Retourenprüfung** (R40, R41, R50).
6. **Dublettenprüfung** dateiübergreifend (R11).
7. **Konditionsprüfung** aller Kostenspalten (R20–R23, R62).
8. **Hinweisprüfungen** (R10, R12, R30, R60er).
9. **Bericht** erzeugen.

---

## 3. Strukturprüfungen je Datei

**R01 – Format.** Kodierung ISO-8859-1, Trennzeichen `;`, genau **53 Spalten**, exakt 1 Kopfzeile. Abweichung → `FEHLER` (Datei nicht verarbeitbar).
**R02 – Spaltenkonsistenz.** Jede Datenzeile hat genau 53 Felder. Abweichung → `FEHLER` (Zeile).
**R03 – Pflichtfelder.** `BELEGNR`, `BELEGDATUM`, `VERSENDER`, `EMPFAENGER`, `FRACHT`, `NETTOBETRAG` nicht leer → sonst `FEHLER`.
**R04 – Datumsformate.** `BELEGDATUM` = `TT.MM.JJJJ`, `AUFTRAGSDATUM` = `JJJJ-MM-TT`. Ungültig → `WARNUNG`.

---

## 4. Rechnerische Integrität je Zeile

**R10 – Nettobetrag = Summe der Positionen.**
`NETTOBETRAG` mit der Summe der Kostenspalten 25–52 vergleichen
(`FRACHT` + `HAUSFRACHT` + `TERMINPRODUKT` + `DIESELZUSCHLAG` + … + `EUST` + `MAUT`).
Differenz > 0,01 € → `HINWEIS` (Soll = Summe, Ist = `NETTOBETRAG`, Differenz ausweisen).

**R12 – Vorzeichen.** Negative Beträge → `HINWEIS` (mögliche Gutschrift).

---

## 5. Dubletten (Priorität 2)

**R11 – Eindeutigkeit der Referenz.**
`REFERENZ` muss über alle geprüften Zeilen **eindeutig** sein, innerhalb einer Datei **und** über alle verarbeiteten Listen. Kommt ein Wert mehrfach vor → `FEHLER` (mögliche Doppelabrechnung).

- **Ein Befund je Referenz**, nicht je Zeile.
- Im Klartext jede Zeile mit `BELEGNR`, `AUFTRAGSNR`, Richtung, `FRACHT` und `NETTOBETRAG` nennen. `FRACHT` allein reicht nicht: Auch bei 0,00 € Fracht können Nebenkosten doppelt berechnet sein.
- **Diff €** = Summe der `NETTOBETRAG`-Werte aller Zeilen minus höchster Einzelwert. Dieser Betrag ist eine *mögliche* Überzahlung und wird in der Zusammenfassung getrennt ausgewiesen.
- Dieselbe `AUFTRAGSNR` in mehreren Zeilen mit unterschiedlicher oder leerer `REFERENZ` → ebenfalls `FEHLER`.
- Liegen frühere Listen oder Prüfberichte vor, werden sie in den Abgleich einbezogen.

**Gutschriften.** Belege mit `BELEGNR` ab `239…` (ohne führende Null) sind Gutschriften, stehen in der CSV aber mit **positivem** Betrag. Sie werden vor der Dublettenprüfung erkannt und mit negativem Vorzeichen gerechnet:
- Saldo je Referenz = Summe der Rechnungszeilen minus Summe der Gutschriftszeilen.
- Saldo ≤ höchster einzelner Rechnungsbetrag → `HINWEIS`: „gutgeschrieben bzw. neu berechnet", keine Dublette.
- Saldo > höchster einzelner Rechnungsbetrag → `FEHLER`, Diff € = Saldo minus höchster einzelner Rechnungsbetrag.
- Gutschrift ohne zugehörige Rechnung in den vorliegenden Listen → `HINWEIS`.
- Gutschriftszeilen werden in keiner anderen Regel als Befund gemeldet und zählen nicht zur Sendungsanzahl.

> Hinweise zur Schlüsselwahl:
> - `BELEGNR` ist **kein** eindeutiger Zeilenschlüssel – eine Rechnung (Beleg) kann mehrere Sendungszeilen enthalten.
> - Leere `REFERENZ` → nicht als Dublette werten, aber als `HINWEIS` (fehlende Referenz) melden.

---

## 6. Zuordnung und Soll-Fracht

### 6.1 Richtung bestimmen
- `VERSENDER` = „Schindler + Hofmann GmbH & Co.KG" → **Ausgang**, Geo-Bezug = `EMPF_LKZ`.
- sonst → **Retoure/Abholung**, Geo-Bezug = `VERS_LKZ` (Herkunft der Rücksendung).

### 6.2 Land → Tariftabelle/Spalte
Geo-Bezug-Kürzel (Kfz-Kennzeichen, **nicht ISO** – siehe Syntax-Datei Abschnitt 6):
`D`→Deutschland-Tarif (national); `B`/`DK`/`F`/`GB`/`L`/`NL`/`I`/`A`/`PL`/`S`/`CH`/`E`/`CZ`→jeweilige Länderspalte der Auslandstabelle.
Kürzel **ohne** Tarifspalte (z. B. `H`, `LT`, `SF`) → `HINWEIS` (Tarif „auf Anfrage"), kein Frachtabgleich.

### 6.3 Produkt → Tarifzeile (Heuristik über `INHALT`)

Das Feld `INHALT` enthält in der Praxis **Herstellermodellcodes** (z. B. `END8044/Enders Hyde`), keine generischen Produktbegriffe. Die Klassifikation erfolgt daher **zweistufig**:

1. **Stufe 1 – Generische Stichworte** (case-insensitive Volltextsuche in `INHALT`):

| Produkt | Stichworte in `INHALT` | National | International |
|---|---|---|---|
| Kamin/Ofen | kamin, ofen, einsatz, herd, kaminofen, holzvergaser, beistellherd | KP nach Gewicht je Colli | 1 KP Kamin (bis 300 / 500 kg) |
| Pufferspeicher | puffer, speicher, hygi | CL je 1000 L | 1 CL Pufferspeicher |
| Grill ≤ 60 kg | grill, bbq, pelletgrill, gasgrill, smoque, spirit | HP | 1 HP bis 150 kg |
| Grill > 60 kg | wie oben, aber `GEWICHT_FPFL / ANZAHL` > 60 kg | wie Kamin (KP) | 1 KP Kamin (bis 300 / 500 kg) |
| Solarthermie | solar, thermie, kollektor, modul, solarfl, flachk, röhren, roehren, vaku | EW | 1 EW Solar |
| Platte | glasplatte, glasbodenpla, bodenplatte, sicherheitsglas, stahlplatte, funkenschutz, flachdachst | ST | 1 KT Glasplatte |
| Einzelkarton (Sammelgut) | einzelkarton | ST | – |

> `INHALT` ist teilweise abgeschnitten (z. B. „Glasbodenpla"). Deshalb ist das Stichwort bewusst verkürzt.

2. **Stufe 2 – Markennamen** (greift, wenn kein Stichwort aus Stufe 1 passt):

| Produkt | Markennamen in `INHALT` (case-insensitive) |
|---|---|
| Kamin/Ofen | Justus, Oranier, Wamsler, Nordica, TermaTech, Austroflamm, Spartherm, Haas, Sohn, Extraflame, Aquaflam, Lotus, Varde, Dovre, Raik, Westminster, Schmitzker, Keramott, Fireplace, WPO, RH-, Olsberg, Aduro |
| Grill | Weber, Traeger, Enders, OutdoorChef, Grandhall, OFYR, Bastard, Alfa, Everdure, Fire Magic, Don Marco, Thüros |

Trifft keine Stufe zu, gilt das Produkt als **nicht bestimmbar**. Für Ausgänge ist das kein Befund. Für Retouren gilt R50, Fall b.

### 6.4 Soll-Fracht

`FRACHT` ist die **Gesamtfracht der Sendungszeile**, nicht der Stückpreis:
```
FRACHT_soll = ANZAHL × Einheitspreis laut Tarif
```
Die Gewichtsklasse je Colli ergibt sich aus `GEWICHT_FPFL / ANZAHL`.

- National Kamin: ≤ 270 kg/Colli bzw. 271–500 kg/Colli.
- International Kamin: ≤ 300 kg/Colli bzw. ≤ 500 kg/Colli.
- Platte: ein Satz je Sendung, **ohne** Multiplikation mit `ANZAHL`.
- Solarthermie: Ein EW-Satz enthält bereits bis zu 3 Kartons. `ANZAHL × EW` ist daher nur die Obergrenze; Beträge darunter sind kein Befund.
- \> 500 kg/Colli → außerhalb der Tarifstufen, kein Frachtabgleich, `HINWEIS`.

### 6.5 Mischsendungen

`INHALT` nennt oft nur einen Artikel, die Sendung enthält aber mehrere. Bei `ANZAHL` ≥ 2 gilt eine Fracht deshalb als **konform**, wenn sie sich als Summe aus höchstens `ANZAHL` gültigen Tarifsätzen des Landes ergibt.

Beispiele (Tarif bis 31.01.2027):
- 99,30 € = 43,90 € (Kamin) + 55,40 € (Pufferspeicher)
- 93,90 € = 43,90 € (Kamin bis 270 kg) + 50,00 € (Kamin 271–500 kg)

**Der EW-Satz darf in dieser Summe nur vorkommen, wenn `INHALT` auf Solarthermie hinweist.** Sonst würden falsch als EW abgerechnete Retouren als Mischsendung durchgehen.

### 6.6 Frachtabgleich Ausgang (R30)

Gilt nur für Ausgänge:
- `FRACHT` ≤ Soll → kein Befund.
- `FRACHT` > Soll, aber als Mischsendung erklärbar (6.5) → kein Befund.
- Grill ≤ 60 kg zum KP-Satz statt HP → kein Befund.
- `FRACHT` > Soll und nicht erklärbar → `HINWEIS` (Differenz ausweisen).

---

## 7. Retouren (Priorität 1)

**Grundsatz:** Eingehende und ausgehende Sendungen haben dieselbe Tarifierung und identische Preise. Für jede Retoure gilt also derselbe Satz wie für den Versand desselben Produkts, mit Geo-Bezug `VERS_LKZ`.

### R50 – EW nur für Solarthermie

Der EW-Satz (national 100,00 € bzw. ab 01.02.2027 103,50 €; international „1 EW Solar") ist ausschließlich für Solarthermie vereinbart. Die Regel gilt für **alle Produkte**, nicht nur für Platten.

Eine Retoure gilt als „als EW abgerechnet", wenn `FRACHT` einem Vielfachen des EW-Satzes entspricht (höchstens `ANZAHL`-fach) oder sich nur unter Einbeziehung des EW-Satzes als Summe von Tarifsätzen erklären lässt.

| Fall | Bedingung | Ergebnis |
|---|---|---|
| a | Produkt bestimmt, nicht Solarthermie, `FRACHT` > Soll | `FEHLER`: „Retoure als EW abgerechnet, korrekt wäre [HP/KP/CL/ST]", mit Soll, Ist und Differenz |
| b | Produkt nicht bestimmbar, `AUSLASTUNG` < 9 CBM und kein Hinweis auf eine Umlagerung in `INHALT` („Umlagerung", „Umfuhr", „ldm") | `WARNUNG`: „Retoure als EW abgerechnet, Produkt nicht bestimmbar". Kein Soll, keine Differenz |
| c | Produkt bestimmt, nicht Solarthermie, `FRACHT` ≤ Soll | `HINWEIS`: falsche Tarifart ohne Mehrkosten |
| d | Produkt ist Solarthermie | kein Befund |

### R40 – Retoure = Ausgangstarif

Greift, wenn R50 nicht zutrifft. `FRACHT` mit der Soll-Fracht nach 6.4 vergleichen:
- `FRACHT` > Soll und nicht als Mischsendung erklärbar (6.5) → `FEHLER`. Entspricht der Betrag einem anderen Tarifsatz, diesen nennen, z. B. „als CL abgerechnet, korrekt wäre KP".
- Grill ≤ 60 kg zum KP-Satz statt HP (bis 31.01.2027 43,90 € statt 36,40 €, ab 01.02.2027 45,50 € statt 37,70 €) → `HINWEIS`: „akzeptierte Abweichung", mit Soll, Ist und Differenz. Tariflich ist das ein Fehler. Er wird akzeptiert, weil das Produktgewicht bei der Anmeldung der Retoure aktuell nicht ersichtlich ist. Der Betrag zählt nicht zur Überzahlungssumme. Der EW-Satz bleibt auch bei Grills ein `FEHLER` (R50).
- `FRACHT` ≤ Soll → kein Befund.
- Produkt nicht bestimmbar und kein EW-Satz → `HINWEIS`.

### R41 – Quervergleich mit dem Ausgang

Lässt sich eine Retoure dem ursprünglichen Ausgang zuordnen, ist dessen `FRACHT` der maßgebliche Sollwert und geht der Produktheuristik vor. Bei Teilretouren je Colli vergleichen.
- Zuordnung nur über einen expliziten Verweis in `INHALT` (z. B. „retoure zu 1332363") oder über eine eindeutig passende `REFERENZ_2`. Gleiches Produkt und Gewicht allein genügen nicht.
- Liegen Ausgang und Retoure in unterschiedlichen Tarifzeiträumen (1.4), den Ausgangssatz auf den Tarif der Retoure umrechnen.
- Retoure teurer als Ausgang → `FEHLER`.
- Keine Zuordnung möglich → kein Befund, es gelten R50 und R40.

**Ein Befund je Retoure:** Treffen mehrere Regeln zu, wird nur einer gemeldet (Reihenfolge R41, R50, R40).

---

## 8. Nicht hinterlegte Konditionen (Priorität 3)

**R20 – Konditionen außerhalb der Prüfgrundlage sind meldepflichtig.**
Jede Kostenspalte (25–52) mit Wert ≠ 0 wird gegen die am Sendungsdatum gültige Prüfgrundlage (1.4) geprüft.

### 8.1 Immer akzeptiert
- `FRACHT` (siehe Abschnitte 6 und 7) und `DIESELZUSCHLAG` (R22).
- `MAUT` international.
- `INSELZUSCHLAG` gemäß Prüfgrundlage.

### 8.2 Sendungen bis 31.01.2027
Akzeptiert sind zusätzlich:
- `AVISGEBÜHR` (R21)
- TRG-Ausgleich (R23)
- nur bei Solarthermie, in jeder Kostenspalte: Gestell 13,50 € je Palette, Versandverpackung 5,10 € je Stück, Beipack 37,40 € je HP (bisherige Prüfgrundlage, Abschnitt 4)

Jede andere Kostenspalte ≠ 0 → `WARNUNG`.

### 8.3 Sendungen ab 01.02.2027

| Kostenspalte | Hinterlegte Beträge (Prüfgrundlage 2027) |
|---|---|
| `TERMINPRODUKT` | national 20,00 / 45,00 / 55,00 / 80,00 / 90,00 € (6.1) |
| `AVISGEBÜHR` | siehe R21 (6.3) |
| `GEFAHRGUTZUSCHLAG` | national bis 300 kg 17,50 €, bis 1.000 kg 22,50 €, darüber 35,00 € (7.1) |
| `2.ZUSTELLUNG`, `VERG.ANFAHRT` | national bis 100 kg 25,00 €, bis 200 kg 40,00 €, bis 500 kg 75,00 €, bis 1.000 kg 105,00 € (7.2) |
| `SONDERLEISTUNG_HANDLING` | Adressberichtigung 7,50 €; Hebebühne national 25,00 €, GB 35,00 € (6.4, 7.1) |
| `ADMINISTRATION` | siehe R23 |
| jede Spalte, nur bei Solarthermie | Gestell 14,00 € je Palette, Versandverpackung 5,10 € je Stück, Beipack 38,70 € je HP (4) |

- Betrag passt → kein Befund.
- Position hinterlegt, Betrag weicht ab → `WARNUNG` mit Soll, Ist und Differenz.
- Position ohne festen Betrag → `HINWEIS`. Das betrifft `GEFAHRGUTZUSCHLAG` international, `2.ZUSTELLUNG` und `VERG.ANFAHRT` international oder über 1.000 kg sowie `ZOLL` und `EUST`.
- Alle übrigen Positionen, z. B. `HAUSFRACHT`, `EIN-AUSLAGERUNG`, `FRACHTZUSCHLAG`, `SONDERFAHRT` → `WARNUNG`.
- Laut Tarif ausgeschlossene oder mit 0,00 € vereinbarte Positionen (Prüfgrundlage 2027, Abschnitt 9) → `WARNUNG`.

Maßgeblich für die Gewichtsstaffeln ist das Gesamtgewicht der Sendung (`GEWICHT_WIRK`).

### 8.4 Einzelregeln

**R21 – Avisgebühr.**
- Bis 31.01.2027: ganzzahliges Vielfaches von 3,95 €.
- Ab 01.02.2027: Summe aus 3,95 €, 4,50 € und 35,00 €, international zusätzlich 10,00 €.
- Andere Werte → `WARNUNG`.

**R22 – Dieselzuschlag.** Wird akzeptiert und nicht über R20 gemeldet. Eine Plausibilitätsprüfung erfolgt in der separaten Diesel-Logik (nicht Teil dieser Datei).

**R23 – TRG-Ausgleich und Spalte `ADMINISTRATION`.**
Emons berechnet für Verzichtskunden seit dem 01.10.2026 einen TRG-Ausgleich von **2,00 € je Sendung** und weist ihn in `ADMINISTRATION` aus, teils zusammen mit weiteren Gebühren.
1. Ab 01.10.2026 einmalig 2,00 € von `ADMINISTRATION` abziehen, sofern enthalten. Der TRG-Ausgleich selbst ist kein Befund.
2. Restbetrag 0,00 € → kein Befund.
3. Bis 31.01.2027: Restbetrag ≠ 0 → `WARNUNG`.
4. Ab 01.02.2027 ist der Restbetrag konform, wenn er sich als Summe folgender Positionen ergibt (jede höchstens einmal): Ausfuhrerklärung 25,00 €, EUR1/A.TR./T-Papier 45,00 €, Verzollung 55,00 €, Vorlageprovision 3,5 % auf `ZOLL` + `EUST`, Border Control Surcharge (GB/Irland), Transportmeldegebühr Rumänien 5,00 € bzw. Polen 14,50 €, Adressberichtigung 7,50 €. Zollpositionen gelten nur international. Sonst → `WARNUNG`.
5. 4,00 € statt 2,00 € deuten auf eine doppelte Berechnung hin → `WARNUNG`.

Beispiele: 27,00 € = 25,00 € + 2,00 €; 57,00 € = 55,00 € + 2,00 €.

**R62 – Maut national.** Bei `D`-Sendungen ist Maut im Tarif inkludiert → `MAUT` muss `0` sein, sonst `FEHLER` (Doppelberechnung).

---

## 9. Hinweisprüfungen

Diese Prüfungen erzeugen ausschließlich `HINWEIS`-Befunde:

**R60 – Gewichtslogik.** `GEWICHT_FPFL` < `GEWICHT_WIRK`.
**R61 – Volumen/Stellplätze.** `AUSLASTUNG` ≥ 9 CBM oder ab dem 5. Palettenstellplatz: Abrechnung in Lademetern, kein Tarifsatz hinterlegt.
**R63 – Frankatur/Richtung.** Erwartet: Ausgang ↔ {`DDU`, `Frei Haus`, `DAP`}, Retoure ↔ {`unfrei`, `EXW`}.
**R64 – Länderkürzel.** Unbekanntes Kürzel oder Land ohne Tarifspalte. Je Sendung nur einmal melden (nicht zusätzlich unter R30).
**R65 – Entfernung.** `ENTFERNUNG` nicht > 0 oder nicht numerisch.
**R66 – Anzahl.** `ANZAHL` nicht ≥ 1 oder nicht ganzzahlig.
**R67 – Terminprodukt-Konsistenz.** `TERMINPRODUKT` ≠ 0 ohne gesetztes `PRODUKT` oder umgekehrt.
**R68 – Betragsausreißer.** Optional: `FRACHT`/`NETTOBETRAG` je Produkt-/Länderklasse gegen historischen Median.
**R69 – Vollständigkeit.** Fehlende oder doppelt gelieferte Listen im Zeitraum, leere `REFERENZ`.

---

## 10. Berichtsformat

**Ausgabe ist immer und ausschließlich eine Excel-Datei** (`Emons_Pruefbericht_<Datum>.xlsx`).

**Blatt „Befunde"** – alle `FEHLER`- und `WARNUNG`-Befunde. Sortierung: Strukturfehler (R01–R04), dann Priorität 1 bis 3 (siehe 1.1), innerhalb der Priorität `FEHLER` vor `WARNUNG`, dann Differenz absteigend. Spalten:
`Priorität | Schweregrad | Regel | Liste | BELEGNR | AUFTRAGSNR | REFERENZ | Richtung | Land | Produkt | Soll € | Ist € | Diff € | Klartext`

**Blatt „Zusammenfassung"** – je Lauf:
- Anzahl geprüfter Zeilen, Anzahl Befunde je Priorität und Schweregrad
- Überzahlung aus falsch tarifierten Retouren (Σ positiver Differenzen aus R40, R41, R50)
- Mögliche Überzahlung aus Dubletten (R11), getrennt ausgewiesen
- Summe nicht hinterlegter Konditionen (R20, R21, R23)
- Stichpunktliste der Kernbefunde

**Blatt „Hinweise"** – alle `HINWEIS`-Befunde.

Im Chat nach Abschluss: maximal 5 Sätze Kurzfazit (Sendungsanzahl, Befunde je Priorität, Überzahlungssumme, ein Satz zu den Hauptbefunden). `HINWEIS`-Befunde dort nur als Anzahl nennen. Kein Fließtext-Bericht, keine Zwischenausgaben.

---

## 11. Geklärte Punkte und verbleibende Annahmen

**Geklärt:**
- Die alten Preise gelten bis 31.01.2027, der Tarif 2027 ab 01.02.2027. Maßgeblich ist das `AUFTRAGSDATUM` (1.4).
- Grill-Retouren zum KP-Satz statt HP sind ein Fehler, werden aber akzeptiert, solange das Produktgewicht bei der Retourenanmeldung nicht ersichtlich ist (R40).

**Verbleibende Annahmen:**
1. **Gewichtsstaffeln der Zusatzkonditionen (8.3):** Maßgeblich ist `GEWICHT_WIRK`.
2. **Geltungsbereich R11:** Eindeutigkeit über alle verfügbaren Listen, nicht nur je Einzeldatei.
3. **Gutschriften (R11):** Der Nummernkreis ab `239…` ist aus den Rechnungsdaten Juni–Dezember 2026 abgeleitet, nicht von Emons bestätigt.

---

*Stand: 27.12.2026. Aktualisiert auf Basis von 12 Prüfberichten (08.07.–04.12.2026, 6.708 Sendungen) und deren manueller Nachprüfung: Meldepflicht auf drei Schwerpunkte begrenzt, R50 von Platten auf alle Produkte ausgeweitet, Mischsendungen ergänzt (6.5), TRG-Ausgleich ergänzt (R23), Tarif 2027 mit Stichtag 01.02.2027 eingebunden, Gutschriften ergänzt (R11).*
