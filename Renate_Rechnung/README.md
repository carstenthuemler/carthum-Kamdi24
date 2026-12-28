# Renate Rechnung – Emons Rechnungsprüfung

Autarke, 100 % offline lauffähige Web-Anwendung zur automatischen Prüfung von Emons-Speditionsrechnungen (CSV) für die **Schindler + Hofmann GmbH & Co. KG** (Kundennummer `822992`).

## Startanleitung

1. `Emons_Rechnungspruefer.html` per Doppelklick im Browser (Edge, Chrome, Firefox oder Safari) öffnen – keine Installation und kein Internetzugang erforderlich.
2. Eine oder mehrere Emons-Rechnungslisten (`.CSV`, ISO-8859-1, Semikolon-getrennt, 53 Spalten) per Drag & Drop in den Upload-Bereich ziehen. Optional können frühere Listen für den dateiübergreifenden Dublettenabgleich (R11) und Retouren-Quervergleich (R41) hinzugefügt werden.
3. Auf **„Prüfung starten“** klicken. Die Auswertung erscheint sofort im Browser und der formatierte Excel-Prüfbericht (`Emons_Pruefbericht_<Datum>.xlsx` mit den Blättern *Zusammenfassung*, *Befunde* und *Hinweise*) wird automatisch heruntergeladen.

## Verbindliche Prüfgrundlagen (Stand: 27.12.2026)

- `Emons_Prueflogik_2027.md` – Prüfregeln (R01–R69), Schweregrade, Prioritäten, Tarifauswahl nach Datum und Berichtsformat
- `Emons_Rechnungsliste_Syntax.md` – CSV-Aufbau und Spaltendefinitionen
- `Emons_Tarif_822992_Pruefgrundlage.md` – Soll-Preise für Aufträge bis 31.01.2027
- `Emons_Tarif_822992_Pruefgrundlage_2027.md` – Soll-Preise und Zusatzvereinbarung für Aufträge ab 01.02.2027
- `Renate_Rechnung_Projektprompt.md` – Projektanweisung

## Datenschutz

Alle Rechnungsdaten werden ausschließlich lokal im Browser verarbeitet und verlassen den Rechner nicht. CSV-Dateien und generierte `.xlsx`-Berichte sind über `.gitignore` vom Git-Tracking ausgeschlossen.
