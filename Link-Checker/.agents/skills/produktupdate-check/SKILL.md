---
name: produktupdate-check
description: >-
  Prüft wöchentliche Produktupdate-Mails (.msg / .eml / .html / .txt) des
  Content-Teams auf 6 Kriterien (funktionierender Link, Artikelbeschreibung,
  Preis > 0 €, Produktbild, Marke und Verfügbarkeitsstatus), erzeugt einen
  Excel-Prüfbericht (.xlsx) und sendet ihn auf Wunsch bzw. automatisch per
  Apple Mail an die hinterlegte Arbeits-Mail-Adresse. Nutze diesen Skill immer,
  wenn der Nutzer eine Produktupdate-Mail prüfen lassen möchte, eine
  .msg/.eml-Datei nennt oder nach dem wöchentlichen Link-Check fragt.
---

# Produktupdate Link- & Qualitäts-Check

Dieser Skill prüft automatisch alle Produkt-Links aus einer wöchentlichen
Produktupdate-Mail anhand von **6 Kriterien**, erzeugt einen formatierten
**Excel-Bericht (`.xlsx`)** und sendet das Ergebnis über **Apple Mail** an die
hinterlegte Arbeits-Mail-Adresse:

1. **Link funktioniert:** HTTP 200 und gültige Produktseite (kein 404, kein Soft-404, keine Weiterleitung auf Start-/Kategorieseite).
2. **Beschreibung vorhanden:** Echter Beschreibungstext im Produktbereich (mind. 20 Zeichen, nicht nur SEO-Meta-Tag).
3. **Preis > 0 €:** Gültiger Produktpreis größer als `0`.
4. **Mindestens 1 Bild:** Mindestens ein echtes Produktbild in der Galerie (Platzhalter/Shop-Logos werden ausgeschlossen).
5. **Mindestens 1 Marke:** Hersteller bzw. Marke im Produkt-Markup hinterlegt.
6. **Status verfügbar:** Kein `OutOfStock` / `Discontinued` / `SoldOut` und kein Hinweis wie *„nicht mehr verfügbar“*, *„nicht verfügbar“* oder *„ausverkauft“* im Lieferstatus-Bereich.

## Konfiguration

Die Mail-Einstellungen stehen in [config.json](../../../config.json):
- `recipient_email`: Ziel-E-Mail-Adresse (Arbeits-Mail-Adresse)
- `sender_email`: Optionales Absender-Konto in Apple Mail (leer = Standardkonto)
- `send_mode`: `"send"` (direkt absenden) oder `"draft"` (als Entwurf öffnen)
- `reports_dir`: Zielordner für Excel-Berichte (Standard: `"Reports"`)

## Ablauf

### 1. Mail-Datei & Zieladresse prüfen

- Bestimme die zu prüfende Datei:
  - Wenn der Nutzer eine konkrete Datei nennt (z. B. `Produktupdate KW 50.msg`), verwende genau diesen Pfad.
  - Sonst wählt das Skript automatisch die neueste `.msg`/`.eml`-Datei im Projektordner.
- Prüfe [config.json](../../../config.json):
  - Ist `recipient_email` noch leer und der Nutzer hat keine Adresse genannt, frage kurz nach der Arbeits-Mail-Adresse (und speichere sie in `config.json`), bevor `--send-mail` genutzt wird.

### 2. Prüfskript ausführen (inkl. Excel-Export & Mail-Versand)

Führe [check_products.py](../../../scripts/check_products.py) aus. Sowohl der Live-Abruf der Produktseiten als auch der Versand über Apple Mail (`osascript`) erfordern die Ausführung außerhalb der Sandbox:

```bash
python3 /Users/carthum/Documents/Antigravity/Link-Checker/scripts/check_products.py "<PFAD_ZUR_MAIL>" --workers 6 --send-mail
```

Ohne Pfadangabe wird automatisch die neueste `.msg`/`.eml`-Datei im Projektordner geprüft:

```bash
python3 /Users/carthum/Documents/Antigravity/Link-Checker/scripts/check_products.py --workers 6 --send-mail
```

Nützliche Optionen:
- `--send-mail` (erzeugt die `.xlsx`-Datei unter `Reports/` und versendet sie direkt über Apple Mail an `recipient_email` aus `config.json`)
- `--mail-to <adresse>` (Empfänger einmalig überschreiben)
- `--mail-draft` (einmalig nur als Entwurf in Apple Mail öffnen statt direkt absenden)
- `--xlsx-out <pfad.xlsx>` (abweichender Speicherpfad für die Excel-Datei)
- `--workers 6` (bei Cloudflare-Rate-Limits auf `3` reduzieren)

### 3. Ergebnis prüfen und im Chat zusammenfassen

Prüfe die Ausgabe auf Plausibilität:
- Falls einzelne Einträge als `Blockiert (Cloudflare/Bot-Schutz)` oder mit `Netzwerkfehler` gemeldet werden, prüfe diese mit `--workers 3` nach, bevor du den Bericht endgültig versendest.

Präsentiere dem Nutzer anschließend eine **kompakte Zusammenfassung direkt im Chat**:
1. **Kurzübersicht:** Geprüfte Datei, Anzahl Links, OK vs. fehlerhaft, Aufschlüsselung nach allen 6 Prüfkriterien.
2. **Speicherort & Versandstatus:** Klickbarer Link zur erzeugten `.xlsx`-Datei in `Reports/` und Bestätigung, dass die Mail über Apple Mail an die Zieladresse versendet wurde.
3. **Hinweise aus der Mail** (falls `Anmerkung ...`-Zeilen vorhanden waren).
4. **Fehlerliste als Tabelle** (Kategorie, Produkt, Probleme, Link).
