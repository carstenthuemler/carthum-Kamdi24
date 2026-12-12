# Projekt-Konventionen (`carthum-Kamdi24`)

- **Repository:** `https://github.com/carstenthuemler/carthum-Kamdi24` (Standard-Branch: `main`, lokal unter `/Users/carthum/Documents/Antigravity/carthum-Kamdi24`).
- **Neue Projekte:** Jedes neue Projekt wird direkt als eigenes Unterverzeichnis im Stammverzeichnis dieses Repositories angelegt (z. B. `carthum-Kamdi24/<Projektname>/`), analog zu `Link-Checker/` und `Positionsjournal-Verbinder/`.
- **Zielordner vorab klären:** Wenn ein neues Programm, Skript oder Feature angefordert wird, ohne dass ein konkreter Projektordner genannt wurde, vor dem Anlegen neuer Dateien immer kurz nachfragen, ob es in einem bestehenden Projektordner abgelegt oder als eigenes neues Unterverzeichnis (`carthum-Kamdi24/<Projektname>/`) erstellt werden soll.
- **Dokumentation:** Jedes Unterprojekt erhält eine kurze `README.md` mit Zweck und Startanleitung.
- **Datenschutz & Git:** Lokale Geschäftsdaten, Exporte und Zugangsdaten (`Beispieldaten/`, `Reports/`, `config.json`, `.env`, `*.xlsx`, `*.csv`) dürfen niemals ins Repository committet werden (über `.gitignore` ausgeschlossen). Bei Konfigurationsdateien stattdessen eine bereinigte `config.example.json` ohne Zugangsdaten ablegen.
- **GitHub-Upload:** Fertige Projekte und Änderungen werden direkt aus `/Users/carthum/Documents/Antigravity/carthum-Kamdi24` committet und auf `origin main` gepusht.
