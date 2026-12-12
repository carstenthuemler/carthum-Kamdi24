"""Plattformübergreifende Desktop-Oberfläche (macOS & Windows 11) mit Tkinter/ttk."""

from __future__ import annotations

import os
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Dict, List, Optional, Sequence

from . import __version__
from .validator import (
    ValidationResult,
    sort_by_date,
    sort_by_name,
    suggest_output_filename,
    validate_inspections,
)
from .xlsx_engine import (
    CSV_PROFILES,
    EXCEL_MAX_DATA_ROWS,
    FileInspection,
    MergeCancelledError,
    MergeReport,
    format_excel_date,
    format_filesize,
    format_int,
    inspect_xlsx,
    merge_and_verify,
)


def _enable_windows_dpi_awareness() -> None:
    """Aktiviert scharfe HiDPI-Darstellung unter Windows 11."""
    if sys.platform != "win32":
        return
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            import ctypes

            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _reveal_in_file_manager(file_path: str) -> None:
    """Öffnet den Zielordner und markiert die erzeugte Datei (Finder / Explorer)."""
    norm_path = os.path.normpath(file_path)
    if sys.platform == "darwin":
        subprocess.Popen(["open", "-R", norm_path])
    elif sys.platform == "win32":
        subprocess.Popen(["explorer", f"/select,{norm_path}"])
    else:
        subprocess.Popen(["xdg-open", os.path.dirname(norm_path)])


class PositionsjournalApp:
    """Hauptfenster des Positionsjournal-Verbinders."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(f"Positionsjournal-Verbinder v{__version__}")
        self.root.geometry("980x740")
        self.root.minsize(820, 620)

        self._inspections: List[FileInspection] = []
        self._validation: Optional[ValidationResult] = None
        self._last_report: Optional[MergeReport] = None
        self._is_busy = False
        self._cancel_event: Optional[threading.Event] = None

        # Sinnvolles Startverzeichnis: Beispieldaten (falls vorhanden), sonst Benutzerordner
        project_dir = Path(__file__).resolve().parent.parent
        sample_dir = project_dir / "Beispieldaten"
        default_dir = str(sample_dir) if sample_dir.is_dir() else str(Path.home())
        self._last_open_dir = default_dir
        self._last_save_dir = str(Path.home() / "Desktop") if (Path.home() / "Desktop").is_dir() else str(Path.home())

        self._auto_sort_var = tk.BooleanVar(value=True)
        self._output_format_var = tk.StringVar(value="xlsx")
        self._csv_profile_label_to_key = {p.label: k for k, p in CSV_PROFILES.items()}
        self._csv_profile_var = tk.StringVar(value=CSV_PROFILES["standard"].label)
        self._status_var = tk.StringVar(
            value="Bereit. Klicke auf „Dateien hinzufügen…“, um Monatsdateien auszuwählen."
        )
        self._summary_var = tk.StringVar(value="Keine Dateien ausgewählt.")

        self._configure_styles()
        self._build_ui()
        self._refresh_ui_state()

    def _configure_styles(self) -> None:
        style = ttk.Style(self.root)
        if sys.platform == "win32" and "vista" in style.theme_names():
            style.theme_use("vista")

        if sys.platform == "darwin":
            self._font_ui = ("Helvetica Neue", 12)
            self._font_title = ("Helvetica Neue", 16, "bold")
            self._font_sub = ("Helvetica Neue", 11)
            self._font_mono = ("Menlo", 11)
        elif sys.platform == "win32":
            self._font_ui = ("Segoe UI", 10)
            self._font_title = ("Segoe UI", 14, "bold")
            self._font_sub = ("Segoe UI", 9)
            self._font_mono = ("Consolas", 9)
        else:
            self._font_ui = ("TkDefaultFont", 10)
            self._font_title = ("TkDefaultFont", 14, "bold")
            self._font_sub = ("TkDefaultFont", 9)
            self._font_mono = ("TkFixedFont", 9)

        style.configure("Title.TLabel", font=self._font_title)
        style.configure("Sub.TLabel", font=self._font_sub)
        style.configure("Summary.TLabel", font=(self._font_ui[0], self._font_ui[1], "bold"))
        style.configure("Treeview", rowheight=26, font=self._font_ui)
        style.configure("Treeview.Heading", font=(self._font_ui[0], self._font_ui[1], "bold"))
        style.configure("Accent.TButton", font=(self._font_ui[0], self._font_ui[1], "bold"))

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=14)
        container.pack(fill=tk.BOTH, expand=True)

        # --- Kopfzeile ---
        header = ttk.Frame(container)
        header.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(header, text="Positionsjournal-Verbinder", style="Title.TLabel").pack(anchor=tk.W)
        ttk.Label(
            header,
            text=(
                "Mehrere monatliche ERP-Excel-Dateien (.xlsx) auswählen, automatisch prüfen, "
                "zu einer Gesamtdatei verbinden und anschließend unabhängig verifizieren."
            ),
            style="Sub.TLabel",
        ).pack(anchor=tk.W, pady=(2, 0))

        # --- Schritt 1: Werkzeugleiste & Dateiliste ---
        files_frame = ttk.LabelFrame(container, text="1. Quelldateien auswählen & prüfen", padding=10)
        files_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        toolbar = ttk.Frame(files_frame)
        toolbar.pack(fill=tk.X, pady=(0, 8))

        self.btn_add = ttk.Button(
            toolbar,
            text="Dateien hinzufügen…",
            style="Accent.TButton",
            command=self._on_add_files,
        )
        self.btn_add.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_remove = ttk.Button(toolbar, text="Ausgewählte entfernen", command=self._on_remove_selected)
        self.btn_remove.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_clear = ttk.Button(toolbar, text="Liste leeren", command=self._on_clear_all)
        self.btn_clear.pack(side=tk.LEFT, padx=(0, 12))

        self.btn_sort_date = ttk.Button(toolbar, text="Nach Zeitraum sortieren", command=self._on_sort_by_date)
        self.btn_sort_date.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_sort_name = ttk.Button(toolbar, text="Nach Name sortieren", command=self._on_sort_by_name)
        self.btn_sort_name.pack(side=tk.LEFT, padx=(0, 12))

        self.btn_up = ttk.Button(toolbar, text="▲", width=3, command=lambda: self._on_move_selected(-1))
        self.btn_up.pack(side=tk.LEFT, padx=(0, 3))

        self.btn_down = ttk.Button(toolbar, text="▼", width=3, command=lambda: self._on_move_selected(1))
        self.btn_down.pack(side=tk.LEFT)

        self.chk_auto_sort = ttk.Checkbutton(
            toolbar,
            text="Auto-Sortierung (Zeitraum)",
            variable=self._auto_sort_var,
        )
        self.chk_auto_sort.pack(side=tk.RIGHT)

        # Tabelle (Treeview)
        tree_wrap = ttk.Frame(files_frame)
        tree_wrap.pack(fill=tk.BOTH, expand=True)

        columns = ("nr", "filename", "date_range", "rows", "size", "status")
        self.tree = ttk.Treeview(
            tree_wrap,
            columns=columns,
            show="headings",
            selectmode="extended",
            height=7,
        )
        self.tree.heading("nr", text="#")
        self.tree.heading("filename", text="Dateiname")
        self.tree.heading("date_range", text="Zeitraum (BELEGDAT)")
        self.tree.heading("rows", text="Datenzeilen")
        self.tree.heading("size", text="Größe")
        self.tree.heading("status", text="Status")

        self.tree.column("nr", width=40, minwidth=36, anchor=tk.CENTER, stretch=False)
        self.tree.column("filename", width=260, minwidth=150, anchor=tk.W, stretch=True)
        self.tree.column("date_range", width=190, minwidth=150, anchor=tk.CENTER, stretch=False)
        self.tree.column("rows", width=110, minwidth=90, anchor=tk.E, stretch=False)
        self.tree.column("size", width=85, minwidth=70, anchor=tk.E, stretch=False)
        self.tree.column("status", width=190, minwidth=120, anchor=tk.W, stretch=False)

        self.tree.tag_configure("ok", foreground="#14532d")
        self.tree.tag_configure("warning", foreground="#9a3412", background="#fff7ed")
        self.tree.tag_configure("error", foreground="#991b1b", background="#fef2f2")

        y_scroll = ttk.Scrollbar(tree_wrap, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=y_scroll.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        y_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<<TreeviewSelect>>", lambda _e: self._refresh_ui_state())
        self.tree.bind("<Delete>", lambda _e: self._on_remove_selected())
        self.tree.bind("<BackSpace>", lambda _e: self._on_remove_selected())

        # Zusammenfassung & Warnhinweise
        ttk.Label(files_frame, textvariable=self._summary_var, style="Summary.TLabel").pack(
            anchor=tk.W, pady=(8, 4)
        )

        self.issues_box = tk.Text(
            files_frame,
            height=3,
            wrap=tk.WORD,
            font=self._font_sub,
            relief=tk.SOLID,
            borderwidth=1,
            background="#f8fafc",
            foreground="#1e293b",
            padx=8,
            pady=5,
            state=tk.DISABLED,
        )
        self.issues_box.tag_configure("error", foreground="#991b1b")
        self.issues_box.tag_configure("warning", foreground="#9a3412")
        self.issues_box.tag_configure("info", foreground="#1e3a8a")
        self.issues_box.tag_configure("ok", foreground="#14532d")
        self.issues_box.pack(fill=tk.X)

        # --- Schritt 2: Verbinden & Fortschritt ---
        action_frame = ttk.LabelFrame(container, text="2. Verbinden & Speichern", padding=10)
        action_frame.pack(fill=tk.X, pady=(0, 10))

        format_row = ttk.Frame(action_frame)
        format_row.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(format_row, text="Zielformat:").pack(side=tk.LEFT, padx=(0, 8))
        self.rb_xlsx = ttk.Radiobutton(
            format_row,
            text="Excel (.xlsx)",
            value="xlsx",
            variable=self._output_format_var,
            command=self._on_format_changed,
        )
        self.rb_xlsx.pack(side=tk.LEFT, padx=(0, 12))

        self.rb_csv = ttk.Radiobutton(
            format_row,
            text="CSV (.csv)",
            value="csv",
            variable=self._output_format_var,
            command=self._on_format_changed,
        )
        self.rb_csv.pack(side=tk.LEFT, padx=(0, 16))

        self.lbl_csv_profile = ttk.Label(format_row, text="CSV-Variante:")
        self.lbl_csv_profile.pack(side=tk.LEFT, padx=(0, 6))

        self.cmb_csv_profile = ttk.Combobox(
            format_row,
            textvariable=self._csv_profile_var,
            values=list(self._csv_profile_label_to_key.keys()),
            state="disabled",
            width=54,
        )
        self.cmb_csv_profile.pack(side=tk.LEFT, fill=tk.X, expand=True)

        action_top = ttk.Frame(action_frame)
        action_top.pack(fill=tk.X)

        self.btn_merge = ttk.Button(
            action_top,
            text="Zusammenführen & Speichern unter…",
            style="Accent.TButton",
            command=self._on_merge,
        )
        self.btn_merge.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_cancel = ttk.Button(action_top, text="Abbrechen", command=self._on_cancel, state=tk.DISABLED)
        self.btn_cancel.pack(side=tk.LEFT, padx=(0, 14))

        ttk.Label(action_top, textvariable=self._status_var).pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.progress = ttk.Progressbar(action_frame, mode="determinate", maximum=100)
        self.progress.pack(fill=tk.X, pady=(8, 0))

        # --- Schritt 3: Prüfbericht ---
        report_frame = ttk.LabelFrame(container, text="3. Automatischer Prüfbericht", padding=10)
        report_frame.pack(fill=tk.BOTH, expand=True)

        report_wrap = ttk.Frame(report_frame)
        report_wrap.pack(fill=tk.BOTH, expand=True)

        self.report_text = tk.Text(
            report_wrap,
            height=11,
            wrap=tk.NONE,
            font=self._font_mono,
            relief=tk.SOLID,
            borderwidth=1,
            background="#f8fafc",
            foreground="#0f172a",
            padx=10,
            pady=8,
            state=tk.DISABLED,
        )
        rep_y = ttk.Scrollbar(report_wrap, orient=tk.VERTICAL, command=self.report_text.yview)
        rep_x = ttk.Scrollbar(report_wrap, orient=tk.HORIZONTAL, command=self.report_text.xview)
        self.report_text.configure(yscrollcommand=rep_y.set, xscrollcommand=rep_x.set)

        self.report_text.grid(row=0, column=0, sticky="nsew")
        rep_y.grid(row=0, column=1, sticky="ns")
        rep_x.grid(row=1, column=0, sticky="ew")
        report_wrap.rowconfigure(0, weight=1)
        report_wrap.columnconfigure(0, weight=1)

        report_btns = ttk.Frame(report_frame)
        report_btns.pack(fill=tk.X, pady=(8, 0))

        self.btn_copy_report = ttk.Button(
            report_btns, text="Prüfbericht kopieren", command=self._on_copy_report, state=tk.DISABLED
        )
        self.btn_copy_report.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_open_folder = ttk.Button(
            report_btns, text="Zielordner öffnen", command=self._on_open_folder, state=tk.DISABLED
        )
        self.btn_open_folder.pack(side=tk.LEFT)

        self._set_report_text(
            "Noch kein Zusammenführen ausgeführt.\n"
            "Nach dem Speichern wird die erzeugte Datei (.xlsx oder .csv) automatisch erneut eingelesen "
            "und auf Zeilenanzahl, Spaltenstruktur, Datumsbereich, Kontrollsummen und Grenzzeilen geprüft."
        )

    # --- Aktionen: Dateiliste ---

    def _on_add_files(self) -> None:
        if self._is_busy:
            return

        selected = filedialog.askopenfilenames(
            parent=self.root,
            title="Excel-Dateien (.xlsx) zum Verbinden auswählen",
            initialdir=self._last_open_dir,
            filetypes=[("Excel-Dateien (*.xlsx)", "*.xlsx"), ("Alle Dateien", "*.*")],
        )
        if not selected:
            return

        self._last_open_dir = os.path.dirname(selected[0])

        existing_paths = {info.path for info in self._inspections}
        new_paths: List[str] = []
        skipped_dupes: List[str] = []

        for raw_path in selected:
            resolved = str(Path(raw_path).resolve())
            if resolved in existing_paths or resolved in new_paths:
                skipped_dupes.append(os.path.basename(resolved))
            else:
                new_paths.append(resolved)

        if skipped_dupes:
            messagebox.showinfo(
                "Bereits in der Liste",
                "Folgende bereits ausgewählte Dateien wurden übersprungen:\n• "
                + "\n• ".join(skipped_dupes),
                parent=self.root,
            )

        if not new_paths:
            return

        self._set_busy(True, f"Analysiere {len(new_paths)} Datei(en)…")
        self.progress.configure(mode="determinate", value=0, maximum=len(new_paths))

        def worker() -> None:
            results: List[FileInspection] = []
            for idx, p in enumerate(new_paths, 1):
                self.root.after(
                    0,
                    lambda i=idx, name=os.path.basename(p): self._update_progress(
                        i - 1, len(new_paths), f"Analysiere Datei {i}/{len(new_paths)}: {name}…"
                    ),
                )
                results.append(inspect_xlsx(p, compute_hash=True))
            self.root.after(0, lambda: self._on_files_inspected(results))

        threading.Thread(target=worker, daemon=True).start()

    def _on_files_inspected(self, new_inspections: Sequence[FileInspection]) -> None:
        self._inspections.extend(new_inspections)
        if self._auto_sort_var.get():
            self._inspections = sort_by_date(self._inspections)

        self._set_busy(False, f"{len(new_inspections)} Datei(en) analysiert und hinzugefügt.")
        self.progress.configure(value=0)
        self._revalidate_and_render()

    def _on_remove_selected(self) -> None:
        if self._is_busy:
            return
        selected_ids = set(self.tree.selection())
        if not selected_ids:
            return
        self._inspections = [info for info in self._inspections if info.path not in selected_ids]
        self._revalidate_and_render()
        self._status_var.set("Ausgewählte Datei(en) entfernt.")

    def _on_clear_all(self) -> None:
        if self._is_busy or not self._inspections:
            return
        self._inspections.clear()
        self._revalidate_and_render()
        self._status_var.set("Dateiliste geleert.")

    def _on_sort_by_date(self) -> None:
        if self._is_busy or not self._inspections:
            return
        self._inspections = sort_by_date(self._inspections)
        self._revalidate_and_render()
        self._status_var.set("Dateien chronologisch nach Zeitraum (BELEGDAT) sortiert.")

    def _on_sort_by_name(self) -> None:
        if self._is_busy or not self._inspections:
            return
        self._inspections = sort_by_name(self._inspections)
        self._revalidate_and_render()
        self._status_var.set("Dateien nach Dateiname sortiert.")

    def _on_move_selected(self, delta: int) -> None:
        if self._is_busy:
            return
        selected = self.tree.selection()
        if len(selected) != 1:
            return
        target_path = selected[0]
        indices = [i for i, info in enumerate(self._inspections) if info.path == target_path]
        if not indices:
            return
        idx = indices[0]
        new_idx = idx + delta
        if not (0 <= new_idx < len(self._inspections)):
            return

        self._inspections[idx], self._inspections[new_idx] = (
            self._inspections[new_idx],
            self._inspections[idx],
        )
        self._revalidate_and_render()
        self.tree.selection_set(target_path)
        self.tree.see(target_path)

    # --- Validierung & UI-Darstellung ---

    def _on_format_changed(self) -> None:
        if self._inspections:
            self._revalidate_and_render()
        else:
            self._refresh_ui_state()

    def _revalidate_and_render(self) -> None:
        target_format = self._output_format_var.get()
        self._validation = validate_inspections(self._inspections, target_format=target_format)

        # Treeview neu befüllen
        prev_selection = set(self.tree.selection())
        self.tree.delete(*self.tree.get_children())

        for idx, info in enumerate(self._inspections, 1):
            level, status_label = self._validation.file_statuses.get(info.path, ("ok", "OK"))
            rows_display = "–" if info.error else format_int(info.data_rows)
            self.tree.insert(
                "",
                tk.END,
                iid=info.path,
                values=(
                    idx,
                    info.filename,
                    info.date_range_str,
                    rows_display,
                    format_filesize(info.file_size),
                    status_label,
                ),
                tags=(level,),
            )
            if info.path in prev_selection:
                self.tree.selection_add(info.path)

        # Zusammenfassung aktualisieren
        if not self._inspections:
            self._summary_var.set("Keine Dateien ausgewählt.")
        else:
            mins = [f.min_belegdat for f in self._inspections if f.min_belegdat is not None]
            maxs = [f.max_belegdat for f in self._inspections if f.max_belegdat is not None]
            overall_range = (
                f"{format_excel_date(min(mins))} – {format_excel_date(max(maxs))}"
                if mins and maxs
                else "–"
            )
            limit_info = (
                f"({self._validation.limit_percent:.1f} % des Excel-Limits von {format_int(EXCEL_MAX_DATA_ROWS)})"
                if target_format == "xlsx"
                else "(CSV – ohne Excel-Zeilenlimit)"
            )
            self._summary_var.set(
                f"{len(self._inspections)} Datei(en)  |  "
                f"{format_int(self._validation.total_data_rows)} Datenzeilen {limit_info}  |  "
                f"Gesamtzeitraum: {overall_range}"
            )

        # Hinweis-/Warnungsbox aktualisieren
        self.issues_box.configure(state=tk.NORMAL)
        self.issues_box.delete("1.0", tk.END)
        if not self._inspections:
            self.issues_box.insert(
                tk.END,
                "Wähle über „Dateien hinzufügen…“ zwei oder mehr monatliche .xlsx-Dateien aus.",
                "info",
            )
        elif not self._validation.issues:
            self.issues_box.insert(
                tk.END,
                "✓ Alle Vorab-Prüfungen bestanden: 17 Spalten identisch, keine Duplikate, "
                "keine Zeitraum-Überschneidungen, Zeilenanzahl im sicheren Bereich.",
                "ok",
            )
        else:
            prefixes = {"error": "✗ FEHLER: ", "warning": "⚠ WARNUNG: ", "info": "ℹ HINWEIS: "}
            for idx, issue in enumerate(self._validation.issues):
                if idx > 0:
                    self.issues_box.insert(tk.END, "\n")
                self.issues_box.insert(tk.END, prefixes[issue.level] + issue.message, issue.level)
        self.issues_box.configure(state=tk.DISABLED)

        self._refresh_ui_state()

    def _refresh_ui_state(self) -> None:
        has_files = len(self._inspections) > 0
        has_selection = len(self.tree.selection()) > 0
        single_selected = len(self.tree.selection()) == 1
        can_merge = bool(self._validation and self._validation.can_merge)

        normal_if = lambda cond: tk.NORMAL if (cond and not self._is_busy) else tk.DISABLED

        self.btn_add.configure(state=normal_if(True))
        self.btn_remove.configure(state=normal_if(has_selection))
        self.btn_clear.configure(state=normal_if(has_files))
        self.btn_sort_date.configure(state=normal_if(len(self._inspections) > 1))
        self.btn_sort_name.configure(state=normal_if(len(self._inspections) > 1))
        self.btn_up.configure(state=normal_if(single_selected))
        self.btn_down.configure(state=normal_if(single_selected))
        self.chk_auto_sort.configure(state=normal_if(True))
        self.rb_xlsx.configure(state=normal_if(True))
        self.rb_csv.configure(state=normal_if(True))
        is_csv = self._output_format_var.get() == "csv"
        self.cmb_csv_profile.configure(state="readonly" if (is_csv and not self._is_busy) else "disabled")
        self.lbl_csv_profile.configure(state=tk.NORMAL if is_csv else tk.DISABLED)
        self.btn_merge.configure(state=normal_if(can_merge))
        self.btn_cancel.configure(state=tk.NORMAL if (self._is_busy and self._cancel_event) else tk.DISABLED)

        has_report = self._last_report is not None
        self.btn_copy_report.configure(state=normal_if(has_report))
        self.btn_open_folder.configure(
            state=normal_if(has_report and os.path.exists(self._last_report.output_path))
        )

    # --- Aktionen: Zusammenführen & Nachprüfen ---

    def _on_merge(self) -> None:
        if self._is_busy or not self._validation or not self._validation.can_merge:
            return

        # Bei Warnungen (z. B. Zeitraum-Überschneidung / Duplikat) explizit bestätigen lassen
        if self._validation.warnings:
            warn_lines = "\n• ".join(w.message for w in self._validation.warnings)
            proceed = messagebox.askyesno(
                "Warnungen vor dem Zusammenführen",
                f"Es wurden folgende Hinweise erkannt:\n\n• {warn_lines}\n\n"
                "Möchtest du die Dateien trotzdem zusammenführen?",
                icon=messagebox.WARNING,
                parent=self.root,
            )
            if not proceed:
                return

        selected_fmt = self._output_format_var.get()
        suggested_name = suggest_output_filename(self._inspections, target_format=selected_fmt)
        if selected_fmt == "csv":
            filetypes = [("CSV-Datei (*.csv)", "*.csv"), ("Excel-Datei (*.xlsx)", "*.xlsx")]
            default_ext = ".csv"
        else:
            filetypes = [("Excel-Datei (*.xlsx)", "*.xlsx"), ("CSV-Datei (*.csv)", "*.csv")]
            default_ext = ".xlsx"

        save_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Verbundene Datei speichern unter",
            initialdir=self._last_save_dir,
            initialfile=suggested_name,
            defaultextension=default_ext,
            filetypes=filetypes,
        )
        if not save_path:
            return

        lower_path = save_path.lower()
        if lower_path.endswith(".csv"):
            actual_fmt = "csv"
        elif lower_path.endswith(".xlsx"):
            actual_fmt = "xlsx"
        else:
            actual_fmt = selected_fmt
            save_path += f".{actual_fmt}"

        # Synchronisiere Radio-Auswahl, falls der Nutzer im Speicherdialog eine andere Endung gewählt hat
        if actual_fmt != selected_fmt:
            self._output_format_var.set(actual_fmt)
            self._revalidate_and_render()
            if self._validation and not self._validation.can_merge:
                messagebox.showerror(
                    "Format nicht möglich",
                    "Das gewählte Zielformat ist für diese Dateimenge nicht zulässig "
                    "(siehe Hinweise im Hauptfenster).",
                    parent=self.root,
                )
                return

        resolved_target = str(Path(save_path).resolve())
        source_paths = {info.path for info in self._inspections}
        if resolved_target in source_paths:
            messagebox.showerror(
                "Ungültiger Zielpfad",
                "Die Zieldatei darf nicht direkt eine der ausgewählten Quelldateien überschreiben.\n\n"
                "Bitte wähle einen anderen Dateinamen oder Ordner.",
                parent=self.root,
            )
            return

        self._last_save_dir = os.path.dirname(resolved_target)
        sources_snapshot = list(self._inspections)
        csv_profile_key = self._csv_profile_label_to_key.get(self._csv_profile_var.get(), "standard")

        self._cancel_event = threading.Event()
        self._set_busy(True, f"Starte Zusammenführung ({actual_fmt.upper()})…")
        self.progress.configure(mode="determinate", value=0, maximum=100)
        self._set_report_text("Zusammenführung läuft… Prüfbericht wird nach dem Speichern erstellt.")

        def progress_cb(stage: str, current: int, total: int, message: str) -> None:
            if stage == "merge":
                pct = int((current / max(1, total)) * 80)
            elif stage == "pack":
                pct = 86
            else:  # verify
                pct = 94
            self.root.after(0, lambda p=pct, m=message: self._update_progress(p, 100, m))

        def worker() -> None:
            try:
                report = merge_and_verify(
                    source_inspections=sources_snapshot,
                    output_path=resolved_target,
                    sheet_name="Positionsjournal",
                    progress_callback=progress_cb,
                    cancel_event=self._cancel_event,
                    output_format=actual_fmt,
                    csv_profile_key=csv_profile_key,
                )
                self.root.after(0, lambda r=report: self._on_merge_finished(r))
            except MergeCancelledError:
                self.root.after(0, self._on_merge_cancelled)
            except Exception as exc:
                self.root.after(0, lambda e=exc: self._on_merge_error(e))

        threading.Thread(target=worker, daemon=True).start()

    def _on_cancel(self) -> None:
        if self._cancel_event:
            self._cancel_event.set()
            self._status_var.set("Abbruch wird ausgeführt…")
            self.btn_cancel.configure(state=tk.DISABLED)

    def _on_merge_finished(self, report: MergeReport) -> None:
        self._cancel_event = None
        self._last_report = report
        self.progress.configure(value=100)
        self._set_report_text(report.format_text())

        if report.passed:
            self._set_busy(
                False,
                f"Fertig! {format_int(report.output_inspection.data_rows)} Zeilen verbunden & geprüft "
                f"({report.duration_seconds:.1f} s).",
            )
            messagebox.showinfo(
                "Erfolgreich verbunden & geprüft",
                f"Die Datei wurde erfolgreich erstellt und unabhängig geprüft:\n\n"
                f"{report.output_path}\n\n"
                f"• Datenzeilen: {format_int(report.output_inspection.data_rows)}\n"
                f"• Dateigröße: {format_filesize(report.output_size)}\n"
                f"• Kontrollsummen: Alle 5 Kennzahlen stimmen exakt überein (Differenz = 0,00).",
                parent=self.root,
            )
        else:
            self._set_busy(False, "ACHTUNG: Nachprüfung meldet Abweichungen – bitte Prüfbericht lesen!")
            messagebox.showerror(
                "Prüfung fehlgeschlagen",
                "Beim unabhängigen Nachprüfen der Zieldatei wurden Abweichungen festgestellt.\n"
                "Bitte prüfe den detaillierten Prüfbericht im Hauptfenster.",
                parent=self.root,
            )

    def _on_merge_cancelled(self) -> None:
        self._cancel_event = None
        self.progress.configure(value=0)
        self._set_busy(False, "Vorgang abgebrochen. Es wurde keine Zieldatei überschrieben.")
        self._set_report_text("Vorgang durch Benutzer abgebrochen.")

    def _on_merge_error(self, exc: Exception) -> None:
        self._cancel_event = None
        self.progress.configure(value=0)
        self._set_busy(False, f"Fehler beim Zusammenführen: {exc}")
        self._set_report_text(f"FEHLER beim Zusammenführen:\n{exc}")
        messagebox.showerror("Fehler", f"Der Vorgang konnte nicht abgeschlossen werden:\n\n{exc}", parent=self.root)

    # --- Aktionen: Bericht ---

    def _on_copy_report(self) -> None:
        if not self._last_report:
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(self._last_report.format_text())
        self._status_var.set("Prüfbericht in die Zwischenablage kopiert.")

    def _on_open_folder(self) -> None:
        if not self._last_report:
            return
        try:
            _reveal_in_file_manager(self._last_report.output_path)
        except Exception as exc:
            messagebox.showerror("Fehler", f"Zielordner konnte nicht geöffnet werden:\n{exc}", parent=self.root)

    # --- Hilfsmethoden ---

    def _set_busy(self, busy: bool, message: str) -> None:
        self._is_busy = busy
        self._status_var.set(message)
        self.root.configure(cursor="watch" if busy else "")
        self._refresh_ui_state()

    def _update_progress(self, current: int, maximum: int, message: str) -> None:
        self.progress.configure(maximum=max(1, maximum), value=current)
        self._status_var.set(message)

    def _set_report_text(self, text: str) -> None:
        self.report_text.configure(state=tk.NORMAL)
        self.report_text.delete("1.0", tk.END)
        self.report_text.insert(tk.END, text)
        self.report_text.configure(state=tk.DISABLED)


def run_gui() -> None:
    """Startet die Desktop-Anwendung."""
    if sys.platform == "darwin" and tk.TkVersion < 8.6:
        msg = (
            f"Hinweis: Dieses Python nutzt das veraltete macOS System-Tk {tk.TkVersion}, "
            "das auf aktuellen macOS-Versionen nur ein leeres Fenster darstellt.\n"
            "Bitte starte das Programm mit einer aktuellen Python-Version von python.org "
            "(oder per Doppelklick auf Start_macOS.command)."
        )
        print(msg, file=sys.stderr)
        try:
            subprocess.run(
                ["osascript", "-e", f'display alert "Veraltetes System-Tk ({tk.TkVersion})" message "{msg}" as warning'],
                check=False,
            )
        except Exception:
            pass
        return

    _enable_windows_dpi_awareness()
    root = tk.Tk()
    PositionsjournalApp(root)

    # Fenster auf macOS zuverlässig in den Vordergrund bringen
    if sys.platform == "darwin":
        root.lift()
        root.attributes("-topmost", True)
        root.after(200, lambda: root.attributes("-topmost", False))

    root.mainloop()
