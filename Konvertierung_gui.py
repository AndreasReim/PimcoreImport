# GUI für Pimcore-Konvertierung (Drag & Drop + Skriptstart + Live-Log)
# Abhängigkeit: pip install windnd

import os
import queue
import shutil
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

try:
    import windnd
except ImportError:
    windnd = None

def application_dir() -> Path:
    """Projektroot: Ordner der .exe (PyInstaller) bzw. von Konvertierung_gui.py (Entwicklung)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


BASE_DIR = application_dir()
IN_DIR = BASE_DIR / "in"
SCRIPT_PATH = BASE_DIR / "Konvertierung.py"
CONVERTER_EXE = BASE_DIR / "Konvertierung" / "Konvertierung.exe"
CONVERTER_EXE_FLAT = BASE_DIR / "Konvertierung.exe"

VALID_CATEGORIES = ("Kurse", "Touren", "Veranstaltungen")
CATEGORIES = {name: IN_DIR / name for name in VALID_CATEGORIES}


def in_category_dir(category: str) -> Path:
    """Zielordner in\\<Kategorie> unterhalb von BASE_DIR (absolut aufgelöst)."""
    if category not in VALID_CATEGORIES:
        raise ValueError(f"Unbekannte Kategorie: {category!r}")
    target = (IN_DIR / category).resolve()
    in_root = IN_DIR.resolve()
    try:
        target.relative_to(in_root)
    except ValueError as exc:
        raise ValueError(f"Ungültiger Zielpfad: {target}") from exc
    if target.parent != in_root:
        raise ValueError(f"Zielpfad liegt nicht in {in_root}: {target}")
    return target


def converter_command() -> list[str]:
    """Befehlszeile zum Start von Konvertierung (Python-Skript oder PyInstaller-.exe)."""
    if getattr(sys, "frozen", False):
        for exe in (CONVERTER_EXE, CONVERTER_EXE_FLAT):
            if exe.is_file():
                return [str(exe)]
        raise FileNotFoundError(
            "Konvertierung.exe nicht gefunden. Erwartet:\n"
            f"  {CONVERTER_EXE}\n"
            f"  {CONVERTER_EXE_FLAT}\n"
            "(compile.bat baut Konvertierung.exe mit.)"
        )
    if not SCRIPT_PATH.is_file():
        raise FileNotFoundError(f"Skript nicht gefunden: {SCRIPT_PATH}")
    return [sys.executable, "-u", str(SCRIPT_PATH)]


def normalize_path(raw_path) -> Path:
    if isinstance(raw_path, bytes):
        text = raw_path.decode("mbcs", errors="replace")
    else:
        text = str(raw_path)
    return Path(text.strip().strip("\x00"))


def is_xlsx(path: Path) -> bool:
    return path.suffix.lower() == ".xlsx"


def copy_xlsx_files(paths, category: str) -> tuple[int, list[str]]:
    target_dir = in_category_dir(category)
    target_dir.mkdir(parents=True, exist_ok=True)

    copied = 0
    messages: list[str] = []

    for raw in paths:
        source = normalize_path(raw)
        if not source.is_file():
            messages.append(f"Übersprungen (keine Datei): {source.name}")
            continue
        if not is_xlsx(source):
            messages.append(f"Übersprungen (keine .xlsx): {source.name}")
            continue

        destination = target_dir / source.name
        shutil.copy2(source, destination)
        copied += 1
        rel_dest = destination.relative_to(BASE_DIR)
        messages.append(f"{category}: {source.name} → {rel_dest}")

    return copied, messages


def has_input_xlsx() -> bool:
    for name in VALID_CATEGORIES:
        folder = in_category_dir(name)
        if not folder.is_dir():
            continue
        for path in folder.iterdir():
            if path.is_file() and is_xlsx(path):
                return True
    return False


class KonvertierungApp(tk.Tk):
    def __init__(self) -> None:
        os.chdir(BASE_DIR)
        super().__init__()
        self.title("Pimcore Import – Konvertierung")
        self.minsize(720, 480)
        self._running = False
        self._proc: subprocess.Popen[str] | None = None
        self._output_queue: queue.Queue[object] = queue.Queue()
        self._drop_queue: queue.Queue[tuple[list, str]] = queue.Queue()
        self._build_ui()
        self.after(100, self._poll_drop_queue)
        self.after(100, self._poll_output_queue)

        if windnd is None:
            messagebox.showwarning(
                "Drag & Drop nicht verfügbar",
                "Modul 'windnd' fehlt.\n\n"
                "Bitte installieren:\n  py -m pip install windnd\n\n"
                "Alternativ können Sie pro Bereich „Dateien wählen…“ nutzen.",
            )

    def _build_ui(self) -> None:
        header = ttk.Label(
            self,
            text="Excel-Dateien (.xlsx) auf einen Bereich ziehen oder Dateien wählen",
            font=("Segoe UI", 11),
        )
        header.pack(padx=12, pady=(12, 8), anchor="w")

        zones = ttk.Frame(self)
        zones.pack(fill="both", expand=True, padx=12, pady=4)

        for col, category in enumerate(CATEGORIES):
            zones.columnconfigure(col, weight=1)
            self._add_drop_zone(zones, category, col)

        actions = ttk.Frame(self)
        actions.pack(fill="x", padx=12, pady=8)

        self.btn_start = ttk.Button(
            actions,
            text="Konvertierung starten",
            command=self._start_conversion,
            state="disabled",
        )
        self.btn_start.pack(side="left")

        ttk.Button(actions, text="Protokoll leeren", command=self._clear_log).pack(
            side="left", padx=(8, 0)
        )
        ttk.Button(actions, text="Beenden", command=self.destroy).pack(side="right")

        log_frame = ttk.LabelFrame(self, text="Konvertierungs-Log")
        log_frame.pack(fill="both", expand=True, padx=12, pady=(4, 12))

        self.log = tk.Text(
            log_frame,
            height=12,
            wrap="word",
            state="disabled",
            font=("Consolas", 9),
        )
        scroll = ttk.Scrollbar(log_frame, command=self.log.yview)
        self.log.configure(yscrollcommand=scroll.set)
        self.log.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=8)
        scroll.pack(side="right", fill="y", padx=(0, 8), pady=8)

        self._log(f"Bereit. Basis: {BASE_DIR}")
        self._log("Ziel beim Ablegen: in\\<Kategorie> (Kurse | Touren | Veranstaltungen)")
        self._update_start_button_state()

    def _update_start_button_state(self) -> None:
        if self._running:
            return
        if has_input_xlsx():
            self.btn_start.configure(state="normal")
        else:
            self.btn_start.configure(state="disabled")

    def _add_drop_zone(self, parent: ttk.Frame, category: str, column: int) -> None:
        frame = ttk.LabelFrame(parent, text=category)
        frame.grid(row=0, column=column, sticky="nsew", padx=6, pady=4)
        parent.rowconfigure(0, weight=1)

        drop = tk.Label(
            frame,
            text="Dateien hier ablegen\n(nur .xlsx)",
            relief="groove",
            bg="#f0f4f8",
            fg="#1a365d",
            font=("Segoe UI", 10),
            padx=16,
            pady=36,
            cursor="hand2",
        )
        drop.pack(fill="both", expand=True, padx=10, pady=10)

        ttk.Button(
            frame,
            text="Dateien wählen…",
            command=lambda c=category: self._pick_files(c),
        ).pack(pady=(0, 10))

        if windnd is not None:
            windnd.hook_dropfiles(
                drop,
                func=lambda files, cat=category: self._enqueue_drop(files, cat),
                force_unicode=True,
            )

    def _enqueue_drop(self, files, category: str) -> None:
        """windnd-Callback: nur Queue befüllen, kein Tkinter-Zugriff."""
        if self._running:
            return
        self._drop_queue.put((list(files), category))

    def _poll_drop_queue(self) -> None:
        try:
            while True:
                files, category = self._drop_queue.get_nowait()
                self._process_drop(files, category)
        except queue.Empty:
            pass
        finally:
            self.after(100, self._poll_drop_queue)

    def _process_drop(self, files, category: str) -> None:
        try:
            target_dir = in_category_dir(category)
            copied, messages = copy_xlsx_files(files, category)
            for line in messages:
                self._log(line)
            if copied:
                self._log(
                    f"{copied} Datei(en) nach {target_dir.relative_to(BASE_DIR)} kopiert."
                )
            else:
                self._log(f"{category}: keine gültigen .xlsx-Dateien übernommen.")
            self._update_start_button_state()
        except ValueError as exc:
            self._log(f"Ungültiger Zielordner ({category}): {exc}")
            messagebox.showerror("Zielordner", str(exc))
        except OSError as exc:
            self._log(f"Fehler beim Kopieren ({category}): {exc}")
            messagebox.showerror("Kopierfehler", str(exc))

    def _pick_files(self, category: str) -> None:
        paths = filedialog.askopenfilenames(
            title=f"Excel-Dateien für {category}",
            filetypes=[("Excel-Arbeitsmappe", "*.xlsx"), ("Alle Dateien", "*.*")],
            initialdir=str(BASE_DIR),
        )
        if paths:
            self._process_drop(paths, category)

    def _start_conversion(self) -> None:
        if self._running:
            return
        if not has_input_xlsx():
            messagebox.showinfo(
                "Keine Eingabedateien",
                "Bitte zuerst mindestens eine .xlsx-Datei in einen der Bereiche "
                "(Kurse, Touren, Veranstaltungen) ablegen.",
            )
            return
        try:
            cmd = converter_command()
        except FileNotFoundError as exc:
            messagebox.showerror("Fehler", str(exc))
            return

        self._running = True
        self.btn_start.configure(state="disabled")
        self._log("--- Konvertierung gestartet ---")
        self._log(f"Befehl: {' '.join(cmd)}")

        env = os.environ.copy()
        env["PIMCORE_GUI"] = "1"

        try:
            self._proc = subprocess.Popen(
                cmd,
                cwd=str(BASE_DIR),
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
                env=env,
            )
        except OSError as exc:
            self._conversion_finished(-1, str(exc))
            return

        thread = threading.Thread(target=self._read_subprocess_output, daemon=True)
        thread.start()

    def _read_subprocess_output(self) -> None:
        """Nur stdout lesen und in Queue stellen – kein Tkinter, kein after()."""
        try:
            assert self._proc is not None and self._proc.stdout is not None
            for line in self._proc.stdout:
                self._output_queue.put(line)
            return_code = self._proc.wait()
            self._output_queue.put(("done", return_code, None))
        except Exception as exc:
            self._output_queue.put(("done", -1, str(exc)))

    def _poll_output_queue(self) -> None:
        try:
            while True:
                item = self._output_queue.get_nowait()
                if isinstance(item, tuple) and item[0] == "done":
                    _, return_code, error = item
                    self._conversion_finished(return_code, error)
                else:
                    self._append_log_line(item)
        except queue.Empty:
            pass
        self.after(100, self._poll_output_queue)

    def _append_log_line(self, line: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", line)
        self.log.see("end")
        self.log.configure(state="disabled")

    def _conversion_finished(self, return_code: int, error: str | None) -> None:
        self._proc = None
        self._running = False
        self._update_start_button_state()
        if error:
            self._log(f"Fehler beim Start: {error}")
        elif return_code != 0:
            self._log(f"--- Beendet mit Fehlercode {return_code} ---")
        else:
            self._log("--- Konvertierung beendet ---")
            self._log(
                "Hinweis: Verarbeitete Dateien liegen in .\\done\\<Kategorie>. "
                "Neue .xlsx-Dateien per Drag & Drop ablegen, um erneut zu konvertieren."
            )

    def _clear_log(self) -> None:
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def _log(self, message: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", message + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")


def main() -> None:
    app = KonvertierungApp()
    app.mainloop()


if __name__ == "__main__":
    main()
