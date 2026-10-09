"""
Word to PDF Converter / Convertisseur Word vers PDF

Install / Installation:
    pip install -r requirements.txt

Run / Lancement:
    python word_to_pdf_converter.py            (language prompt at startup)
    python word_to_pdf_converter.py --lang en  (skip the prompt)
    python word_to_pdf_converter.py --lang fr
"""
import argparse
import json
import os
import queue
import shutil
import subprocess
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

try:
    import customtkinter as ctk
except ImportError:
    raise SystemExit("Missing module / Module manquant:\n  pip install customtkinter")

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_OK = True
except ImportError:
    DND_OK = False

EXTENSIONS = {".doc", ".docx"}
CONFIG = Path.home() / ".word_to_pdf_converter.json"
CONFIG_LEGACY = Path.home() / ".convertisseur_word_pdf.json"

THEME_KEYS = ["light", "dark", "system"]
ENGINE_KEYS = ["auto", "word", "libreoffice"]
LEGACY_VALUES = {
    "Clair": "light", "Sombre": "dark", "Système": "system",
    "Automatique": "auto", "Word": "word", "LibreOffice": "libreoffice",
}

LOG_COLORS = {"ok": "#27ae60", "skip": "#95a5a6", "error": "#e74c3c"}


# ---------------------------------------------------------------------------
# Translations
# ---------------------------------------------------------------------------

TEXTS = {
    "fr": {
        "app_title": "Convertisseur Word → PDF",
        "sources": "Dossiers sources",
        "entry_ph": "Collez un chemin de dossier puis appuyez sur Entrée",
        "add": "Ajouter",
        "browse": "Parcourir…",
        "dnd_tip": "Astuce : glissez-déposez des dossiers dans la fenêtre.",
        "dnd_missing": "Glisser-déposer indisponible (pip install tkinterdnd2).",
        "clear_all": "Tout vider",
        "no_folder_added": "Aucun dossier ajouté",
        "options": "Options",
        "subfolders": "Inclure les sous-dossiers",
        "overwrite": "Écraser les PDF existants",
        "engine_label": "Moteur :",
        "engine_auto": "Automatique",
        "engine_word": "Word",
        "engine_libreoffice": "LibreOffice",
        "theme_light": "Clair",
        "theme_dark": "Sombre",
        "theme_system": "Système",
        "separate_output": "Dossier de sortie séparé",
        "output_ph": "Dossier où enregistrer les PDF",
        "start": "Lancer la conversion",
        "cancel": "Annuler",
        "retry": "Réessayer les erreurs",
        "retry_n": "Réessayer les erreurs ({n})",
        "waiting": "En attente…",
        "cancelling": "Annulation… (fin du fichier en cours)",
        "progress": "{done}/{total} ({pct} %) — {name}",
        "remaining": "reste ~ {time}",
        "estimating": "estimation du temps restant…",
        "state_done": "Terminé",
        "state_cancelled": "Annulé ({done}/{total} traités)",
        "summary": "{state} : {ok} converti(s), {skipped} ignoré(s), {errors} erreur(s).",
        "batch": "--- {n} document(s) à traiter (moteur : {engine}) ---",
        "log_not_dir": "[ignoré] Ce n'est pas un dossier : {name}",
        "log_conflict": "[ignoré] Conflit de nom : {name}",
        "log_exists": "[ignoré] PDF déjà existant : {name}",
        "log_ok": "[OK] {name}",
        "log_error": "[ERREUR] {name} : {err}",
        "dlg_not_found_title": "Dossier introuvable",
        "dlg_not_found_msg": "Ce dossier n'existe pas :\n{path}",
        "dlg_output_title": "Dossier de sortie",
        "dlg_output_msg": "Indiquez un dossier de sortie ou décochez l'option.",
        "dlg_no_folder_title": "Aucun dossier",
        "dlg_no_folder_msg": "Ajoutez au moins un dossier.",
        "dlg_nothing_title": "Rien à convertir",
        "dlg_nothing_msg": "Aucun document Word trouvé.",
        "dlg_choose_folder": "Choisir un dossier",
        "dlg_choose_output": "Choisir le dossier de sortie",
        "dlg_quit_title": "Quitter",
        "dlg_quit_msg": "Une conversion est en cours. Voulez-vous vraiment quitter ?",
        "dlg_conversion": "Conversion",
        "err_word_nopdf": "PDF non créé par Word",
        "err_lo_missing": "LibreOffice introuvable",
        "err_lo_nopdf": "PDF non créé par LibreOffice",
        "err_auto_fail": "Word : {e1} | LibreOffice : {e2}",
    },
    "en": {
        "app_title": "Word to PDF Converter",
        "sources": "Source folders",
        "entry_ph": "Paste a folder path then press Enter",
        "add": "Add",
        "browse": "Browse...",
        "dnd_tip": "Tip: drag and drop folders into the window.",
        "dnd_missing": "Drag and drop unavailable (pip install tkinterdnd2).",
        "clear_all": "Clear all",
        "no_folder_added": "No folder added",
        "options": "Options",
        "subfolders": "Include subfolders",
        "overwrite": "Overwrite existing PDFs",
        "engine_label": "Engine:",
        "engine_auto": "Automatic",
        "engine_word": "Word",
        "engine_libreoffice": "LibreOffice",
        "theme_light": "Light",
        "theme_dark": "Dark",
        "theme_system": "System",
        "separate_output": "Separate output folder",
        "output_ph": "Folder where PDFs will be saved",
        "start": "Start conversion",
        "cancel": "Cancel",
        "retry": "Retry failed files",
        "retry_n": "Retry failed files ({n})",
        "waiting": "Waiting...",
        "cancelling": "Cancelling... (after the current file)",
        "progress": "{done}/{total} ({pct}%) - {name}",
        "remaining": "about {time} left",
        "estimating": "estimating remaining time...",
        "state_done": "Done",
        "state_cancelled": "Cancelled ({done}/{total} processed)",
        "summary": "{state}: {ok} converted, {skipped} skipped, {errors} error(s).",
        "batch": "--- {n} document(s) to process (engine: {engine}) ---",
        "log_not_dir": "[skipped] Not a folder: {name}",
        "log_conflict": "[skipped] Name conflict: {name}",
        "log_exists": "[skipped] PDF already exists: {name}",
        "log_ok": "[OK] {name}",
        "log_error": "[ERROR] {name}: {err}",
        "dlg_not_found_title": "Folder not found",
        "dlg_not_found_msg": "This folder does not exist:\n{path}",
        "dlg_output_title": "Output folder",
        "dlg_output_msg": "Specify an output folder or uncheck the option.",
        "dlg_no_folder_title": "No folder",
        "dlg_no_folder_msg": "Add at least one folder.",
        "dlg_nothing_title": "Nothing to convert",
        "dlg_nothing_msg": "No Word document found.",
        "dlg_choose_folder": "Choose a folder",
        "dlg_choose_output": "Choose the output folder",
        "dlg_quit_title": "Quit",
        "dlg_quit_msg": "A conversion is in progress. Do you really want to quit?",
        "dlg_conversion": "Conversion",
        "err_word_nopdf": "PDF not created by Word",
        "err_lo_missing": "LibreOffice not found",
        "err_lo_nopdf": "PDF not created by LibreOffice",
        "err_auto_fail": "Word: {e1} | LibreOffice: {e2}",
    },
}

LANG = "fr"


def t(key, **kw):
    texte = TEXTS[LANG].get(key) or TEXTS["en"].get(key, key)
    return texte.format(**kw) if kw else texte


# ---------------------------------------------------------------------------
# Conversion
# ---------------------------------------------------------------------------

def via_word(src: Path, dst: Path):
    from docx2pdf import convert
    convert(str(src), str(dst))
    if not dst.exists():
        raise RuntimeError(t("err_word_nopdf"))


def find_libreoffice():
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if exe:
        return exe
    for chemin in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if Path(chemin).exists():
            return chemin
    return None


def via_libreoffice(src: Path, dst: Path):
    exe = find_libreoffice()
    if not exe:
        raise RuntimeError(t("err_lo_missing"))
    flags = 0x08000000 if os.name == "nt" else 0  # no console window
    subprocess.run(
        [exe, "--headless", "--convert-to", "pdf",
         "--outdir", str(dst.parent), str(src)],
        check=True, capture_output=True, creationflags=flags,
    )
    if not dst.exists():
        raise RuntimeError(t("err_lo_nopdf"))


def convert_file(src: Path, dst: Path, engine: str):
    dst.parent.mkdir(parents=True, exist_ok=True)
    if engine == "word":
        via_word(src, dst)
    elif engine == "libreoffice":
        via_libreoffice(src, dst)
    else:  # auto
        try:
            via_word(src, dst)
        except Exception as e1:
            try:
                via_libreoffice(src, dst)
            except Exception as e2:
                raise RuntimeError(t("err_auto_fail", e1=e1, e2=e2))


def list_documents(folders, include_subfolders=True):
    """Return a list of (file, root_folder)."""
    jobs = []
    for root in folders:
        if include_subfolders:
            walk = os.walk(root)
        else:
            walk = [(str(root), [], os.listdir(root))]
        for path, _, names in walk:
            for name in names:
                if name.startswith("~$"):  # temporary Word files
                    continue
                src = Path(path) / name
                if src.is_file() and src.suffix.lower() in EXTENSIONS:
                    jobs.append((src, root))
    return jobs


def destination(src: Path, root: Path, output):
    """PDF next to the Word file, or in the output folder mirroring the tree."""
    if output is None:
        return src.with_suffix(".pdf")
    root_name = root.name or root.drive.replace(":", "") or "root"
    return (output / root_name / src.relative_to(root)).with_suffix(".pdf")


def fmt_duration(sec):
    sec = int(sec)
    m, s = divmod(sec, 60)
    h, m = divmod(m, 60)
    if h:
        return f"{h}h {m:02d}min"
    if m:
        return f"{m}min {s:02d}s"
    return f"{s}s"


def load_config():
    for chemin in (CONFIG, CONFIG_LEGACY):
        try:
            return json.loads(chemin.read_text(encoding="utf-8"))
        except Exception:
            continue
    return {}


# ---------------------------------------------------------------------------
# Language prompt (shown at launch)
# ---------------------------------------------------------------------------

def choose_language(default="fr"):
    win = tk.Tk()
    win.title("Language / Langue")
    win.resizable(False, False)
    result = {"lang": None}

    def pick(lang):
        result["lang"] = lang
        win.destroy()

    ttk.Label(win, text="Choisissez votre langue\nChoose your language",
              justify="center").pack(padx=40, pady=(22, 14))
    frame = ttk.Frame(win)
    frame.pack(padx=30, pady=(0, 22))
    btn_fr = ttk.Button(frame, text="Français", width=14, command=lambda: pick("fr"))
    btn_en = ttk.Button(frame, text="English", width=14, command=lambda: pick("en"))
    btn_fr.pack(side="left", padx=6)
    btn_en.pack(side="left", padx=6)
    (btn_en if default == "en" else btn_fr).focus_set()

    def on_return(_):
        w = win.focus_get()
        if isinstance(w, ttk.Button):
            w.invoke()
        else:
            pick(default)

    win.bind("<Return>", on_return)
    win.bind("<Escape>", lambda e: win.destroy())

    win.update_idletasks()
    x = (win.winfo_screenwidth() - win.winfo_width()) // 2
    y = (win.winfo_screenheight() - win.winfo_height()) // 3
    win.geometry(f"+{x}+{y}")
    win.mainloop()
    return result["lang"]


# ---------------------------------------------------------------------------
# Main window
# ---------------------------------------------------------------------------

if DND_OK:
    class BaseApp(ctk.CTk, TkinterDnD.DnDWrapper):
        def __init__(self):
            super().__init__()
            self.TkdndVersion = TkinterDnD._require(self)
else:
    class BaseApp(ctk.CTk):
        pass


class Application(BaseApp):
    def __init__(self, cfg):
        super().__init__()

        self.title(t("app_title"))
        self.geometry("880x820")
        self.minsize(780, 720)

        # State
        self.folders = [Path(p) for p in cfg.get("dossiers", []) if Path(p).is_dir()]
        self.failures = []
        self.msg_queue = queue.Queue()
        self.stop_event = threading.Event()
        self.running = False

        # Saved settings (with migration of legacy values)
        theme = LEGACY_VALUES.get(cfg.get("theme"), cfg.get("theme"))
        self.theme_key = theme if theme in THEME_KEYS else "system"
        engine = LEGACY_VALUES.get(cfg.get("moteur"), cfg.get("moteur"))
        engine = engine if engine in ENGINE_KEYS else "auto"

        self.var_sub = ctk.BooleanVar(value=cfg.get("sous_dossiers", True))
        self.var_overwrite = ctk.BooleanVar(value=cfg.get("ecraser", False))
        self.var_output_on = ctk.BooleanVar(value=cfg.get("sortie_actif", False))
        self.var_engine = ctk.StringVar(value=t("engine_" + engine))

        ctk.set_appearance_mode(self.theme_key)
        ctk.set_default_color_theme("blue")

        self._build(cfg.get("sortie", ""))
        self._refresh_list()
        self._update_output_state()

        for w in (self, self.src_frame, self.list_frame):
            self._dnd(w)

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._poll_messages)

    # ----- helpers ----------------------------------------------------------
    def _engine_key(self):
        label = self.var_engine.get()
        for k in ENGINE_KEYS:
            if t("engine_" + k) == label:
                return k
        return "auto"

    # ----- UI construction --------------------------------------------------
    def _build(self, initial_output):
        bold = ctk.CTkFont(weight="bold")

        # Header
        top = ctk.CTkFrame(self, fg_color="transparent")
        top.pack(fill="x", padx=16, pady=(14, 4))
        ctk.CTkLabel(top, text=t("app_title"),
                     font=ctk.CTkFont(size=22, weight="bold")).pack(side="left")
        theme_labels = [t("theme_" + k) for k in THEME_KEYS]
        self.theme_selector = ctk.CTkSegmentedButton(
            top, values=theme_labels, command=self._change_theme)
        self.theme_selector.set(t("theme_" + self.theme_key))
        self.theme_selector.pack(side="right")

        # Source folders
        self.src_frame = ctk.CTkFrame(self)
        self.src_frame.pack(fill="x", padx=16, pady=6)
        ctk.CTkLabel(self.src_frame, text=t("sources"), font=bold)\
            .pack(anchor="w", padx=12, pady=(10, 4))

        row = ctk.CTkFrame(self.src_frame, fg_color="transparent")
        row.pack(fill="x", padx=12)
        self.entry = ctk.CTkEntry(row, placeholder_text=t("entry_ph"))
        self.entry.pack(side="left", fill="x", expand=True)
        self.entry.bind("<Return>", lambda e: self.add_typed_path())
        ctk.CTkButton(row, text=t("add"), width=80, command=self.add_typed_path)\
            .pack(side="left", padx=(8, 0))
        ctk.CTkButton(row, text=t("browse"), width=100, command=self.browse)\
            .pack(side="left", padx=(8, 0))

        self.list_frame = ctk.CTkScrollableFrame(self.src_frame, height=120)
        self.list_frame.pack(fill="x", padx=12, pady=8)

        foot = ctk.CTkFrame(self.src_frame, fg_color="transparent")
        foot.pack(fill="x", padx=12, pady=(0, 10))
        ctk.CTkLabel(foot, text=t("dnd_tip") if DND_OK else t("dnd_missing"),
                     text_color="gray").pack(side="left")
        ctk.CTkButton(foot, text=t("clear_all"), width=90, fg_color="gray40",
                      hover_color="gray30", command=self.clear_all).pack(side="right")

        # Options
        opt = ctk.CTkFrame(self)
        opt.pack(fill="x", padx=16, pady=6)
        ctk.CTkLabel(opt, text=t("options"), font=bold)\
            .pack(anchor="w", padx=12, pady=(10, 4))

        r1 = ctk.CTkFrame(opt, fg_color="transparent")
        r1.pack(fill="x", padx=12, pady=2)
        ctk.CTkCheckBox(r1, text=t("subfolders"), variable=self.var_sub).pack(side="left")
        ctk.CTkCheckBox(r1, text=t("overwrite"), variable=self.var_overwrite)\
            .pack(side="left", padx=20)
        ctk.CTkOptionMenu(r1, values=[t("engine_" + k) for k in ENGINE_KEYS],
                          variable=self.var_engine, width=140).pack(side="right")
        ctk.CTkLabel(r1, text=t("engine_label")).pack(side="right", padx=8)

        r2 = ctk.CTkFrame(opt, fg_color="transparent")
        r2.pack(fill="x", padx=12, pady=(6, 12))
        ctk.CTkCheckBox(r2, text=t("separate_output"), variable=self.var_output_on,
                        command=self._update_output_state).pack(side="left")
        self.btn_output = ctk.CTkButton(r2, text=t("browse"), width=100,
                                        command=self.browse_output)
        self.btn_output.pack(side="right")
        self.entry_output = ctk.CTkEntry(r2, placeholder_text=t("output_ph"))
        self.entry_output.pack(side="right", fill="x", expand=True, padx=(12, 8))
        if initial_output:
            self.entry_output.insert(0, initial_output)

        # Actions
        actions = ctk.CTkFrame(self, fg_color="transparent")
        actions.pack(fill="x", padx=16, pady=6)
        self.btn_start = ctk.CTkButton(actions, text=t("start"), height=36,
                                       command=self.start)
        self.btn_start.pack(side="left")
        self.btn_cancel = ctk.CTkButton(actions, text=t("cancel"), height=36, width=90,
                                        fg_color="#c0392b", hover_color="#962d22",
                                        state="disabled", command=self.cancel)
        self.btn_cancel.pack(side="left", padx=8)
        self.btn_retry = ctk.CTkButton(actions, text=t("retry"), height=36,
                                       fg_color="#d68910", hover_color="#a86b0c",
                                       state="disabled", command=self.retry)
        self.btn_retry.pack(side="left")

        # Progress
        prog = ctk.CTkFrame(self, fg_color="transparent")
        prog.pack(fill="x", padx=16, pady=(6, 0))
        self.bar = ctk.CTkProgressBar(prog)
        self.bar.set(0)
        self.bar.pack(fill="x")
        self.lbl_status = ctk.CTkLabel(prog, text=t("waiting"), anchor="w")
        self.lbl_status.pack(fill="x", pady=(4, 0))

        # Log
        self.log = ctk.CTkTextbox(self, height=160, state="disabled", wrap="none")
        self.log.pack(fill="both", expand=True, padx=16, pady=(6, 16))
        for tag, color in LOG_COLORS.items():
            self.log.tag_config(tag, foreground=color)

    # ----- drag and drop ----------------------------------------------------
    def _dnd(self, widget):
        if not DND_OK:
            return
        try:
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self._on_drop)
        except Exception:
            pass

    def _on_drop(self, event):
        for raw in self.tk.splitlist(event.data):
            path = Path(raw)
            if path.is_dir():
                self._add_folder(path)
            else:
                self._write_log(t("log_not_dir", name=path.name), "skip")

    # ----- theme / output ---------------------------------------------------
    def _change_theme(self, label):
        for k in THEME_KEYS:
            if t("theme_" + k) == label:
                self.theme_key = k
                ctk.set_appearance_mode(k)
                return

    def _update_output_state(self):
        state = "normal" if self.var_output_on.get() else "disabled"
        self.entry_output.configure(state=state)
        self.btn_output.configure(state=state)

    def browse_output(self):
        path = filedialog.askdirectory(title=t("dlg_choose_output"))
        if path:
            self.entry_output.delete(0, "end")
            self.entry_output.insert(0, path)

    # ----- folder management ------------------------------------------------
    def _add_folder(self, path: Path):
        if path in self.folders:
            return
        self.folders.append(path)
        self._refresh_list()

    def add_typed_path(self):
        text = self.entry.get().strip().strip('"').strip("'")
        if not text:
            return
        path = Path(text)
        if not path.is_dir():
            messagebox.showwarning(t("dlg_not_found_title"),
                                   t("dlg_not_found_msg", path=text))
            return
        self._add_folder(path)
        self.entry.delete(0, "end")

    def browse(self):
        path = filedialog.askdirectory(title=t("dlg_choose_folder"))
        if path:
            self._add_folder(Path(path))

    def remove_folder(self, path):
        if path in self.folders:
            self.folders.remove(path)
            self._refresh_list()

    def clear_all(self):
        self.folders.clear()
        self._refresh_list()

    def _refresh_list(self):
        for w in self.list_frame.winfo_children():
            w.destroy()
        if not self.folders:
            ctk.CTkLabel(self.list_frame, text=t("no_folder_added"),
                         text_color="gray").pack(pady=10)
            return
        for d in self.folders:
            row = ctk.CTkFrame(self.list_frame, fg_color="transparent")
            row.pack(fill="x", pady=1)
            ctk.CTkButton(row, text="✕", width=28, height=24,
                          fg_color="transparent", hover_color=("gray80", "gray30"),
                          text_color=("gray20", "gray90"),
                          command=lambda d=d: self.remove_folder(d)).pack(side="right")
            ctk.CTkLabel(row, text=str(d), anchor="w").pack(side="left", fill="x", expand=True)
            self._dnd(row)

    # ----- log --------------------------------------------------------------
    def _write_log(self, text, tag=None):
        self.log.configure(state="normal")
        if tag:
            self.log.insert("end", text + "\n", tag)
        else:
            self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    # ----- start / cancel / retry -------------------------------------------
    def _read_options(self):
        output = None
        if self.var_output_on.get():
            text = self.entry_output.get().strip().strip('"').strip("'")
            output = Path(text) if text else None
        return {
            "subfolders": self.var_sub.get(),
            "overwrite": self.var_overwrite.get(),
            "engine": self._engine_key(),
            "output": output,
        }

    def start(self, jobs=None):
        if self.running:
            return
        if self.var_output_on.get() and not self.entry_output.get().strip():
            messagebox.showwarning(t("dlg_output_title"), t("dlg_output_msg"))
            return
        opts = self._read_options()

        if jobs is None:
            if not self.folders:
                messagebox.showinfo(t("dlg_no_folder_title"), t("dlg_no_folder_msg"))
                return
            jobs = list_documents(self.folders, opts["subfolders"])
            if not jobs:
                messagebox.showinfo(t("dlg_nothing_title"), t("dlg_nothing_msg"))
                return

        self._save_config()
        self.running = True
        self.stop_event.clear()
        self.btn_start.configure(state="disabled")
        self.btn_retry.configure(state="disabled", text=t("retry"))
        self.btn_cancel.configure(state="normal")
        self.bar.set(0)
        self._write_log(t("batch", n=len(jobs), engine=t("engine_" + opts["engine"])))

        threading.Thread(target=self._worker, args=(jobs, opts), daemon=True).start()

    def cancel(self):
        if self.running:
            self.stop_event.set()
            self.btn_cancel.configure(state="disabled")
            self.lbl_status.configure(text=t("cancelling"))

    def retry(self):
        if self.failures:
            self.start(jobs=list(self.failures))

    # ----- background worker ------------------------------------------------
    def _worker(self, jobs, opts):
        # Required to drive Word (COM) from a thread on Windows
        try:
            import pythoncom
            pythoncom.CoInitialize()
        except Exception:
            pass

        stats = {"ok": 0, "skip": 0, "error": 0}
        failures, seen, durations = [], set(), []
        total = len(jobs)
        cancelled = False
        processed = 0

        for i, (src, root) in enumerate(jobs):
            if self.stop_event.is_set():
                cancelled = True
                break

            avg = sum(durations) / len(durations) if durations else None
            eta = avg * (total - i) if avg is not None else None
            self.msg_queue.put(("status", i, total, src.name, eta))

            dst = destination(src, root, opts["output"])
            if dst in seen:
                stats["skip"] += 1
                self.msg_queue.put(("log", t("log_conflict", name=src.name), "skip"))
            elif dst.exists() and not opts["overwrite"]:
                stats["skip"] += 1
                self.msg_queue.put(("log", t("log_exists", name=dst.name), "skip"))
            else:
                t0 = time.time()
                try:
                    convert_file(src, dst, opts["engine"])
                    durations.append(time.time() - t0)
                    stats["ok"] += 1
                    self.msg_queue.put(("log", t("log_ok", name=src.name), "ok"))
                except Exception as e:
                    stats["error"] += 1
                    failures.append((src, root))
                    self.msg_queue.put(("log", t("log_error", name=src.name, err=e), "error"))
            seen.add(dst)
            processed = i + 1

            avg = sum(durations) / len(durations) if durations else None
            eta = avg * (total - processed) if avg is not None else None
            self.msg_queue.put(("status", processed, total, src.name, eta))

        self.msg_queue.put(("end", stats, failures, cancelled, processed, total))

    # ----- back to the UI thread -------------------------------------------
    def _poll_messages(self):
        try:
            while True:
                msg = self.msg_queue.get_nowait()
                if msg[0] == "status":
                    _, done, total, name, eta = msg
                    self.bar.set(done / total)
                    text = t("progress", done=done, total=total,
                             pct=int(done / total * 100), name=name)
                    if done < total:
                        text += "   •   " + (t("remaining", time=fmt_duration(eta))
                                             if eta is not None else t("estimating"))
                    self.lbl_status.configure(text=text)
                elif msg[0] == "log":
                    self._write_log(msg[1], msg[2])
                elif msg[0] == "end":
                    self._finish(*msg[1:])
        except queue.Empty:
            pass
        self.after(100, self._poll_messages)

    def _finish(self, stats, failures, cancelled, processed, total):
        self.failures = failures
        self.running = False
        self.btn_start.configure(state="normal")
        self.btn_cancel.configure(state="disabled")
        if failures:
            self.btn_retry.configure(state="normal", text=t("retry_n", n=len(failures)))

        state = (t("state_cancelled", done=processed, total=total)
                 if cancelled else t("state_done"))
        summary = t("summary", state=state, ok=stats["ok"],
                    skipped=stats["skip"], errors=stats["error"])
        self.lbl_status.configure(text=summary)
        self._write_log(summary)
        messagebox.showinfo(t("dlg_conversion"), summary)

    # ----- settings ---------------------------------------------------------
    def _save_config(self):
        data = {
            "langue": LANG,
            "dossiers": [str(d) for d in self.folders],
            "sous_dossiers": self.var_sub.get(),
            "ecraser": self.var_overwrite.get(),
            "sortie_actif": self.var_output_on.get(),
            "sortie": self.entry_output.get().strip(),
            "moteur": self._engine_key(),
            "theme": self.theme_key,
        }
        try:
            CONFIG.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass

    def _on_close(self):
        if self.running and not messagebox.askyesno(t("dlg_quit_title"), t("dlg_quit_msg")):
            return
        self.stop_event.set()
        self._save_config()
        self.destroy()


def main():
    global LANG
    parser = argparse.ArgumentParser(description="Word to PDF Converter")
    parser.add_argument("--lang", choices=["fr", "en"],
                        help="interface language, skips the startup prompt")
    args = parser.parse_args()

    cfg = load_config()
    lang = args.lang or choose_language(cfg.get("langue", "fr"))
    if lang is None:  # prompt closed
        return
    LANG = lang
    Application(cfg).mainloop()


if __name__ == "__main__":
    main()
