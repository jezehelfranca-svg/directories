import os
import sys
import json
import time
import threading
import subprocess
import webbrowser
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

import tkinter as tk
from tkinter import ttk, messagebox


# ============================================================
#  DEFAULT CONFIG (your current dictionaries)
#  NOTE: These are used if launcher_config.json is not present.
# ============================================================

DEFAULT_CONFIGURED_FOLDER_PATHS = {
    "Power Layout": r"C:\Users\HEC\OneDrive - 현대엔지니어링(주)\Desktop\Project\FOR CHECKING\Power Layout",
    "Cable Routing": r"C:\Users\HEC\OneDrive - 현대엔지니어링(주)\Desktop\Project\FOR CHECKING\Cable Routing",
    "Cable Schedule": r"C:\Users\HEC\OneDrive - 현대엔지니어링(주)\Desktop\Project\0003 Cable Sizing\Cable Schedule from HTEC",
    "Mechanical Items": r"C:\Users\HEC\OneDrive - 현대엔지니어링(주)\Desktop\Project\FOR CHECKING\MECHANICAL PKG",
    "Lighting System": r"C:\Users\HEC\OneDrive - 현대엔지니어링(주)\Desktop\Project\FOR CHECKING\Lighting Drawings",
    "Downloads": r"C:\Users\HEC\Downloads",
    "Received Files": r"C:\Users\HEC\OneDrive - 현대엔지니어링(주)\Documents\Hi-TALK Received",
    "TEMP FILES": r"D:\TEMP",
    "Cable Gland Design": r"C:\Users\HEC\OneDrive - 현대엔지니어링(주)\Desktop\Project\0002 MR\Cable Gland\After KOM\Cable Gland Design",
    "Cable Sizing": r"C:\Users\HEC\OneDrive - 현대엔지니어링(주)\Desktop\Project\0003 Cable Sizing\000 STA1 Project",
    "Cable Gland Deliverable": r"C:\Users\HEC\OneDrive - 현대엔지니어링(주)\Desktop\Project\0002 MR\Cable Gland\After KOM\Deliverables",
    "Cable Data": r"C:\Users\HEC\OneDrive - 현대엔지니어링(주)\Desktop\Project\0003 Cable Sizing\Vendor Data",
    "Instrument PKG": r"C:\Users\HEC\OneDrive - 현대엔지니어링(주)\Desktop\Project\FOR CHECKING\Instrumentation PkGS",
    "TID Power": r"C:\Users\HEC\OneDrive - 현대엔지니어링(주)\Desktop\Project\FOR CHECKING\TID POWER",
}

DEFAULT_CONFIGURED_BAT_PATHS = {
    "HTML to MD v4": r"D:\Batch files\HTML to MD v4.bat",
    "HTML to MD v5": r"D:\Batch files\HTML to MD v5.bat",
    "recent_files": r"D:\Batch files\recent_files.bat",
    "EML_2_MD": r"D:\Batch files\EML_2_MD.bat",
    "email_organizer": r"D:\Batch files\email_organizer.bat",
    "cableschedMDbyArea": r"D:\Batch files\cableschedMDbyArea.bat",
    "Excel_file_merger2": r"D:\Batch files\Excel_file_merger2.bat",
}

DEFAULT_CONFIGURED_APP_PATHS = {
    "Excel": r"C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE",
    "OneNote": r"C:\Program Files\Microsoft Office\root\Office16\ONENOTE.EXE",
    "MARKUPTOOL": r"D:\000_MINI_APPS\UTILITIES\markup_tool_2.exe",
    "EXCELMERGE": r"D:\000_MINI_APPS\UTILITIES\excel_csv_merger_1.exe",
    "MINICALC": r"D:\000_MINI_APPS\UTILITIES\minicalculator.exe",
    "MOTOR_STATUS": r"D:\000_MINI_APPS\motor_status_rev5.exe",
    "GAD_RVW_CHECKLIST": r"D:\000_MINI_APPS\motor_checklist_app_v4.exe",
    "CABLE_DATA_VWR": r"D:\000_MINI_APPS\cable_viewer5.exe",
}

DEFAULT_CONFIGURED_WEB_APPS = {
    "Bard": "https://bard.google.com/chat",
    "Gemini": "https://gemini.google.com/u/2/app",
    "OpenAI": "https://chat.openai.com/",
}


# ============================================================
#  Config file location (portable & PyInstaller friendly)
# ============================================================

def get_app_dir() -> str:
    # If packaged by PyInstaller, sys.executable is the .exe location.
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

CONFIG_PATH = os.path.join(get_app_dir(), "launcher_config.json")


# ============================================================
#  Data model
# ============================================================

@dataclass
class EntryStatus:
    name: str
    value: str  # path or url
    exists: bool
    kind_ok: bool  # correct type (dir/file/ext/url)


# ============================================================
#  Core functions (open/run/launch)
# ============================================================

def is_windows() -> bool:
    return sys.platform.startswith("win")

def open_folder(path: str) -> None:
    if not os.path.isdir(path):
        raise FileNotFoundError(f"Not a directory: {path}")
    if is_windows():
        os.startfile(os.path.normpath(path))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])

def launch_app(path: str) -> None:
    if not os.path.isfile(path):
        raise FileNotFoundError(f"Not a file: {path}")
    if is_windows():
        subprocess.Popen(["cmd.exe", "/c", "start", "", path], shell=False)
    else:
        # Best-effort on non-Windows:
        subprocess.Popen([path], shell=False)

def run_bat(path: str) -> None:
    if not is_windows():
        raise OSError("BAT execution is supported only on Windows.")
    if not os.path.isfile(path):
        raise FileNotFoundError(f"Not a file: {path}")
    ext = os.path.splitext(path)[1].lower()
    if ext not in (".bat", ".cmd"):
        raise ValueError(f"Unsupported script type: {ext}")
    cwd = os.path.dirname(path) or None
    subprocess.Popen(["cmd.exe", "/c", "start", "", path], cwd=cwd, shell=False)

def open_url(url: str) -> None:
    webbrowser.open_new_tab(url)


# ============================================================
#  Config load/save
# ============================================================

def default_config() -> dict:
    return {
        "directories": DEFAULT_CONFIGURED_FOLDER_PATHS,
        "bats": DEFAULT_CONFIGURED_BAT_PATHS,
        "apps": DEFAULT_CONFIGURED_APP_PATHS,
        "webapps": DEFAULT_CONFIGURED_WEB_APPS,
    }

def load_config() -> dict:
    if not os.path.exists(CONFIG_PATH):
        cfg = default_config()
        save_config(cfg)
        return cfg
    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)

    # Ensure keys exist:
    for k, v in default_config().items():
        data.setdefault(k, v)
    return data

def save_config(cfg: dict) -> None:
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)


# ============================================================
#  UI App
# ============================================================

class LauncherDashboard(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Launcher Dashboard (Pure Python UI)")
        self.geometry("1150x720")
        self.minsize(980, 650)

        self.cfg = load_config()

        self._build_style()
        self._build_layout()

        self.refresh_all()

    # ---------------- UI Construction ----------------

    def _build_style(self):
        self.style = ttk.Style(self)
        try:
            self.style.theme_use("clam")
        except Exception:
            pass

    def _build_layout(self):
        # Top bar
        top = ttk.Frame(self)
        top.pack(side=tk.TOP, fill=tk.X, padx=10, pady=8)

        ttk.Label(top, text="Search:").pack(side=tk.LEFT)
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(top, textvariable=self.search_var, width=45)
        self.search_entry.pack(side=tk.LEFT, padx=(6, 10))
        self.search_entry.bind("<KeyRelease>", lambda e: self.apply_filter())

        ttk.Button(top, text="Refresh", command=self.refresh_all).pack(side=tk.LEFT, padx=5)
        ttk.Button(top, text="Open Config Folder", command=self.open_config_folder).pack(side=tk.LEFT, padx=5)
        ttk.Button(top, text="Edit Config (JSON)", command=self.open_config_json).pack(side=tk.LEFT, padx=5)

        ttk.Label(top, text=f"Config: {CONFIG_PATH}", foreground="#666").pack(side=tk.RIGHT)

        # Notebook tabs
        self.nb = ttk.Notebook(self)
        self.nb.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=(0, 8))

        self.tabs = {}
        self.trees = {}

        self._add_tab("Folders", columns=("Name", "Path", "Exists", "Type"))
        self._add_tab("BAT Scripts", columns=("Name", "Path", "Exists", "Type"))
        self._add_tab("Apps", columns=("Name", "Path", "Exists", "Type"))
        self._add_tab("Web Apps", columns=("Name", "URL", "Valid", "Type"))

        # Bottom: action row + log
        bottom = ttk.Frame(self)
        bottom.pack(side=tk.BOTTOM, fill=tk.BOTH, expand=False, padx=10, pady=(0, 10))

        actions = ttk.Frame(bottom)
        actions.pack(side=tk.TOP, fill=tk.X)

        self.primary_btn = ttk.Button(actions, text="Run / Open (Double-click also works)", command=self.run_selected)
        self.primary_btn.pack(side=tk.LEFT)

        ttk.Button(actions, text="Copy Path/URL", command=self.copy_selected_value).pack(side=tk.LEFT, padx=8)
        ttk.Button(actions, text="Open Location", command=self.open_selected_location).pack(side=tk.LEFT, padx=8)

        ttk.Separator(bottom).pack(side=tk.TOP, fill=tk.X, pady=8)

        ttk.Label(bottom, text="Log:").pack(side=tk.TOP, anchor="w")
        self.log_text = tk.Text(bottom, height=8, wrap="word")
        self.log_text.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        self.log_text.configure(state="disabled")

    def _add_tab(self, title: str, columns: Tuple[str, ...]):
        frame = ttk.Frame(self.nb)
        self.nb.add(frame, text=title)
        self.tabs[title] = frame

        tree = ttk.Treeview(frame, columns=columns, show="headings", selectmode="browse")
        self.trees[title] = tree

        # Headings
        for c in columns:
            tree.heading(c, text=c)
            # Wider path/url column
            if c.lower() in ("path", "url"):
                tree.column(c, width=720, stretch=True)
            elif c.lower() in ("name",):
                tree.column(c, width=180, stretch=False)
            else:
                tree.column(c, width=90, stretch=False)

        # Scrollbars
        vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)

        # Bind double click
        tree.bind("<Double-1>", lambda e, t=title: self.run_selected(tab_title=t))
        tree.bind("<Button-3>", lambda e, t=title: self._context_menu(e, t))

    # ---------------- Utility ----------------

    def log(self, msg: str):
        ts = time.strftime("%H:%M:%S")
        line = f"[{ts}] {msg}\n"
        self.log_text.configure(state="normal")
        self.log_text.insert("end", line)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def current_tab_title(self) -> str:
        idx = self.nb.index(self.nb.select())
        return self.nb.tab(idx, "text")

    def selected_item(self, tab_title: Optional[str] = None) -> Optional[Tuple[str, str]]:
        tab = tab_title or self.current_tab_title()
        tree = self.trees[tab]
        sel = tree.selection()
        if not sel:
            return None
        iid = sel[0]
        vals = tree.item(iid, "values")
        # Values are: Name, Path/URL, Exists/Valid, Type
        if len(vals) < 2:
            return None
        return str(vals[0]), str(vals[1])

    # ---------------- Status building ----------------

    def statusize_dirs(self, dct: Dict[str, str]) -> List[EntryStatus]:
        out = []
        for name, path in dct.items():
            exists = os.path.exists(path)
            ok = os.path.isdir(path) if exists else False
            out.append(EntryStatus(name, path, exists, ok))
        return out

    def statusize_files(self, dct: Dict[str, str], must_ext: Optional[Tuple[str, ...]] = None) -> List[EntryStatus]:
        out = []
        for name, path in dct.items():
            exists = os.path.exists(path)
            is_file = os.path.isfile(path) if exists else False
            ok = is_file
            if must_ext and ok:
                ok = os.path.splitext(path)[1].lower() in must_ext
            out.append(EntryStatus(name, path, exists, ok))
        return out

    def statusize_urls(self, dct: Dict[str, str]) -> List[EntryStatus]:
        out = []
        for name, url in dct.items():
            # Basic validation (no network): startswith http(s)
            ok = url.lower().startswith(("http://", "https://"))
            out.append(EntryStatus(name, url, ok, ok))
        return out

    # ---------------- Refresh & Filter ----------------

    def refresh_all(self):
        self.cfg = load_config()
        self._fill_tab("Folders", self.statusize_dirs(self.cfg.get("directories", {})), value_label="Path")
        self._fill_tab("BAT Scripts", self.statusize_files(self.cfg.get("bats", {}), must_ext=(".bat", ".cmd")), value_label="Path")
        self._fill_tab("Apps", self.statusize_files(self.cfg.get("apps", {})), value_label="Path")
        self._fill_tab("Web Apps", self.statusize_urls(self.cfg.get("webapps", {})), value_label="URL")
        self.apply_filter()
        self.log("Refreshed all items.")

    def _fill_tab(self, tab_title: str, items: List[EntryStatus], value_label: str = "Path"):
        tree = self.trees[tab_title]
        tree.delete(*tree.get_children())
        for it in items:
            exists_text = "YES" if it.exists else "NO"
            type_text = "OK" if it.kind_ok else "BAD"
            # Web apps: show "Valid" instead of "Exists" conceptually, but columns are generic
            tree.insert("", "end", values=(it.name, it.value, exists_text, type_text))

    def apply_filter(self):
        q = self.search_var.get().strip().lower()
        for tab, tree in self.trees.items():
            for iid in tree.get_children():
                vals = tree.item(iid, "values")
                hay = " ".join(str(v).lower() for v in vals)
                show = (q in hay) if q else True
                if show:
                    tree.reattach(iid, "", "end")
                else:
                    tree.detach(iid)

    # ---------------- Actions ----------------

    def run_selected(self, tab_title: Optional[str] = None):
        tab = tab_title or self.current_tab_title()
        sel = self.selected_item(tab)
        if not sel:
            messagebox.showinfo("No selection", "Please select an item first.")
            return
        name, value = sel

        # Run in a thread so UI never freezes
        def worker():
            try:
                self.log(f"{tab}: {name} -> {value}")
                if tab == "Folders":
                    self._guard_dir(value)
                    open_folder(value)
                    self.log(f"Opened folder: {name}")
                elif tab == "BAT Scripts":
                    self._guard_file(value, must_ext=(".bat", ".cmd"))
                    run_bat(value)
                    self.log(f"Executed BAT: {name}")
                elif tab == "Apps":
                    self._guard_file(value)
                    launch_app(value)
                    self.log(f"Launched app: {name}")
                elif tab == "Web Apps":
                    self._guard_url(value)
                    open_url(value)
                    self.log(f"Opened URL: {name}")
                else:
                    self.log(f"Unknown tab action: {tab}")
            except Exception as e:
                self.log(f"ERROR: {e}")
                self._ui_error(str(e))

        threading.Thread(target=worker, daemon=True).start()

    def copy_selected_value(self):
        sel = self.selected_item()
        if not sel:
            messagebox.showinfo("No selection", "Please select an item first.")
            return
        _, value = sel
        self.clipboard_clear()
        self.clipboard_append(value)
        self.log("Copied to clipboard.")

    def open_selected_location(self):
        tab = self.current_tab_title()
        sel = self.selected_item(tab)
        if not sel:
            messagebox.showinfo("No selection", "Please select an item first.")
            return
        name, value = sel

        try:
            if tab in ("BAT Scripts", "Apps"):
                p = os.path.dirname(value)
                self._guard_dir(p)
                open_folder(p)
                self.log(f"Opened location for: {name}")
            elif tab == "Folders":
                self._guard_dir(value)
                open_folder(value)
            elif tab == "Web Apps":
                # no location; just open url
                self._guard_url(value)
                open_url(value)
            else:
                raise ValueError("Unsupported action for current tab.")
        except Exception as e:
            self.log(f"ERROR: {e}")
            self._ui_error(str(e))

    # ---------------- Guards ----------------

    def _guard_dir(self, path: str):
        if not os.path.exists(path):
            raise FileNotFoundError(f"Path not found:\n{path}")
        if not os.path.isdir(path):
            raise NotADirectoryError(f"Not a directory:\n{path}")

    def _guard_file(self, path: str, must_ext: Optional[Tuple[str, ...]] = None):
        if not os.path.exists(path):
            raise FileNotFoundError(f"File not found:\n{path}")
        if not os.path.isfile(path):
            raise FileNotFoundError(f"Not a file:\n{path}")
        if must_ext:
            if os.path.splitext(path)[1].lower() not in must_ext:
                raise ValueError(f"Wrong file type. Allowed: {must_ext}\nGot: {path}")

    def _guard_url(self, url: str):
        if not url.lower().startswith(("http://", "https://")):
            raise ValueError(f"Invalid URL:\n{url}")

    def _ui_error(self, msg: str):
        # Must be called from main thread
        self.after(0, lambda: messagebox.showerror("Error", msg))

    # ---------------- Context menu ----------------

    def _context_menu(self, event, tab_title: str):
        tree = self.trees[tab_title]
        row = tree.identify_row(event.y)
        if row:
            tree.selection_set(row)

        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Run / Open", command=lambda: self.run_selected(tab_title))
        menu.add_command(label="Copy Path/URL", command=self.copy_selected_value)
        menu.add_command(label="Open Location", command=self.open_selected_location)
        menu.add_separator()
        menu.add_command(label="Refresh", command=self.refresh_all)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    # ---------------- Helpers for config access ----------------

    def open_config_folder(self):
        try:
            open_folder(get_app_dir())
        except Exception as e:
            self._ui_error(str(e))

    def open_config_json(self):
        # Open config file using default editor
        try:
            if not os.path.exists(CONFIG_PATH):
                save_config(default_config())
            if is_windows():
                os.startfile(CONFIG_PATH)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", CONFIG_PATH])
            else:
                subprocess.Popen(["xdg-open", CONFIG_PATH])
        except Exception as e:
            self._ui_error(str(e))


def main():
    app = LauncherDashboard()
    app.mainloop()


if __name__ == "__main__":
    main()