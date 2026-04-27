"""Windows Terminal Workflow Builder — small Tkinter GUI.

Define named workflows. Each workflow is a list of tabs.
Each tab: title, working directory, command, profile, keep-shell-open flag.

Launch a workflow with one click (spawns `wt` with the right argv),
copy the `wt` command to clipboard, or export a `.ps1` / `.bat` shortcut.
"""

import copy
import json
import subprocess
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

APP_DIR = Path(__file__).resolve().parent
DATA_FILE = APP_DIR / "workflows.json"

PROFILES = [
    "",
    "Windows PowerShell",
    "PowerShell",
    "Command Prompt",
    "Ubuntu",
    "Git Bash",
]


def default_data():
    return {"workflows": {}, "last": None}


def load_data():
    if DATA_FILE.exists():
        try:
            return json.loads(DATA_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return default_data()


def save_data(data):
    DATA_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")


def build_wt_args(tabs):
    """Build argv list for `wt` (no leading 'wt')."""
    parts = []
    for i, t in enumerate(tabs):
        if i > 0:
            parts.append(";")
        parts.append("new-tab")
        if t.get("title"):
            parts.extend(["--title", t["title"]])
        if t.get("profile"):
            parts.extend(["-p", t["profile"]])
        if t.get("dir"):
            parts.extend(["-d", t["dir"]])
        cmd = (t.get("command") or "").strip()
        if cmd:
            shell = (t.get("profile") or "").lower()
            keep = t.get("keep_open", True)
            if "command prompt" in shell or shell == "cmd":
                parts.extend(["cmd", "/k" if keep else "/c", cmd])
            else:
                if keep:
                    parts.extend(["powershell", "-NoExit", "-Command", cmd])
                else:
                    parts.extend(["powershell", "-Command", cmd])
    return parts


def _quote_ps(arg: str) -> str:
    if arg == ";":
        return "`;"
    if any(c in arg for c in ' "\t'):
        return '"' + arg.replace('"', '`"') + '"'
    return arg


def _quote_cmd(arg: str) -> str:
    if arg == ";":
        return "\\;"
    if any(c in arg for c in ' \t'):
        return '"' + arg.replace('"', '""') + '"'
    return arg


def build_wt_cmdline_ps(tabs):
    return "wt " + " ".join(_quote_ps(a) for a in build_wt_args(tabs))


def build_wt_cmdline_cmd(tabs):
    return "wt " + " ".join(_quote_cmd(a) for a in build_wt_args(tabs))


def build_ps1(tabs, name):
    return f"# Windows Terminal workflow: {name}\n{build_wt_cmdline_ps(tabs)}\n"


def build_bat(tabs, name):
    return f"@echo off\nREM Windows Terminal workflow: {name}\n{build_wt_cmdline_cmd(tabs)}\n"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("WT Workflow Builder")
        self.geometry("1000x640")
        self.minsize(820, 520)

        self.data = load_data()
        self.current_wf = None
        self.tabs = []
        self.selected_idx = None
        self._suppress = False

        self._build_ui()

        names = sorted(self.data["workflows"].keys())
        self.workflow_combo["values"] = names
        if names:
            target = self.data.get("last") if self.data.get("last") in self.data["workflows"] else names[0]
            self.workflow_var.set(target)
            self.load_workflow(target)

    # ----- UI -----
    def _build_ui(self):
        top = ttk.Frame(self, padding=6)
        top.pack(fill="x")
        ttk.Label(top, text="Workflow:").pack(side="left")
        self.workflow_var = tk.StringVar()
        self.workflow_combo = ttk.Combobox(top, textvariable=self.workflow_var, state="readonly", width=32)
        self.workflow_combo.pack(side="left", padx=4)
        self.workflow_combo.bind("<<ComboboxSelected>>", lambda e: self.load_workflow(self.workflow_var.get()))
        ttk.Button(top, text="New", command=self.new_workflow).pack(side="left", padx=2)
        ttk.Button(top, text="Rename", command=self.rename_workflow).pack(side="left", padx=2)
        ttk.Button(top, text="Duplicate", command=self.duplicate_workflow).pack(side="left", padx=2)
        ttk.Button(top, text="Delete", command=self.delete_workflow).pack(side="left", padx=2)

        body = ttk.Panedwindow(self, orient="horizontal")
        body.pack(fill="both", expand=True, padx=6, pady=4)

        # left: tab list
        left = ttk.Frame(body)
        body.add(left, weight=2)
        cols = ("idx", "title", "dir", "command", "profile")
        self.tree = ttk.Treeview(left, columns=cols, show="headings", height=15)
        for col, label, w, anchor in (
            ("idx", "#", 36, "center"),
            ("title", "Title", 140, "w"),
            ("dir", "Directory", 200, "w"),
            ("command", "Command", 220, "w"),
            ("profile", "Profile", 120, "w"),
        ):
            self.tree.heading(col, text=label)
            self.tree.column(col, width=w, anchor=anchor)
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", self.on_tab_select)

        ltools = ttk.Frame(left)
        ltools.pack(fill="x", pady=4)
        ttk.Button(ltools, text="+ Add Tab", command=self.add_tab).pack(side="left")
        ttk.Button(ltools, text="↑ Up", command=lambda: self.move_tab(-1)).pack(side="left", padx=2)
        ttk.Button(ltools, text="↓ Down", command=lambda: self.move_tab(1)).pack(side="left", padx=2)
        ttk.Button(ltools, text="Delete Tab", command=self.delete_tab).pack(side="left", padx=2)

        # right: editor
        right = ttk.Frame(body, padding=8)
        body.add(right, weight=3)
        ttk.Label(right, text="Tab Settings", font=("Segoe UI", 10, "bold")).grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 6)
        )

        ttk.Label(right, text="Title:").grid(row=1, column=0, sticky="e", pady=4)
        self.title_var = tk.StringVar()
        self.title_var.trace_add("write", lambda *_: self._field_changed("title", self.title_var.get()))
        ttk.Entry(right, textvariable=self.title_var).grid(row=1, column=1, columnspan=2, sticky="we", pady=4)

        ttk.Label(right, text="Directory:").grid(row=2, column=0, sticky="e", pady=4)
        self.dir_var = tk.StringVar()
        self.dir_var.trace_add("write", lambda *_: self._field_changed("dir", self.dir_var.get()))
        ttk.Entry(right, textvariable=self.dir_var).grid(row=2, column=1, sticky="we", pady=4)
        ttk.Button(right, text="Browse…", command=self.browse_dir).grid(row=2, column=2, padx=4)

        ttk.Label(right, text="Profile:").grid(row=3, column=0, sticky="e", pady=4)
        self.profile_var = tk.StringVar()
        self.profile_var.trace_add("write", lambda *_: self._field_changed("profile", self.profile_var.get()))
        ttk.Combobox(right, textvariable=self.profile_var, values=PROFILES).grid(
            row=3, column=1, columnspan=2, sticky="we", pady=4
        )

        ttk.Label(right, text="Command:").grid(row=4, column=0, sticky="ne", pady=4)
        self.cmd_text = tk.Text(right, height=8, wrap="word")
        self.cmd_text.grid(row=4, column=1, columnspan=2, sticky="we", pady=4)
        self.cmd_text.bind("<<Modified>>", self._cmd_modified)

        self.keep_open_var = tk.BooleanVar(value=True)
        self.keep_open_var.trace_add("write", lambda *_: self._field_changed("keep_open", self.keep_open_var.get()))
        ttk.Checkbutton(
            right,
            text="Keep shell open after command (PowerShell -NoExit / cmd /k)",
            variable=self.keep_open_var,
        ).grid(row=5, column=1, columnspan=2, sticky="w", pady=4)

        right.columnconfigure(1, weight=1)

        # bottom: actions
        bottom = ttk.Frame(self, padding=6)
        bottom.pack(fill="x")
        ttk.Button(bottom, text="▶ Launch", command=self.launch).pack(side="left", padx=2)
        ttk.Button(bottom, text="Copy wt command", command=self.copy_cmd).pack(side="left", padx=2)
        ttk.Button(bottom, text="Export .ps1", command=lambda: self.export("ps1")).pack(side="left", padx=2)
        ttk.Button(bottom, text="Export .bat", command=lambda: self.export("bat")).pack(side="left", padx=2)
        self.status = ttk.Label(bottom, text="")
        self.status.pack(side="right")

        prev = ttk.LabelFrame(self, text="Preview (PowerShell-style)", padding=4)
        prev.pack(fill="x", padx=6, pady=(0, 6))
        self.preview = tk.Text(prev, height=4, wrap="word")
        self.preview.pack(fill="x")
        self.preview.configure(state="disabled")

    # ----- workflow CRUD -----
    def new_workflow(self):
        name = simpledialog.askstring("New workflow", "Name:", parent=self)
        if not name:
            return
        if name in self.data["workflows"]:
            messagebox.showerror("Exists", "Workflow already exists")
            return
        self.data["workflows"][name] = []
        self._save()
        self._refresh_combo(select=name)

    def rename_workflow(self):
        if not self.current_wf:
            return
        name = simpledialog.askstring("Rename", "New name:", initialvalue=self.current_wf, parent=self)
        if not name or name == self.current_wf:
            return
        if name in self.data["workflows"]:
            messagebox.showerror("Exists", "Workflow already exists")
            return
        self.data["workflows"][name] = self.data["workflows"].pop(self.current_wf)
        self.current_wf = name
        self._save()
        self._refresh_combo(select=name)

    def duplicate_workflow(self):
        if not self.current_wf:
            return
        name = simpledialog.askstring("Duplicate", "New name:", initialvalue=f"{self.current_wf} copy", parent=self)
        if not name:
            return
        if name in self.data["workflows"]:
            messagebox.showerror("Exists", "Workflow already exists")
            return
        self.data["workflows"][name] = copy.deepcopy(self.data["workflows"][self.current_wf])
        self._save()
        self._refresh_combo(select=name)

    def delete_workflow(self):
        if not self.current_wf:
            return
        if not messagebox.askyesno("Delete", f"Delete '{self.current_wf}'?"):
            return
        del self.data["workflows"][self.current_wf]
        self.current_wf = None
        self.tabs = []
        self.selected_idx = None
        self._save()
        names = sorted(self.data["workflows"].keys())
        self.workflow_combo["values"] = names
        if names:
            self.workflow_var.set(names[0])
            self.load_workflow(names[0])
        else:
            self.workflow_var.set("")
            self._render_tree()
            self._clear_form()
            self._render_preview()

    def _refresh_combo(self, select=None):
        names = sorted(self.data["workflows"].keys())
        self.workflow_combo["values"] = names
        if select:
            self.workflow_var.set(select)
            self.load_workflow(select)

    def load_workflow(self, name):
        if not name:
            return
        self.current_wf = name
        self.tabs = self.data["workflows"].get(name, [])
        self.selected_idx = None
        self.data["last"] = name
        self._save()
        self._render_tree()
        self._clear_form()
        self._render_preview()

    # ----- tab CRUD -----
    def add_tab(self):
        if not self.current_wf:
            messagebox.showinfo("No workflow", "Create a workflow first")
            return
        self.tabs.append({"title": f"Tab {len(self.tabs) + 1}", "dir": "", "command": "", "profile": "", "keep_open": True})
        self._persist_tabs()
        self._render_tree()
        new_idx = len(self.tabs) - 1
        self.tree.selection_set(str(new_idx))
        self.tree.focus(str(new_idx))

    def delete_tab(self):
        if self.selected_idx is None:
            return
        del self.tabs[self.selected_idx]
        self.selected_idx = None
        self._persist_tabs()
        self._render_tree()
        self._clear_form()

    def move_tab(self, delta):
        i = self.selected_idx
        if i is None:
            return
        j = i + delta
        if j < 0 or j >= len(self.tabs):
            return
        self.tabs[i], self.tabs[j] = self.tabs[j], self.tabs[i]
        self.selected_idx = j
        self._persist_tabs()
        self._render_tree()
        self.tree.selection_set(str(j))
        self.tree.focus(str(j))

    def _render_tree(self):
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        for i, t in enumerate(self.tabs):
            self.tree.insert(
                "", "end", iid=str(i),
                values=(i + 1, t.get("title", ""), t.get("dir", ""), t.get("command", ""), t.get("profile", "")),
            )
        self._render_preview()

    def _update_tree_row(self, i):
        t = self.tabs[i]
        self.tree.item(
            str(i),
            values=(i + 1, t.get("title", ""), t.get("dir", ""), t.get("command", ""), t.get("profile", "")),
        )

    def on_tab_select(self, _):
        sel = self.tree.selection()
        if not sel:
            self.selected_idx = None
            return
        i = int(sel[0])
        self.selected_idx = i
        self._populate_form(self.tabs[i])

    # ----- form sync -----
    def _populate_form(self, t):
        self._suppress = True
        try:
            self.title_var.set(t.get("title", ""))
            self.dir_var.set(t.get("dir", ""))
            self.profile_var.set(t.get("profile", ""))
            self.cmd_text.delete("1.0", "end")
            self.cmd_text.insert("1.0", t.get("command", ""))
            self.cmd_text.edit_modified(False)
            self.keep_open_var.set(t.get("keep_open", True))
        finally:
            self._suppress = False

    def _clear_form(self):
        self._suppress = True
        try:
            self.title_var.set("")
            self.dir_var.set("")
            self.profile_var.set("")
            self.cmd_text.delete("1.0", "end")
            self.cmd_text.edit_modified(False)
            self.keep_open_var.set(True)
        finally:
            self._suppress = False

    def _field_changed(self, field, value):
        if self._suppress or self.selected_idx is None:
            return
        self.tabs[self.selected_idx][field] = value
        self._persist_tabs()
        self._update_tree_row(self.selected_idx)
        self._render_preview()

    def _cmd_modified(self, _):
        if not self.cmd_text.edit_modified():
            return
        try:
            if self._suppress or self.selected_idx is None:
                return
            value = self.cmd_text.get("1.0", "end-1c")
            self.tabs[self.selected_idx]["command"] = value
            self._persist_tabs()
            self._update_tree_row(self.selected_idx)
            self._render_preview()
        finally:
            self.cmd_text.edit_modified(False)

    def browse_dir(self):
        start = self.dir_var.get() or str(Path.home())
        path = filedialog.askdirectory(initialdir=start)
        if path:
            self.dir_var.set(path.replace("/", "\\"))

    # ----- persistence -----
    def _persist_tabs(self):
        if self.current_wf is not None:
            self.data["workflows"][self.current_wf] = self.tabs
            self._save()

    def _save(self):
        save_data(self.data)

    # ----- output -----
    def _render_preview(self):
        cmd = build_wt_cmdline_ps(self.tabs) if self.tabs else ""
        self.preview.configure(state="normal")
        self.preview.delete("1.0", "end")
        self.preview.insert("1.0", cmd)
        self.preview.configure(state="disabled")

    def launch(self):
        if not self.tabs:
            messagebox.showinfo("Empty", "No tabs in this workflow")
            return
        try:
            subprocess.Popen(["wt"] + build_wt_args(self.tabs), shell=False)
            self.status.config(text="Launched")
        except FileNotFoundError:
            messagebox.showerror("Not found", "`wt` not on PATH. Install Windows Terminal from the Microsoft Store.")
        except Exception as e:
            messagebox.showerror("Launch failed", str(e))

    def copy_cmd(self):
        cmd = build_wt_cmdline_ps(self.tabs)
        self.clipboard_clear()
        self.clipboard_append(cmd)
        self.status.config(text="Copied")

    def export(self, kind):
        if not self.current_wf or not self.tabs:
            messagebox.showinfo("Nothing to export", "Add tabs first")
            return
        ext = "ps1" if kind == "ps1" else "bat"
        path = filedialog.asksaveasfilename(
            defaultextension=f".{ext}",
            initialfile=f"{self.current_wf}.{ext}",
            filetypes=[(f"{ext} file", f"*.{ext}")],
        )
        if not path:
            return
        content = build_ps1(self.tabs, self.current_wf) if kind == "ps1" else build_bat(self.tabs, self.current_wf)
        Path(path).write_text(content, encoding="utf-8")
        self.status.config(text=f"Saved {Path(path).name}")


if __name__ == "__main__":
    App().mainloop()
