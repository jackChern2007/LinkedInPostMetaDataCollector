"""Desktop GUI for compiling LinkedIn post-analytics exports.

Run with:  python -m linkedin_compiler.app   (or python run.py)

Workflow:
  1. Click "Add Excel Files..." and pick one or more per-post exports.
  2. Tick the criteria you want in the combined sheet (use the search box and
     Select All / None to move fast).
  3. Click "Export Combined Excel..." and choose where to save.
"""

from __future__ import annotations

import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from . import core


# Field-group headers shown in the criteria list, in display order.
GROUP_POST_INFO = "Post info"
GROUP_METRICS = "Performance metrics"
GROUP_HIGHLIGHTS = "Reaction & comment highlights"
GROUP_DEMOGRAPHICS = "Audience demographics"

# Keys we treat as plain post metadata rather than countable metrics.
_POST_INFO_KEYS = {"Post URL", core.CONTENT_KEY, "Post Date", "Post Publish Time"}


def _group_for(key, kind):
    """Bucket a field key into one of the display groups."""
    if key in _POST_INFO_KEYS:
        return GROUP_POST_INFO
    if " - " in key:  # "Reactions - Top job title"
        return GROUP_HIGHLIGHTS
    if " #" in key:   # "Seniority #1", "Company size #2 (%)"
        return GROUP_DEMOGRAPHICS
    return GROUP_METRICS


_GROUP_ORDER = [GROUP_POST_INFO, GROUP_METRICS, GROUP_HIGHLIGHTS, GROUP_DEMOGRAPHICS]


class CompilerApp(ttk.Frame):
    def __init__(self, master):
        super().__init__(master, padding=10)
        self.master = master
        self.grid(sticky="nsew")
        master.rowconfigure(0, weight=1)
        master.columnconfigure(0, weight=1)

        self.paths = []                 # list[str] of added files
        self.posts = []                 # list[core.Post]
        self.field_kinds = {}           # OrderedDict[key] -> kind
        self.check_vars = {}            # key -> tk.BooleanVar
        self._check_widgets = []        # (key, group, widget) for filtering
        self.content_by_path = {}       # path -> pasted post body
        self._current_content_path = None  # file the content box is editing
        self._loading_content = False   # guard against save-on-programmatic-edit

        self._build_widgets()
        self._refresh_fields()

    # ------------------------------------------------------------------ UI
    def _build_widgets(self):
        self.columnconfigure(0, weight=1)
        self.columnconfigure(1, weight=2)
        self.rowconfigure(1, weight=1)

        title = ttk.Label(
            self, text="LinkedIn Post Data Compiler",
            font=("Segoe UI", 14, "bold"),
        )
        title.grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))

        # --- Left: file list -------------------------------------------------
        left = ttk.LabelFrame(self, text="1. Post files", padding=8)
        left.grid(row=1, column=0, sticky="nsew", padx=(0, 8))
        left.rowconfigure(1, weight=1)
        left.columnconfigure(0, weight=1)

        btns = ttk.Frame(left)
        btns.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        ttk.Button(btns, text="Add Excel Files...", command=self.add_files).pack(
            side="left")
        ttk.Button(btns, text="Remove", command=self.remove_selected).pack(
            side="left", padx=4)
        ttk.Button(btns, text="Clear", command=self.clear_files).pack(side="left")

        list_wrap = ttk.Frame(left)
        list_wrap.grid(row=1, column=0, sticky="nsew")
        list_wrap.rowconfigure(0, weight=1)
        list_wrap.columnconfigure(0, weight=1)
        self.file_list = tk.Listbox(list_wrap, selectmode="extended", width=34)
        self.file_list.grid(row=0, column=0, sticky="nsew")
        self.file_list.bind("<<ListboxSelect>>", self._on_file_select)
        fsb = ttk.Scrollbar(list_wrap, orient="vertical",
                            command=self.file_list.yview)
        fsb.grid(row=0, column=1, sticky="ns")
        self.file_list.config(yscrollcommand=fsb.set)

        self.file_count = ttk.Label(left, text="No files added.")
        self.file_count.grid(row=2, column=0, sticky="w", pady=(6, 0))

        # --- Right: criteria selection --------------------------------------
        right = ttk.LabelFrame(self, text="2. Choose criteria to include", padding=8)
        right.grid(row=1, column=1, sticky="nsew")
        right.rowconfigure(3, weight=1)
        right.columnconfigure(0, weight=1)

        topbar = ttk.Frame(right)
        topbar.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        ttk.Button(topbar, text="Select All", command=lambda: self._set_all(True)).pack(
            side="left")
        ttk.Button(topbar, text="Select None", command=lambda: self._set_all(False)).pack(
            side="left", padx=4)

        # Post-content editor for the file currently selected on the left. The
        # text typed here becomes the "Post Content" column (after Post URL).
        content_box = ttk.Frame(right)
        content_box.grid(row=1, column=0, sticky="ew", pady=(0, 6))
        content_box.columnconfigure(0, weight=1)
        self.content_label = ttk.Label(
            content_box,
            text="Post content — select a file on the left, then paste the post's text:",
        )
        self.content_label.grid(row=0, column=0, sticky="w")
        text_wrap = ttk.Frame(content_box)
        text_wrap.grid(row=1, column=0, sticky="ew")
        text_wrap.columnconfigure(0, weight=1)
        self.content_text = tk.Text(text_wrap, height=5, wrap="word", state="disabled")
        self.content_text.grid(row=0, column=0, sticky="ew")
        tsb = ttk.Scrollbar(text_wrap, orient="vertical",
                            command=self.content_text.yview)
        tsb.grid(row=0, column=1, sticky="ns")
        self.content_text.config(yscrollcommand=tsb.set)
        self.content_text.bind("<<Modified>>", self._on_content_modified)

        searchbar = ttk.Frame(right)
        searchbar.grid(row=2, column=0, sticky="ew", pady=(0, 6))
        ttk.Label(searchbar, text="Filter:").pack(side="left")
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *_: self._apply_filter())
        ttk.Entry(searchbar, textvariable=self.search_var).pack(
            side="left", fill="x", expand=True, padx=4)

        # Scrollable checkbox area.
        canvas_wrap = ttk.Frame(right)
        canvas_wrap.grid(row=3, column=0, sticky="nsew")
        canvas_wrap.rowconfigure(0, weight=1)
        canvas_wrap.columnconfigure(0, weight=1)
        self.canvas = tk.Canvas(canvas_wrap, highlightthickness=0)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        csb = ttk.Scrollbar(canvas_wrap, orient="vertical",
                            command=self.canvas.yview)
        csb.grid(row=0, column=1, sticky="ns")
        self.canvas.config(yscrollcommand=csb.set)
        self.checks_frame = ttk.Frame(self.canvas)
        self._checks_window = self.canvas.create_window(
            (0, 0), window=self.checks_frame, anchor="nw")
        self.checks_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self.canvas.bind(
            "<Configure>",
            lambda e: self.canvas.itemconfig(self._checks_window, width=e.width),
        )
        # Mouse-wheel scrolling.
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)

        # --- Bottom: options + export ---------------------------------------
        bottom = ttk.Frame(self)
        bottom.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        bottom.columnconfigure(0, weight=1)

        self.include_source = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            bottom, text="Add a 'Source File' column",
            variable=self.include_source,
        ).grid(row=0, column=0, sticky="w")

        ttk.Button(
            bottom, text="Export Combined Excel...", command=self.export,
        ).grid(row=0, column=1, sticky="e")

        self.status = ttk.Label(self, text="", foreground="#0a7d28")
        self.status.grid(row=3, column=0, columnspan=2, sticky="w", pady=(6, 0))

    def _on_mousewheel(self, event):
        # Windows/Mac give event.delta in multiples of 120.
        self.canvas.yview_scroll(int(-event.delta / 120), "units")

    # -------------------------------------------------------------- actions
    def add_files(self):
        new = filedialog.askopenfilenames(
            title="Select LinkedIn post-analytics Excel files",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not new:
            return
        added = 0
        for path in new:
            if path not in self.paths:
                self.paths.append(path)
                added += 1
        if added:
            self._rescan()

    def remove_selected(self):
        for idx in reversed(self.file_list.curselection()):
            del self.paths[idx]
        self._rescan()

    def clear_files(self):
        self.paths.clear()
        self._rescan()

    def _rescan(self):
        """Re-read all files and refresh the file list + criteria checkboxes."""
        self.file_list.delete(0, "end")
        for path in self.paths:
            self.file_list.insert("end", os.path.basename(path))

        self.posts, errors = core.load_posts(self.paths)
        # Attach any post bodies the user already pasted so "Post Content" shows
        # up as a criterion (positioned right after Post URL).
        for post in self.posts:
            core.set_post_content(post, self.content_by_path.get(post.path, ""))
        self.field_kinds = core.available_fields(self.posts)

        n = len(self.posts)
        self.file_count.config(
            text=f"{n} file{'s' if n != 1 else ''} ready, "
                 f"{len(self.field_kinds)} criteria available."
        )
        if errors:
            msg = "\n".join(f"• {os.path.basename(p)}: {e}" for p, e in errors)
            messagebox.showwarning(
                "Some files could not be read",
                f"These files were skipped:\n\n{msg}",
            )
        self._refresh_fields()
        self._sync_content_editor()

    # ---------------------------------------------------- post-content editor
    def _sync_content_editor(self):
        """Point the content box at the selected file (default to the first)."""
        if not self.file_list.curselection() and self.paths:
            self.file_list.selection_set(0)
        self._on_file_select()

    def _on_file_select(self, event=None):
        sel = self.file_list.curselection()
        if not sel:
            self._current_content_path = None
            self._load_content_into_box(None)
            return
        path = self.paths[sel[0]]
        self._current_content_path = path
        self.content_label.config(
            text=f"Post content for: {os.path.basename(path)}  "
                 f"(paste the post's text)")
        self._load_content_into_box(self.content_by_path.get(path, ""))

    def _load_content_into_box(self, text):
        """Show `text` in the editor; pass None to disable it (no file selected)."""
        self._loading_content = True
        self.content_text.config(state="normal")
        self.content_text.delete("1.0", "end")
        if text is None:
            self.content_text.config(state="disabled")
            self.content_label.config(
                text="Post content — select a file on the left, then paste the "
                     "post's text:")
        else:
            self.content_text.insert("1.0", text)
        self.content_text.edit_modified(False)
        self._loading_content = False

    def _on_content_modified(self, event=None):
        # <<Modified>> fires on every change; ignore programmatic loads and the
        # echo from resetting the modified flag.
        if self._loading_content or not self.content_text.edit_modified():
            return
        self.content_text.edit_modified(False)
        path = self._current_content_path
        if path is None:
            return
        text = self.content_text.get("1.0", "end-1c")  # drop Tk's trailing newline
        self.content_by_path[path] = text
        for post in self.posts:
            if post.path == path:
                core.set_post_content(post, text)
                break

    def _refresh_fields(self):
        """Rebuild the checkbox list from the current available fields.

        Existing selections are preserved across rescans.
        """
        for child in self.checks_frame.winfo_children():
            child.destroy()
        self._check_widgets = []

        if not self.field_kinds:
            ttk.Label(
                self.checks_frame,
                text="Add post files to see the criteria you can compile.",
                foreground="#666",
            ).pack(anchor="w", padx=4, pady=4)
            return

        # Group keys for tidy display.
        grouped = {g: [] for g in _GROUP_ORDER}
        for key, kind in self.field_kinds.items():
            grouped[_group_for(key, kind)].append(key)

        for group in _GROUP_ORDER:
            keys = grouped[group]
            if not keys:
                continue
            header = ttk.Label(
                self.checks_frame, text=group, font=("Segoe UI", 10, "bold"))
            header.pack(anchor="w", pady=(8, 2), padx=2)
            for key in keys:
                var = self.check_vars.get(key)
                if var is None:
                    # Default ON for everything except the noisier deep
                    # demographic ranks (#4 and beyond), to keep first export clean.
                    default = not _is_deep_rank(key)
                    var = tk.BooleanVar(value=default)
                    self.check_vars[key] = var
                cb = ttk.Checkbutton(self.checks_frame, text=key, variable=var)
                cb.pack(anchor="w", padx=14)
                self._check_widgets.append((key, group, cb))

        self._apply_filter()

    def _apply_filter(self):
        """Show/hide checkboxes based on the filter text."""
        needle = self.search_var.get().strip().lower()
        for key, group, widget in self._check_widgets:
            visible = needle in key.lower() if needle else True
            if visible:
                widget.pack(anchor="w", padx=14)
            else:
                widget.pack_forget()

    def _set_all(self, value):
        """Select/deselect all *currently visible* fields."""
        needle = self.search_var.get().strip().lower()
        for key, _group, _widget in self._check_widgets:
            if not needle or needle in key.lower():
                self.check_vars[key].set(value)

    def export(self):
        if not self.posts:
            messagebox.showinfo("Nothing to export", "Add at least one post file first.")
            return
        selected = [k for k in self.field_kinds if self.check_vars.get(k)
                    and self.check_vars[k].get()]
        if not selected:
            messagebox.showinfo(
                "No criteria selected", "Tick at least one criterion to include.")
            return

        out = filedialog.asksaveasfilename(
            title="Save combined Excel as...",
            defaultextension=".xlsx",
            initialfile="LinkedIn_Combined.xlsx",
            filetypes=[("Excel files", "*.xlsx")],
        )
        if not out:
            return
        try:
            core.compile_files(
                self.posts, selected, out,
                include_source=self.include_source.get(),
            )
        except Exception as exc:  # noqa: BLE001 - surfaced to the user
            messagebox.showerror("Export failed", str(exc))
            return

        self.status.config(
            text=f"✓ Exported {len(self.posts)} posts × "
                 f"{len(selected)} criteria to {os.path.basename(out)}")
        if messagebox.askyesno(
            "Export complete",
            f"Saved to:\n{out}\n\nOpen the containing folder now?",
        ):
            _open_folder(os.path.dirname(out))


def _is_deep_rank(key):
    """True for demographic ranks #4+ (off by default to keep exports tidy)."""
    import re
    m = re.search(r"#(\d+)", key)
    return bool(m) and int(m.group(1)) >= 4


def _open_folder(path):
    """Open a folder in the OS file browser (best-effort, cross-platform)."""
    import subprocess
    import sys
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception:
        pass


def main():
    root = tk.Tk()
    root.title("LinkedIn Post Data Compiler")
    root.geometry("820x620")
    root.minsize(680, 480)
    CompilerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
