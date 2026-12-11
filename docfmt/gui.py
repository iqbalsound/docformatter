import json, os, subprocess, sys, tempfile, tkinter as tk, webbrowser
from pathlib import Path
from tkinter import ttk, filedialog, messagebox, simpledialog
from . import app, areas, library, fill, __version__
from .editor import open_editor, panel

ASSETS = Path(__file__).parent / "assets"
THEMES = {
    "Dark": dict(bg="#0F1020", card="#191B33", fg="#ECEDFA", muted="#9A9CC0", line="#2E3157", hover="#272A4C", edited="#C4B5FD"),
    "Light": dict(bg="#F3F4FA", card="#FFFFFF", fg="#1C1D2E", muted="#62647E", line="#DADCEB", hover="#E9E7FB", edited="#6D28D9")}
ACCENT = "#7C3AED"

def system_theme():
    try:
        if sys.platform == "win32":
            import winreg
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                 r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")
            return "Light" if winreg.QueryValueEx(key, "AppsUseLightTheme")[0] else "Dark"
        env = {k: v for k, v in os.environ.items() if k != "LD_LIBRARY_PATH"}
        for cmd in (["kreadconfig6", "--group", "General", "--key", "ColorScheme"],
                    ["gsettings", "get", "org.gnome.desktop.interface", "color-scheme"]):
            try: value = subprocess.run(cmd, capture_output=True, text=True, env=env, timeout=3).stdout
            except FileNotFoundError: continue
            if value.strip(): return "Dark" if "dark" in value.lower() else "Light"
    except Exception:
        pass
    return "Light"

class App(tk.Tk):
    def __init__(self):
        super().__init__(className="docfmt")
        self.title("DocFormatter"); self.geometry("1100x720"); self.minsize(1040, 600)
        self.icons = {p.stem: tk.PhotoImage(file=str(p)) for p in ASSETS.glob("*.png")}
        self.iconphoto(True, self.icons["app256"], self.icons["app64"], self.icons["app32"])
        self.settings = library.STORE / "settings.json"
        try: mode = json.loads(self.settings.read_text())["theme"]
        except Exception: mode = "System"
        self.mode, self.kind = tk.StringVar(value=mode), tk.StringVar(value=".docx")
        self.edits, self.info, self.panels, self.system = {}, None, [], None
        self.status = tk.StringVar(value="Ready")
        self.template, self.texts = None, []
        self.build(); self.apply_theme(); self.watch_system()

    def button(self, parent, text, icon, command, style="TButton"):
        return ttk.Button(parent, text=text, image=self.icons[icon], compound="left",
                          command=command, style=style)

    def textbox(self, parent, **kw):
        t = tk.Text(parent, wrap="word", undo=True, relief="flat", padx=10, pady=8, highlightthickness=1, **kw)
        self.texts.append(t)
        return t

    def build(self):
        head = ttk.Frame(self, padding=(16, 12)); head.pack(fill="x")
        ttk.Label(head, image=self.icons["app64"]).pack(side="left", padx=(0, 12))
        names = ttk.Frame(head); names.pack(side="left")
        ttk.Label(names, text="DocFormatter", style="Title.TLabel").pack(anchor="w")
        ttk.Label(names, text="Templates in, formatted DOCX, PPTX and PDF out", style="Muted.TLabel").pack(anchor="w")
        self.button(head, " About", "about", self.about).pack(side="right")
        pick = ttk.Combobox(head, textvariable=self.mode, values=["System", "Light", "Dark"], state="readonly", width=8)
        pick.pack(side="right", padx=8); pick.bind("<<ComboboxSelected>>", self.apply_theme)
        ttk.Label(head, image=self.icons["theme"]).pack(side="right")

        bar = ttk.Frame(self, padding=(16, 0)); bar.pack(fill="x")
        for text, icon, cmd in [("Open TXT/MD", "open", self.open_text), ("Load template", "template", self.open_template),
                                ("Fill template", "template", self.fill_window),
                                ("Edit areas", "template", lambda: open_editor(self)),
                                ("Library", "library", self.show_library), ("Save", "save", self.save_current),
                                ("Sample", "sample", lambda: self.put(self.content, app.SAMPLE)),
                                ("Clear", "clear", self.clear)]:
            self.button(bar, " " + text, icon, cmd).pack(side="left", padx=(0, 6))

        # pack the bottom rows first so they stay visible when the window is small
        ttk.Label(self, textvariable=self.status, style="Muted.TLabel", padding=(16, 4)).pack(side="bottom", fill="x")
        foot = ttk.Frame(self, padding=(16, 6)); foot.pack(side="bottom", fill="x")
        for k in (".docx", ".pptx"):
            ttk.Radiobutton(foot, text=k[1:].upper(), value=k, variable=self.kind,
                            command=self.clear).pack(side="left", padx=(0, 12))
        self.button(foot, "  Generate", "generate", self.generate, "Accent.TButton").pack(side="right")

        tabs = ttk.Notebook(self); tabs.pack(fill="both", expand=True, padx=16, pady=10)
        self.content, self.spec = self.textbox(tabs), self.textbox(tabs)
        tabs.add(self.content, text=" Content", image=self.icons["open"], compound="left")
        tabs.add(self.spec, text=" Format description", image=self.icons["template"], compound="left")

    def apply_theme(self, *_):
        mode = self.mode.get()
        if mode == "System": self.system = system_theme()
        c = THEMES[self.system if mode == "System" else mode]
        s = ttk.Style(self); s.theme_use("clam")
        self.configure(bg=c["bg"]); self.colors = c
        s.configure(".", background=c["bg"], foreground=c["fg"], fieldbackground=c["card"], bordercolor=c["line"],
                    lightcolor=c["bg"], darkcolor=c["bg"], troughcolor=c["bg"], arrowcolor=c["fg"], font=("", 10))
        s.configure("TButton", background=c["card"], lightcolor=c["card"], darkcolor=c["card"], padding=(10, 7))
        s.map("TButton", background=[("active", c["hover"])])
        s.configure("Accent.TButton", background=ACCENT, foreground="#FFFFFF", lightcolor=ACCENT,
                    darkcolor=ACCENT, padding=(22, 9), font=("", 11, "bold"))
        s.map("Accent.TButton", background=[("active", "#6D28D9")])
        s.configure("Title.TLabel", font=("", 18, "bold"))
        s.configure("Muted.TLabel", foreground=c["muted"])
        s.configure("TNotebook.Tab", padding=(14, 7), background=c["bg"])
        s.map("TNotebook.Tab", background=[("selected", c["card"])], padding=[("selected", (14, 9))],
              foreground=[("selected", c["edited"])], expand=[("selected", (0, 0, 0, 0))])
        s.map("TCombobox", fieldbackground=[("readonly", c["card"])], foreground=[("readonly", c["fg"])])
        for k in ("TRadiobutton", "TCheckbutton"): s.map(k, background=[("active", c["bg"])])
        s.configure("Treeview", background=c["card"], rowheight=26)
        s.configure("Treeview.Heading", background=c["bg"])
        s.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", "#FFFFFF")])
        for k in ("TRadiobutton", "TCheckbutton"):
            s.configure(k, indicatorbackground=c["card"], indicatorforeground=c["fg"])
            s.map(k, indicatorbackground=[("selected", ACCENT)], indicatorforeground=[("selected", "#FFFFFF")])
        s.configure("TEntry", insertcolor=c["fg"], padding=6)
        s.map("TCombobox", selectbackground=[("readonly", c["card"])], selectforeground=[("readonly", c["fg"])])
        s.map("Treeview.Heading", background=[("active", c["hover"])])
        s.configure("TScrollbar", background=c["card"])
        s.map("TScrollbar", background=[("active", c["hover"])])
        colors = dict(background=c["card"], foreground=c["fg"], selectBackground=ACCENT, selectForeground="#FFFFFF")
        for key, val in colors.items(): self.option_add(f"*TCombobox*Listbox.{key}", val)
        self.option_add("*Dialog.background", c["bg"]); self.option_add("*Dialog.msg.background", c["bg"])
        self.option_add("*Dialog.msg.foreground", c["fg"])
        widgets = [self]
        while widgets:
            w = widgets.pop(); widgets += [x for x in w.winfo_children() if isinstance(x, tk.Misc)]
            if isinstance(w, tk.Toplevel): w.configure(bg=c["bg"])
            elif isinstance(w, ttk.Combobox):
                pop = self.tk.eval(f"ttk::combobox::PopdownWindow {w}")
                self.tk.call(f"{pop}.f.l", "configure", "-background", c["card"], "-foreground", c["fg"])
            elif isinstance(w, ttk.Treeview): w.tag_configure("edited", foreground=c["edited"])
        self.texts = [t for t in self.texts if t.winfo_exists()]
        for t in self.texts:
            t.configure(bg=c["card"], fg=c["fg"], insertbackground=c["fg"], selectbackground=ACCENT,
                        selectforeground="#FFFFFF", highlightbackground=c["line"], highlightcolor=ACCENT)
        try:
            library.STORE.mkdir(exist_ok=True); self.settings.write_text(json.dumps({"theme": mode}))
        except OSError:
            pass

    def watch_system(self):
        if self.mode.get() == "System" and system_theme() != self.system: self.apply_theme()
        self.after(5000, self.watch_system)

    def finish(self, out, parent, note=""):
        self.status.set(f"Saved {out}")
        if not messagebox.askyesno("Create PDF?", f"Saved {out}\n{note}\nAlso create a PDF copy?", parent=parent):
            return
        try: pdf = app.to_pdf(out)
        except Exception as e: return messagebox.showerror("PDF", str(e), parent=parent)
        self.status.set(f"Saved {pdf}"); messagebox.showinfo("Done", f"PDF saved: {pdf}", parent=parent)

    def save_filled(self, parent):
        """Apply area edits, then the typed info, to a copy of the template."""
        template = self.template
        kind = Path(template).suffix
        out = filedialog.asksaveasfilename(parent=parent, defaultextension=kind, filetypes=[("Output", "*" + kind)])
        if not out: return
        try:
            with tempfile.TemporaryDirectory() as tmp:
                source = template
                if self.edits:
                    source = str(Path(tmp) / f"edited{kind.lower()}")
                    areas.apply(template, self.edits, source)
                done, missing = fill.fill(source, self.info or "", out)
        except Exception as e:
            return messagebox.showerror("Save", str(e), parent=parent)
        note = f"Areas edited: {len(self.edits)}\nInfo replaced: {', '.join(done) or 'none'}\n"
        if missing: note += f"Not found: {', '.join(missing)}\n"
        self.finish(out, parent, note)

    def window(self, title, size):
        win = tk.Toplevel(self); win.title(title); win.geometry(size)
        win.configure(bg=self.colors["bg"]); win.transient(self)
        return win

    def put(self, widget, text):
        widget.delete("1.0", "end"); widget.insert("1.0", text)

    def open_text(self):
        if f := filedialog.askopenfilename(filetypes=[("Text/Markdown", "*.txt *.md")]):
            try: self.put(self.content, Path(f).read_text(encoding="utf-8-sig"))
            except Exception as e: messagebox.showerror("Open", str(e))

    def use_template(self, path):
        if path != self.template: self.edits, self.info = {}, None
        self.template = path
        if path: self.kind.set(Path(path).suffix.lower())
        self.status.set(f"Template: {path}" if path else "No template")

    def clear(self): self.use_template(None)

    def open_template(self):
        if f := filedialog.askopenfilename(filetypes=[("Template", "*.docx *.pptx")]):
            try: data = app.extract(f)
            except Exception as e: return messagebox.showerror("Template", str(e))
            self.use_template(f)
            try: self.status.set(f"Template and attributes saved to library as '{library.auto_save(f, data)}'")
            except Exception as e: messagebox.showerror("Library", str(e))
            self.report_window(data, f)

    def report_window(self, data, path):
        win = self.window("Template attributes", "760x620")
        bar = ttk.Frame(win, padding=8); bar.pack(fill="x")
        def export():
            f = filedialog.asksaveasfilename(parent=win, defaultextension=".json", filetypes=[("JSON", "*.json")])
            if not f: return
            try: app.save_json(data, f)
            except OSError as e: return messagebox.showerror("Export", str(e), parent=win)
            if messagebox.askyesno("Library", "JSON exported. Also save to your library?", parent=win):
                self.save_choice(win, path, data)
        self.button(bar, " Export JSON", "export", export).pack(side="right")
        self.button(bar, " Save to library", "save", lambda: self.save_choice(win, path, data)).pack(side="right", padx=6)
        view = self.textbox(win); view.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        view.insert("1.0", app.report(data)); view.configure(state="disabled"); self.apply_theme()

    def save_choice(self, parent, path, data):
        answer = messagebox.askyesnocancel(
            "Save to library", "Save the complete template file?\n\nYes: template (keeps all styles and layouts)\n"
            "No: format profile (fonts, sizes and margins only)", parent=parent)
        if answer is None: return
        self.store(parent, library.spec_from(data), path if answer else None, data)

    def save_current(self):
        self.store(self, self.spec.get("1.0", "end").strip(), self.template, None)

    def store(self, parent, spec, template, data):
        name = simpledialog.askstring("Save to library", "Name:", parent=parent)
        if not name: return
        try:
            if library.exists(name) and not messagebox.askyesno("Replace", f"Replace '{name}'?", parent=parent): return
            library.save(name, spec, template, data)
        except Exception as e:
            return messagebox.showerror("Library", str(e), parent=parent)
        self.status.set(f"Saved '{name}' to library")

    def fill_window(self):
        if not self.template: return messagebox.showinfo("Fill template", "Load a template first.")
        try: names, heads = fill.fields(self.template)
        except Exception as e: return messagebox.showerror("Fill template", str(e))
        win = self.window("Fill template", "980x640")
        bar = ttk.Frame(win, padding=8); bar.pack(side="bottom", fill="x")
        tabs = ttk.Notebook(win); tabs.pack(fill="both", expand=True, padx=8, pady=8)
        quick, every = ttk.Frame(tabs), ttk.Frame(tabs)
        tabs.add(quick, text=" Quick fill", image=self.icons["open"], compound="left")
        tabs.add(every, text=" All areas", image=self.icons["template"], compound="left")
        ttk.Label(quick, padding=8, style="Muted.TLabel", wraplength=900,
                  text="Type values after the colons; blank lines stay as they are. To replace text under a "
                       "heading, add '# Heading' and the new text at the end. Quick fill wins over All areas.\n"
                       "Headings: " + (", ".join(heads[:12]) or "none")).pack(fill="x")
        box = self.textbox(quick); box.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        box.insert("1.0", "".join(f"{n}: \n" for n in names) if self.info is None else self.info)
        def keep(*_):
            if box.edit_modified():
                self.info = box.get("1.0", "end-1c"); box.edit_modified(False)
        box.edit_modified(False); box.bind("<<Modified>>", keep)
        def load_info():
            if f := filedialog.askopenfilename(parent=win, filetypes=[("Text/Markdown", "*.txt *.md")]):
                try: self.put(box, Path(f).read_text(encoding="utf-8-sig"))
                except Exception as e: messagebox.showerror("Open", str(e), parent=win)
        self.button(bar, " Open info file", "open", load_info).pack(side="left")
        self.button(bar, " Fill and save", "generate", lambda: (keep(), self.save_filled(win)),
                    "Accent.TButton").pack(side="right")
        try: panel(self, every)
        except Exception as e: messagebox.showerror("Fill template", str(e), parent=win)
        self.apply_theme()
    def show_library(self):
        win = self.window("Library", "560x380")
        tree = ttk.Treeview(win, columns=("name", "type"), show="headings", selectmode="browse")
        tree.heading("name", text="Name"); tree.heading("type", text="Type")
        bar = ttk.Frame(win, padding=8); bar.pack(side="bottom", fill="x")
        tree.pack(fill="both", expand=True, padx=8, pady=(8, 0))
        def refresh():
            tree.delete(*tree.get_children())
            for row in library.entries(): tree.insert("", "end", iid=row[0], values=row)
        def use(*_):
            if not tree.selection(): return
            name = tree.selection()[0]
            spec, tpl = library.load(name)
            self.put(self.spec, spec); self.use_template(tpl)
            self.status.set(f"Using '{name}' from library"); win.destroy()
        def remove():
            if tree.selection() and messagebox.askyesno("Delete", f"Delete '{tree.selection()[0]}'?", parent=win):
                if self.template and Path(self.template).parent.name == tree.selection()[0]: self.clear()
                library.delete(tree.selection()[0]); refresh()
        self.button(bar, " Use", "template", use).pack(side="right")
        self.button(bar, " Delete", "delete", remove).pack(side="left")
        tree.bind("<Double-1>", use); refresh()

    def about(self):
        win = self.window("About DocFormatter", "640x560")
        tabs = ttk.Notebook(win); tabs.pack(fill="both", expand=True, padx=10, pady=10)
        box, legal = ttk.Frame(tabs, padding=18), ttk.Frame(tabs, padding=8)
        tabs.add(box, text=" About", image=self.icons["about"], compound="left")
        tabs.add(legal, text=" License", image=self.icons["template"], compound="left")
        self.about_image = self.icons["app256"].subsample(2)
        ttk.Label(box, image=self.about_image).pack()
        ttk.Label(box, text="DocFormatter", style="Title.TLabel").pack(pady=(6, 0))
        ttk.Label(box, text=f"Version {__version__}", style="Muted.TLabel").pack()
        ttk.Separator(box).pack(fill="x", pady=14)
        badge = tk.Canvas(box, width=52, height=52, highlightthickness=0, bg=self.colors["bg"])
        badge.create_oval(2, 2, 50, 50, fill=ACCENT, outline="")
        badge.create_text(26, 26, text="IU", fill="#FFFFFF", font=("", 15, "bold")); badge.pack()
        ttk.Label(box, text="Iqbal Uddin Khan", font=("", 13, "bold")).pack(pady=(6, 2))
        ttk.Label(box, text="Assistant Professor · DIT | FEST - HU").pack()
        ttk.Label(box, text="Program Coordinator, DIT").pack()
        mail = ttk.Label(box, text="iqbalsound@yahoo.com", foreground=self.colors["edited"], cursor="hand2")
        mail.pack(pady=4); mail.bind("<Button-1>", lambda e: webbrowser.open("mailto:iqbalsound@yahoo.com"))
        ttk.Label(box, text="Copyright (c) 2026 Iqbal Uddin Khan. All rights reserved.",
                  style="Muted.TLabel").pack(side="bottom")
        text = self.textbox(legal); text.pack(fill="both", expand=True)
        text.insert("1.0", (ASSETS / "LICENSE.txt").read_text(encoding="utf-8")); text.configure(state="disabled")
        self.apply_theme()

    def generate(self):
        kind = self.kind.get()
        out = filedialog.asksaveasfilename(defaultextension=kind, filetypes=[("Output", "*" + kind)])
        if not out: return
        self.status.set("Generating..."); self.update_idletasks()
        try:
            app.generate(self.content.get("1.0", "end"), out, self.spec.get("1.0", "end"), self.template)
        except Exception as e:
            self.status.set("Generation failed"); return messagebox.showerror("Error", str(e))
        self.finish(out, self)

def run():
    App().mainloop()
