"""Editable-areas panel, shared by the Edit areas and Fill template windows."""
import tkinter as tk
from tkinter import ttk, messagebox
from . import areas
from .fill import Doc

KINDS = {"Marks": "marks", "Tables": "table", "Text": "text"}

def panel(ui, parent):
    found, titles = areas.scan(Doc(ui.template))
    view, value, total = tk.StringVar(value="All"), tk.StringVar(), tk.StringVar()
    current = [None]
    top = ttk.Frame(parent, padding=8); top.pack(fill="x")
    pick = ttk.Combobox(top, textvariable=view, values=["All", *KINDS], state="readonly", width=8)
    pick.pack(side="left")
    ttk.Label(top, textvariable=total, style="Muted.TLabel", padding=(12, 0)).pack(side="left")
    edit = ttk.Frame(parent, padding=8); edit.pack(side="bottom", fill="x")
    ttk.Label(edit, text="Value ").pack(side="left")
    ttk.Entry(edit, textvariable=value).pack(side="left", fill="x", expand=True)
    body = ttk.Frame(parent); body.pack(fill="both", expand=True, padx=8)
    tree = ttk.Treeview(body, columns=("header", "value"), selectmode="browse")
    for col, label, width in (("#0", "Area", 290), ("header", "Top row", 170), ("value", "Value", 430)):
        tree.heading(col, text=label); tree.column(col, width=width)
    scroll = ttk.Scrollbar(body, command=tree.yview); tree.configure(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y"); tree.pack(fill="both", expand=True)

    def update(i):
        if tree.exists(str(i)):
            a, done = found[i], i in ui.edits
            tree.item(str(i), text=("● " if done else "") + a["where"],
                      values=(a["header"], ui.edits.get(i, a["value"])), tags=("edited",) if done else ())
        total.set(areas.summary(found, ui.edits))

    def refresh(*_):
        current[0] = None
        value.set("")
        tree.delete(*tree.get_children())
        want = view.get()
        for a in found:
            in_table = a["group"].startswith("Table")
            if want != "All" and a["kind"] != KINDS[want] and not (want == "Tables" and in_table): continue
            g = a["group"]
            if not tree.exists(g):
                tree.insert("", "end", iid=g, open=True, text=g, values=("", titles.get(g, "")))
            tree.insert(g, "end", iid=str(a["id"]))
            update(a["id"])
        total.set(areas.summary(found, ui.edits))
        tree.tag_configure("edited", foreground=ui.colors["edited"])

    def select(*_):
        s = tree.selection()
        current[0] = None
        i = int(s[0]) if s and s[0].isdigit() else None
        value.set("" if i is None else ui.edits.get(i, found[i]["value"]))
        current[0] = i

    def typed(*_):  # saved as you type, so nothing is lost by clicking elsewhere
        i = current[0]
        if i is None: return
        if value.get() == found[i]["value"]: ui.edits.pop(i, None)
        else: ui.edits[i] = value.get()
        for other in ui.panels: other(i)

    value.trace_add("write", typed)
    pick.bind("<<ComboboxSelected>>", refresh); tree.bind("<<TreeviewSelect>>", select)
    ui.panels.append(update)
    tree.bind("<Destroy>", lambda e: ui.panels.remove(update) if update in ui.panels else None)
    refresh()

def open_editor(ui):
    if not ui.template: return messagebox.showinfo("Edit areas", "Load a template first.")
    win = ui.window("Edit areas", "980x640")
    bar = ttk.Frame(win, padding=8); bar.pack(side="bottom", fill="x")
    ui.button(bar, " Save as", "generate", lambda: ui.save_filled(win), "Accent.TButton").pack(side="right")
    ttk.Label(bar, style="Muted.TLabel", text="Changes are shared with Fill template.").pack(side="left")
    try: panel(ui, win)
    except Exception as e:
        win.destroy(); return messagebox.showerror("Edit areas", str(e))
    ui.apply_theme()
