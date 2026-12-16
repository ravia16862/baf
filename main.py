import os
import re
import sqlite3
import subprocess
import sys
import tkinter as tk
import zipfile
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from xml.sax.saxutils import escape

if os.name == "nt" and not getattr(sys, "frozen", False):
    try:
        import ctypes
        _hwnd = ctypes.windll.kernel32.GetConsoleWindow()
        if _hwnd:
            ctypes.windll.user32.ShowWindow(_hwnd, 0)
    except Exception:
        pass

def get_data_dir():
    if getattr(sys, "frozen", False):
        d = Path(sys.executable).resolve().parent
        try:
            t = d / ".test"
            t.touch()
            t.unlink()
            return d
        except OSError:
            f = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "BAF_Register"
            f.mkdir(parents=True, exist_ok=True)
            return f
    return Path(__file__).resolve().parent

def reg_key(v):
    return "".join((v or "").split()).upper()

def safe_name(s):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", s.strip()).rstrip(". ") or "Class_Export"

def unique_sheet_title(name, used_titles):
    base = safe_name(name)[:31]
    title = base
    counter = 2
    while title.lower() in used_titles:
        suffix = f" ({counter})"
        title = f"{base[:31 - len(suffix)]}{suffix}"
        counter += 1
    used_titles.add(title.lower())
    return title

def write_native_xlsx(filepath, sheets):
    """Write a styled multi-sheet .xlsx workbook using only Python's built-in zipfile."""
    base_url = "http://schemas.openxmlformats" + ".org/"
    ns_ct = base_url + "package/2006/content-types"
    ns_rel = base_url + "package/2006/relationships"
    ns_main = base_url + "spreadsheetml/2006/main"
    ns_doc = base_url + "officeDocument/2006/relationships"

    content_types = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<Types xmlns="{ns_ct}">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    for i in range(1, len(sheets) + 1):
        content_types.append(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
    content_types.append("</Types>")

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{ns_rel}">'
        f'<Relationship Id="rId1" Type="{ns_doc}/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    wb_sheets_xml = []
    wb_rels_xml = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<Relationships xmlns="{ns_rel}">',
    ]
    for i, (title, _) in enumerate(sheets, start=1):
        wb_sheets_xml.append(
            f'<sheet name="{escape(title)}" sheetId="{i}" r:id="rId{i}"/>'
        )
        wb_rels_xml.append(
            f'<Relationship Id="rId{i}" Type="{ns_doc}/worksheet" Target="worksheets/sheet{i}.xml"/>'
        )
    wb_rels_xml.append(
        f'<Relationship Id="rId{len(sheets) + 1}" Type="{ns_doc}/styles" Target="styles.xml"/>'
    )
    wb_rels_xml.append("</Relationships>")

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<workbook xmlns="{ns_main}" xmlns:r="{ns_doc}">'
        f"<sheets>{''.join(wb_sheets_xml)}</sheets>"
        "</workbook>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<styleSheet xmlns="{ns_main}">'
        '<fonts count="2">'
        '<font><sz val="11"/><name val="Segoe UI"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Segoe UI"/></font>'
        "</fonts>"
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF203957"/></patternFill></fill>'
        "</fills>"
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
        "</cellXfs>"
        "</styleSheet>"
    )

    with zipfile.ZipFile(filepath, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "\n".join(content_types))
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", "\n".join(wb_rels_xml))
        zf.writestr("xl/styles.xml", styles_xml)

        for i, (_, rows) in enumerate(sheets, start=1):
            last_row = max(1, len(rows) + 1)
            sheet_lines = [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                f'<worksheet xmlns="{ns_main}">',
                '<sheetViews><sheetView workbookViewId="0">'
                '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                "</sheetView></sheetViews>",
                "<cols>"
                '<col min="1" max="1" width="45" customWidth="1"/>'
                '<col min="2" max="2" width="30" customWidth="1"/>'
                "</cols>",
                "<sheetData>",
                '<row r="1">'
                '<c r="A1" s="1" t="inlineStr"><is><t>STUDENT NAME</t></is></c>'
                '<c r="B1" s="1" t="inlineStr"><is><t>REGISTRATION NUMBER</t></is></c>'
                "</row>",
            ]
            for r_idx, (name, reg) in enumerate(rows, start=2):
                n_esc = escape(name or "")
                r_esc = escape(reg or "")
                sheet_lines.append(
                    f'<row r="{r_idx}">'
                    f'<c r="A{r_idx}" t="inlineStr"><is><t xml:space="preserve">{n_esc}</t></is></c>'
                    f'<c r="B{r_idx}" t="inlineStr"><is><t xml:space="preserve">{r_esc}</t></is></c>'
                    "</row>"
                )
            sheet_lines.append("</sheetData>")
            sheet_lines.append(f'<autoFilter ref="A1:B{last_row}"/>')
            sheet_lines.append("</worksheet>")
            zf.writestr(f"xl/worksheets/sheet{i}.xml", "\n".join(sheet_lines))

def make_hover_btn(parent, text, command, bg="#163449", fg="#dfebff", hover_bg="#20516a",
                   hover_fg="#63e6df", border="#247b91", font=("Segoe UI", 10, "bold"),
                   anchor="center", padx=12, pady=8):
    btn = tk.Button(
        parent, text=text, command=command, bg=bg, fg=fg,
        activebackground=hover_bg, activeforeground=hover_fg,
        font=font, anchor=anchor, padx=padx, pady=pady,
        relief="flat", bd=0, cursor="hand2",
        highlightthickness=1, highlightbackground=border, highlightcolor=border,
    )
    btn._base_colors = (bg, fg, border)
    btn._hover_colors = (hover_bg, hover_fg, border)

    def on_enter(_):
        if str(btn["state"]) != "disabled":
            btn.config(bg=hover_bg, fg=hover_fg)

    def on_leave(_):
        if str(btn["state"]) != "disabled":
            btn.config(bg=bg, fg=fg)

    btn.bind("<Enter>", on_enter)
    btn.bind("<Leave>", on_leave)
    return btn

class DB:
    def __init__(self, path):
        self.conn = sqlite3.connect(str(path))
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA foreign_keys = ON;")
        with self.conn:
            self.conn.execute(
                "CREATE TABLE IF NOT EXISTS classes ("
                "id INTEGER PRIMARY KEY, "
                "name TEXT NOT NULL UNIQUE COLLATE NOCASE);"
            )
            self.conn.execute(
                "CREATE TABLE IF NOT EXISTS students ("
                "id INTEGER PRIMARY KEY, "
                "class_id INTEGER NOT NULL REFERENCES classes(id) ON DELETE CASCADE, "
                "name TEXT, reg TEXT, reg_key TEXT, "
                "UNIQUE(class_id, reg_key));"
            )

    def classes(self):
        return self.conn.execute(
            "SELECT id, name FROM classes ORDER BY name COLLATE NOCASE;"
        ).fetchall()

    def add_class(self, name):
        with self.conn:
            return self.conn.execute(
                "INSERT INTO classes (name) VALUES (?);", (name,)
            ).lastrowid

    def rename_class(self, cid, name):
        with self.conn:
            self.conn.execute("UPDATE classes SET name=? WHERE id=?;", (name, cid))

    def del_class(self, cid):
        with self.conn:
            self.conn.execute("DELETE FROM classes WHERE id=?;", (cid,))

    def students(self, cid):
        return self.conn.execute(
            "SELECT id, name, reg FROM students WHERE class_id=? ORDER BY id;", (cid,)
        ).fetchall()

    def dup_reg(self, cid, rk, excl=None):
        if not rk:
            return False
        sql = "SELECT 1 FROM students WHERE class_id=? AND reg_key=?" + (
            " AND id!=?" if excl else ""
        )
        return (
            self.conn.execute(sql, (cid, rk, excl) if excl else (cid, rk)).fetchone()
            is not None
        )

    def add_student(self, cid, name, reg):
        with self.conn:
            return self.conn.execute(
                "INSERT INTO students (class_id, name, reg, reg_key) VALUES (?,?,?,?);",
                (cid, name, reg, reg_key(reg) or None),
            ).lastrowid

    def upd_student(self, sid, name, reg):
        with self.conn:
            self.conn.execute(
                "UPDATE students SET name=?, reg=?, reg_key=? WHERE id=?;",
                (name, reg, reg_key(reg) or None, sid),
            )

    def del_student(self, sid):
        with self.conn:
            self.conn.execute("DELETE FROM students WHERE id=?;", (sid,))
class DarkInputDialog(tk.Toplevel):
    def __init__(self, parent, title, prompt, initial=""):
        super().__init__(parent)
        self.title(title)
        self.configure(bg="#0f1a2b")
        self.geometry("390x185")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.result = None

        tk.Label(
            self, text=title, bg="#0f1a2b", fg="#63e6df",
            font=("Segoe UI", 13, "bold"), anchor="w",
        ).pack(fill="x", padx=20, pady=(16, 4))

        tk.Label(
            self, text=prompt, bg="#0f1a2b", fg="#9ec0e6",
            font=("Segoe UI", 10), anchor="w",
        ).pack(fill="x", padx=20, pady=(0, 8))

        self.var = tk.StringVar(value=initial)
        ent = tk.Entry(
            self, textvariable=self.var, bg="#101e30", fg="#ffffff",
            insertbackground="#63e6df", font=("Segoe UI", 11),
            relief="flat", highlightthickness=1, highlightbackground="#28415b",
            highlightcolor="#63e6df",
        )
        ent.pack(fill="x", padx=20, ipady=6)
        ent.select_range(0, tk.END)
        ent.focus_set()

        row = tk.Frame(self, bg="#0f1a2b")
        row.pack(fill="x", padx=20, pady=(16, 0))

        make_hover_btn(
            row, "Save", self._ok, bg="#1f6f78", fg="#ffffff",
            hover_bg="#288994", hover_fg="#ffffff", border="#35a7b5", pady=6
        ).pack(side="right", padx=(8, 0))

        make_hover_btn(
            row, "Cancel", self.destroy, pady=6
        ).pack(side="right")

        self.bind("<Return>", lambda _: self._ok())
        self.bind("<Escape>", lambda _: self.destroy())
        self._center(parent)
        self.wait_window()

    def _center(self, parent):
        self.update_idletasks()
        px, py = parent.winfo_rootx(), parent.winfo_rooty()
        pw, ph = parent.winfo_width(), parent.winfo_height()
        w, h = self.winfo_width(), self.winfo_height()
        x = max(0, px + (pw - w) // 2)
        y = max(0, py + (ph - h) // 2)
        self.geometry(f"+{x}+{y}")

    def _ok(self):
        self.result = self.var.get()
        self.destroy()

class DarkConfirmDialog(tk.Toplevel):
    def __init__(self, parent, title, message, confirm_text="Delete", danger=True):
        super().__init__(parent)
        self.title(title)
        self.configure(bg="#0f1a2b")
        self.geometry("400x175")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.confirmed = False

        accent = "#ff7b89" if danger else "#63e6df"
        tk.Label(
            self, text=title, bg="#0f1a2b", fg=accent,
            font=("Segoe UI", 13, "bold"), anchor="w",
        ).pack(fill="x", padx=20, pady=(16, 6))

        tk.Label(
            self, text=message, bg="#0f1a2b", fg="#dfebff",
            font=("Segoe UI", 10), anchor="w", justify="left", wraplength=360,
        ).pack(fill="x", padx=20, pady=(0, 16))

        row = tk.Frame(self, bg="#0f1a2b")
        row.pack(fill="x", padx=20)

        if danger:
            make_hover_btn(
                row, confirm_text, self._yes, bg="#5c1d28", fg="#ffd6d6",
                hover_bg="#7a2635", hover_fg="#ffffff", border="#a8384b", pady=6
            ).pack(side="right", padx=(8, 0))
        else:
            make_hover_btn(
                row, confirm_text, self._yes, bg="#1f6f78", fg="#ffffff",
                hover_bg="#288994", hover_fg="#ffffff", border="#35a7b5", pady=6
            ).pack(side="right", padx=(8, 0))

        make_hover_btn(row, "Cancel", self.destroy, pady=6).pack(side="right")

        self.bind("<Escape>", lambda _: self.destroy())
        self._center(parent)
        self.wait_window()

    def _center(self, parent):
        self.update_idletasks()
        px, py = parent.winfo_rootx(), parent.winfo_rooty()
        pw, ph = parent.winfo_width(), parent.winfo_height()
        w, h = self.winfo_width(), self.winfo_height()
        x = max(0, px + (pw - w) // 2)
        y = max(0, py + (ph - h) // 2)
        self.geometry(f"+{x}+{y}")

    def _yes(self):
        self.confirmed = True
        self.destroy()

class ExportClassesDialog(tk.Toplevel):
    def __init__(self, parent, classes, default_cid=None):
        super().__init__(parent)
        self.title("Export Multiple Classes")
        self.configure(bg="#0f1a2b")
        self.geometry("390x450")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.selected = None
        self.vars = []

        tk.Label(
            self, text="Export Multiple Classes", bg="#0f1a2b", fg="#63e6df",
            font=("Segoe UI", 14, "bold"), anchor="w",
        ).pack(fill="x", padx=18, pady=(16, 2))

        tk.Label(
            self, text="Each selected class will be saved as its own worksheet tab.",
            bg="#0f1a2b", fg="#9ec0e6", font=("Segoe UI", 10), anchor="w",
        ).pack(fill="x", padx=18, pady=(0, 10))

        top_bar = tk.Frame(self, bg="#0f1a2b")
        top_bar.pack(fill="x", padx=18, pady=(0, 8))

        for label, state in [("Select All", True), ("Clear All", False)]:
            make_hover_btn(
                top_bar, label, lambda s=state: self._set_all(s),
                font=("Segoe UI", 9, "bold"), padx=10, pady=4
            ).pack(side="left", padx=(0, 8))

        box_frame = tk.Frame(
            self, bg="#101e30", highlightthickness=1, highlightbackground="#28415b"
        )
        box_frame.pack(fill="both", expand=True, padx=18, pady=(0, 14))

        canvas = tk.Canvas(box_frame, bg="#101e30", highlightthickness=0)
        scrollbar = ttk.Scrollbar(
            box_frame, orient="vertical", command=canvas.yview,
            style="Dark.Vertical.TScrollbar"
        )
        inner = tk.Frame(canvas, bg="#101e30")
        inner.bind("<Configure>", lambda _: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True, padx=6, pady=6)
        scrollbar.pack(side="right", fill="y")

        def _on_wheel(ev):
            canvas.yview_scroll(int(-1 * (ev.delta / 120)), "units")

        canvas.bind("<MouseWheel>", _on_wheel)
        inner.bind("<MouseWheel>", _on_wheel)

        for cid, cname in classes:
            var = tk.BooleanVar(value=(cid == default_cid))
            self.vars.append((cid, cname, var))
            cb = tk.Checkbutton(
                inner, text=cname, variable=var, bg="#101e30", fg="#dfebff",
                selectcolor="#193449", activebackground="#101e30",
                activeforeground="#63e6df", font=("Segoe UI", 11),
                anchor="w", padx=6, pady=4, cursor="hand2",
            )
            cb.pack(fill="x")
            cb.bind("<MouseWheel>", _on_wheel)

        btn_row = tk.Frame(self, bg="#0f1a2b")
        btn_row.pack(fill="x", padx=18, pady=(0, 16))

        make_hover_btn(
            btn_row, "Export Workbook", self._confirm, bg="#1f6f78", fg="#ffffff",
            hover_bg="#288994", hover_fg="#ffffff", border="#35a7b5", padx=14, pady=6
        ).pack(side="right", padx=(8, 0))

        make_hover_btn(btn_row, "Cancel", self.destroy, padx=14, pady=6).pack(side="right")

        self.bind("<Escape>", lambda _: self.destroy())
        self.update_idletasks()
        px, py = parent.winfo_rootx(), parent.winfo_rooty()
        pw, ph = parent.winfo_width(), parent.winfo_height()
        x = max(0, px + (pw - self.winfo_width()) // 2)
        y = max(0, py + (ph - self.winfo_height()) // 2)
        self.geometry(f"+{x}+{y}")
        self.wait_window()

    def _set_all(self, value):
        for _, _, var in self.vars:
            var.set(value)

    def _confirm(self):
        chosen = [(cid, cname) for cid, cname, var in self.vars if var.get()]
        if not chosen:
            messagebox.showwarning("No Classes Selected", "Please select at least one class.", parent=self)
            return
        self.selected = chosen
        self.destroy()
class App(tk.Tk):
    def __init__(self, db, base_dir):
        super().__init__()
        self.db, self.base_dir = db, base_dir
        self.cid, self.cname = None, ""
        self.cls_list, self.rows, self.iid_map = [], [], {}
        self.editor, self.ed_rc = None, None
        self.last_col = 0
        self.title("BAF | Simple Student Register")
        self.configure(bg="#0b1220")
        self.geometry("960x720")
        self.minsize(820, 580)
        self.protocol("WM_DELETE_WINDOW", self._close)
        self._setup_ui()
        self._load_classes()

    def _setup_ui(self):
        st = ttk.Style(self)
        st.theme_use("clam")
        st.configure(
            "T.Treeview", background="#101e30", foreground="#dfebff",
            fieldbackground="#101e30", bordercolor="#28415b",
            borderwidth=0, rowheight=34, font=("Segoe UI", 11),
        )
        st.map(
            "T.Treeview",
            background=[("selected", "#1d4e68")],
            foreground=[("selected", "#ffffff")],
        )
        st.configure(
            "T.Treeview.Heading", background="#162d42", foreground="#63e6df",
            relief="flat", font=("Segoe UI", 10, "bold"), padding=(10, 10),
        )
        st.map("T.Treeview.Heading", background=[("active", "#1c3852")])

        st.configure(
            "Dark.Vertical.TScrollbar",
            gripcount=0, background="#1c3852", darkcolor="#101e30",
            lightcolor="#101e30", troughcolor="#0d1828",
            bordercolor="#0d1828", arrowcolor="#63e6df",
        )
        st.map("Dark.Vertical.TScrollbar", background=[("active", "#264d70")])

        root = tk.Frame(self, bg="#0b1220")
        root.pack(fill="both", expand=True, padx=18, pady=18)

        side = tk.Frame(
            root, bg="#0f1a2b", width=236,
            highlightthickness=1, highlightbackground="#1f344d",
        )
        side.pack(side="left", fill="y", padx=(0, 18))
        side.pack_propagate(False)

        brand_box = tk.Frame(side, bg="#0f1a2b")
        brand_box.pack(fill="x", padx=16, pady=(16, 12))

        tk.Label(
            brand_box, text="BAF", bg="#0f1a2b", fg="#63e6df",
            font=("Segoe UI", 22, "bold"), anchor="w",
        ).pack(fill="x")
        tk.Label(
            brand_box, text="STUDENT REGISTER", bg="#0f1a2b", fg="#8fb3d9",
            font=("Segoe UI", 9, "bold"), anchor="w",
        ).pack(fill="x")

        tk.Frame(side, bg="#1f344d", height=1).pack(fill="x", padx=16, pady=(0, 12))

        tk.Label(
            side, text="CLASSES", bg="#0f1a2b", fg="#6c8bb0",
            font=("Segoe UI", 9, "bold"), anchor="w",
        ).pack(fill="x", padx=16, pady=(0, 6))

        lb_wrap = tk.Frame(
            side, bg="#101e30", highlightthickness=1, highlightbackground="#28415b"
        )
        lb_wrap.pack(fill="x", padx=16, pady=(0, 14))

        self.lb = tk.Listbox(
            lb_wrap, bg="#101e30", fg="#dfebff", selectbackground="#1d4e68",
            selectforeground="#63e6df", font=("Segoe UI", 11), height=8,
            bd=0, highlightthickness=0, exportselection=False, activestyle="none",
        )
        self.lb.pack(fill="x", padx=6, pady=6)
        self.lb.bind("<<ListboxSelect>>", self._on_cls_pick)

        self.btns = []
        actions = [
            ("+ New class", self._new_cls, {
                "bg": "#1a5f68", "fg": "#ffffff", "hover_bg": "#227a85",
                "hover_fg": "#ffffff", "border": "#309aa8"
            }),
            ("Rename class", self._ren_cls, {}),
            ("Delete class", self._del_cls, {
                "hover_bg": "#4d1b26", "hover_fg": "#ffb3be", "border": "#247b91"
            }),
            ("Export this class", self._exp_cls, {}),
            ("Export multiple...", self._exp_multi_cls, {}),
        ]
        for txt, cmd, style_kw in actions:
            b = make_hover_btn(
                side, txt, cmd, anchor="w", padx=12, pady=7,
                font=("Segoe UI", 10, "bold"), **style_kw
            )
            b.pack(fill="x", padx=16, pady=(0, 8))
            self.btns.append(b)

        if not getattr(sys, "frozen", False):
            make_hover_btn(
                side, "Build EXE (--windowed)", self._build_exe,
                bg="#173b2c", fg="#c7f0d4", hover_bg="#225740",
                hover_fg="#ffffff", border="#367d5e",
                font=("Segoe UI", 9, "bold"), anchor="w", padx=12, pady=7,
            ).pack(side="bottom", fill="x", padx=16, pady=16)

        main = tk.Frame(root, bg="#0b1220")
        main.pack(side="left", fill="both", expand=True)

        hdr_row = tk.Frame(main, bg="#0b1220")
        hdr_row.pack(fill="x", pady=(0, 12))

        self.hdr = tk.Label(
            hdr_row, text="Select or create a class", bg="#0b1220", fg="#ffffff",
            font=("Segoe UI", 19, "bold"), anchor="w",
        )
        self.hdr.pack(side="left", fill="x", expand=True)

        self.count_pill = tk.Label(
            hdr_row, text="0 Students", bg="#13273d", fg="#63e6df",
            font=("Segoe UI", 10, "bold"), padx=12, pady=4,
            highlightthickness=1, highlightbackground="#247b91",
        )
        self.count_pill.pack(side="right")

        search_box = tk.Frame(
            main, bg="#101e30", highlightthickness=1, highlightbackground="#28415b"
        )
        search_box.pack(fill="x", pady=(0, 12))

        tk.Label(
            search_box, text="SEARCH", bg="#101e30", fg="#63e6df",
            font=("Segoe UI", 8, "bold"), padx=10,
        ).pack(side="left")

        self.svar = tk.StringVar(value="Search name or registration number...")
        self.s_ph = True
        self.sent = tk.Entry(
            search_box, textvariable=self.svar, bg="#101e30", fg="#6c8bb0",
            insertbackground="#63e6df", font=("Segoe UI", 11), relief="flat", bd=0,
        )
        self.sent.pack(side="left", fill="x", expand=True, ipady=7, padx=(0, 10))
        self.sent.bind("<FocusIn>", self._s_in)
        self.sent.bind("<FocusOut>", self._s_out)
        self.svar.trace_add("write", lambda *_: self._render() if not self.s_ph else None)

        tf = tk.Frame(
            main, bg="#101e30", highlightthickness=1, highlightbackground="#28415b"
        )
        tf.pack(fill="both", expand=True, pady=(0, 12))

        self.tree = ttk.Treeview(
            tf, columns=("idx", "n", "r"), show="headings",
            style="T.Treeview", selectmode="extended",
        )
        self.tree.heading("idx", text="#", anchor="center")
        self.tree.heading("n", text="STUDENT NAME", anchor="w")
        self.tree.heading("r", text="REGISTRATION NUMBER", anchor="w")
        self.tree.column("idx", width=48, minwidth=44, anchor="center", stretch=False)
        self.tree.column("n", width=360, anchor="w")
        self.tree.column("r", width=220, anchor="w", stretch=False)

        self.tree.tag_configure("even", background="#101e30")
        self.tree.tag_configure("odd", background="#132338")

        vsb = ttk.Scrollbar(
            tf, orient="vertical", command=self.tree.yview,
            style="Dark.Vertical.TScrollbar",
        )
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self.tree.bind("<Button-1>", self._click)
        self.tree.bind("<Return>", self._on_tree_enter)
        self.tree.bind("<Control-a>", self._select_all)
        self.tree.bind("<Control-A>", self._select_all)
        self.tree.bind("<Control-c>", self._copy)
        self.tree.bind("<Control-C>", self._copy)
        self.tree.bind("<<Copy>>", self._copy)
        self.tree.bind("<Control-v>", self._paste)
        self.tree.bind("<Control-V>", self._paste)
        self.tree.bind("<<Paste>>", self._paste)

        self.stat = tk.Label(
            main,
            text="Ready  •  Click a cell to edit, Shift/Ctrl+Click or Ctrl+A to select rows, Ctrl+C / Ctrl+V to copy & paste.",
            bg="#0f1a2b", fg="#9ec0e6", font=("Segoe UI", 10),
            anchor="w", padx=14, pady=9,
            highlightthickness=1, highlightbackground="#1f344d",
        )
        self.stat.pack(fill="x")

    def _on_tree_enter(self, _):
        sel = self.tree.selection()
        r = self.iid_map.get(sel[0], 0) if sel else 0
        self._edit(r, self.last_col)
        return "break"

    def _select_all(self, _=None):
        if not self.cid:
            return "break"
        self._save_ed()
        items = [
            iid for iid, idx in self.iid_map.items()
            if self.rows[idx]["n"] or self.rows[idx]["r"]
        ]
        if items:
            self.tree.selection_set(items)
            self._msg(f"Selected {len(items)} student row(s). Press Ctrl+C to copy.")
        return "break"

    def _copy(self, _=None):
        if self.editor and self.ed_rc:
            try:
                if self.editor.selection_present():
                    txt = self.editor.selection_get()
                    self.clipboard_clear()
                    self.clipboard_append(txt)
                    self._msg("Copied selected text.")
                    return "break"
            except tk.TclError:
                pass
            r, c = self.ed_rc
            val = self.rows[r]["n"] if c == 0 else self.rows[r]["r"]
            if val:
                self.clipboard_clear()
                self.clipboard_append(val)
                self._msg("Copied cell value.")
            return "break"

        sel = self.tree.selection()
        if not sel:
            return "break"

        out_lines = []
        for iid in sel:
            idx = self.iid_map.get(iid)
            if idx is None:
                continue
            row = self.rows[idx]
            if row["n"] or row["r"]:
                out_lines.append(f"{row['n']}\t{row['r']}")

        if not out_lines:
            self._msg("Nothing to copy in selected blank row(s).")
            return "break"

        self.clipboard_clear()
        self.clipboard_append("\n".join(out_lines))
        self._msg(f"Copied {len(out_lines)} student row(s) to clipboard.")
        return "break"

    def _s_in(self, _):
        if self.s_ph:
            self.s_ph = False
            self.svar.set("")
            self.sent.config(fg="#dfebff")

    def _s_out(self, _):
        if not self.svar.get().strip():
            self.s_ph = True
            self.sent.config(fg="#6c8bb0")
            self.svar.set("Search name or registration number...")

    def _msg(self, txt, err=False):
        self.stat.config(
            text=txt,
            bg="#3a1620" if err else "#0f1a2b",
            fg="#ffd6d6" if err else "#9ec0e6",
            highlightbackground="#8a2c3d" if err else "#1f344d",
        )

    def _update_count(self):
        if not self.cid:
            self.count_pill.config(text="No Class")
            return
        total = sum(1 for r in self.rows if r["n"] or r["r"])
        self.count_pill.config(text=f"{total} Student{'s' if total != 1 else ''}")

    def _load_classes(self, pick_id=None):
        self._kill_ed()
        self.lb.delete(0, tk.END)
        self.cls_list = [(r["id"], r["name"]) for r in self.db.classes()]
        for _, n in self.cls_list:
            self.lb.insert(tk.END, f"  {n}")
        if not self.cls_list:
            self.cid, self.cname = None, ""
            self.hdr.config(text="Create your first class")
            self.rows = [{"id": None, "n": "", "r": ""} for _ in range(20)]
            self._render()
            for b in self.btns[1:]:
                b.config(state="disabled", bg="#132233", fg="#55708f")
            return
        for b in self.btns[1:]:
            bg, fg, _ = b._base_colors
            b.config(state="normal", bg=bg, fg=fg)
        idx = next((i for i, (c, _) in enumerate(self.cls_list) if c == pick_id), 0)
        self.lb.selection_set(idx)
        self._select_cls(idx)

    def _on_cls_pick(self, _):
        sel = self.lb.curselection()
        if sel:
            (idx,) = sel
            self._select_cls(idx)

    def _select_cls(self, idx):
        self._kill_ed()
        self.cid, self.cname = self.cls_list[idx]
        self.hdr.config(text=self.cname)
        sts = self.db.students(self.cid)
        self.rows = [{"id": s["id"], "n": s["name"] or "", "r": s["reg"] or ""} for s in sts]
        while len(self.rows) < 20:
            self.rows.append({"id": None, "n": "", "r": ""})
        if self.rows[-1]["n"] or self.rows[-1]["r"]:
            self.rows.append({"id": None, "n": "", "r": ""})
        self._render()
        self._msg("Ready  •  Click a cell to edit, Shift/Ctrl+Click or Ctrl+A to select rows, Ctrl+C / Ctrl+V to copy & paste.")

    def _render(self):
        self.tree.delete(*self.tree.get_children())
        self.iid_map.clear()
        q = "" if self.s_ph else self.svar.get().strip().lower()
        blank_i = next(
            (i for i in range(len(self.rows) - 1, -1, -1) if not self.rows[i]["n"] and not self.rows[i]["r"]),
            -1,
        )
        vis_idx = 0
        for i, r in enumerate(self.rows):
            if q and i != blank_i and q not in r["n"].lower() and q not in r["r"].lower():
                continue
            iid = f"r{i}"
            tag = "even" if vis_idx % 2 == 0 else "odd"
            self.tree.insert("", "end", iid=iid, values=(i + 1, r["n"], r["r"]), tags=(tag,))
            self.iid_map[iid] = i
            vis_idx += 1
        self._update_count()

    def _click(self, ev):
        if not self.cid or self.tree.identify("region", ev.x, ev.y) != "cell":
            return
        if ev.state & 0x0001 or ev.state & 0x0004:
            self._save_ed()
            return
        iid, col = self.tree.identify_row(ev.y), self.tree.identify_column(ev.x)
        if iid in self.iid_map and col in ("#2", "#3"):
            self._save_ed()
            c = 0 if col == "#2" else 1
            self.last_col = c
            self.after(10, lambda r=self.iid_map[iid], c=c: self._edit(r, c))

    def _kill_ed(self):
        if self.editor:
            try:
                self.editor.destroy()
            except tk.TclError:
                pass
        self.editor, self.ed_rc = None, None

    def _edit(self, r, c):
        if not self.cid or r >= len(self.rows):
            return
        self._kill_ed()
        self.last_col = c
        iid = f"r{r}"
        if not self.tree.exists(iid):
            if not self.s_ph and self.svar.get().strip():
                self.svar.set("")
                self.update_idletasks()
            if not self.tree.exists(iid):
                return
        self.tree.selection_set(iid)
        self.tree.see(iid)
        self.update_idletasks()
        box = self.tree.bbox(iid, "#2" if c == 0 else "#3")
        if not box:
            return
        bx, by, bw, bh = box
        e = tk.Entry(
            self.tree, bg="#193449", fg="#ffffff", insertbackground="#63e6df",
            font=("Segoe UI", 11), relief="flat", highlightthickness=2, highlightcolor="#63e6df",
        )
        e.place(x=bx, y=by, width=bw, height=bh)
        e.insert(0, self.rows[r]["n"] if c == 0 else self.rows[r]["r"])
        e.select_range(0, tk.END)
        e.focus_set()
        self.editor, self.ed_rc = e, (r, c)
        e.bind("<Return>", self._enter)
        e.bind("<KP_Enter>", self._enter)
        e.bind("<Escape>", lambda _: self._kill_ed())
        e.bind("<FocusOut>", lambda _: self._save_ed())
        e.bind("<Control-c>", self._copy)
        e.bind("<Control-C>", self._copy)
        e.bind("<<Copy>>", self._copy)
        e.bind("<Control-v>", self._paste)
        e.bind("<Control-V>", self._paste)
        e.bind("<<Paste>>", self._paste)

    def _paste(self, _=None):
        if not self.cid:
            return "break"
        try:
            raw = self.clipboard_get()
        except tk.TclError:
            return "break"
        if not raw or not raw.strip():
            return "break"

        lines = raw.replace("\r\n", "\n").replace("\r", "\n").split("\n")
        while lines and not lines[0].strip():
            lines.pop(0)
        while lines and not lines[-1].strip():
            lines.pop()
        if not lines:
            return "break"

        if self.editor and self.ed_rc and len(lines) == 1 and "\t" not in lines[0]:
            try:
                if self.editor.selection_present():
                    self.editor.delete(tk.SEL_FIRST, tk.SEL_LAST)
                self.editor.insert(tk.INSERT, lines[0].strip())
            except tk.TclError:
                pass
            return "break"

        if self.ed_rc:
            start_r, start_c = self.ed_rc
        else:
            sel = self.tree.selection()
            start_r = self.iid_map.get(sel[0], -1) if sel else -1
            if start_r < 0:
                start_r = next(
                    (i for i, row in enumerate(self.rows) if not row["n"] and not row["r"]),
                    len(self.rows),
                )
            start_c = self.last_col

        self._kill_ed()

        parsed = []
        for idx, line in enumerate(lines):
            parts = [p.strip() for p in line.split("\t")]
            if idx == 0 and len(parts) >= 2:
                h0, h1 = parts[0].lower(), parts[1].lower()
                if h0 in ("student name", "name", "full name") and any(
                    k in h1 for k in ("reg", "registration", "id", "number", "no")
                ):
                    continue
            parsed.append(parts)

        if not parsed:
            return "break"

        saved_count = 0
        skipped_dups = []
        curr_r = start_r

        for parts in parsed:
            while curr_r >= len(self.rows):
                self.rows.append({"id": None, "n": "", "r": ""})

            if not any(parts):
                curr_r += 1
                continue

            row = self.rows[curr_r]
            if len(parts) >= 2:
                nn, nr = parts[0], parts[1].upper()
            elif start_c == 1:
                nn, nr = row["n"].strip(), parts[0].upper()
            else:
                nn, nr = parts[0], row["r"].strip().upper()

            if not nn and not nr:
                curr_r += 1
                continue

            rk = reg_key(nr)
            if rk and self.db.dup_reg(self.cid, rk, row["id"]):
                skipped_dups.append(nr)
                curr_r += 1
                continue

            try:
                if not row["id"]:
                    row["id"] = self.db.add_student(self.cid, nn, nr)
                else:
                    self.db.upd_student(row["id"], nn, nr)
                row["n"], row["r"] = nn, nr
                saved_count += 1
            except sqlite3.IntegrityError:
                skipped_dups.append(nr)

            curr_r += 1

        if not self.rows or self.rows[-1]["n"] or self.rows[-1]["r"]:
            self.rows.append({"id": None, "n": "", "r": ""})

        self._render()

        if skipped_dups:
            self._msg(
                f"Pasted {saved_count} row(s). Skipped {len(skipped_dups)} duplicate reg(s): {', '.join(skipped_dups[:5])}",
                err=True,
            )
        else:
            self._msg(f"Pasted {saved_count} student row(s) and saved automatically.")
        return "break"

    def _enter(self, _):
        if not self.ed_rc:
            return "break"
        r, c = self.ed_rc
        if not self._save_ed(reopen=True):
            return "break"
        if c == 0:
            self.after(10, lambda: self._edit(r, 1))
        else:
            if r + 1 >= len(self.rows):
                self.rows.append({"id": None, "n": "", "r": ""})
            self._render()
            self.after(10, lambda: self._edit(r + 1, 0))
        return "break"

    def _save_ed(self, reopen=False):
        if not self.editor or not self.ed_rc:
            return True
        r, c = self.ed_rc
        try:
            val = self.editor.get()
        except tk.TclError:
            self._kill_ed()
            return True
        self._kill_ed()
        row = self.rows[r]
        nn = val.strip() if c == 0 else row["n"].strip()
        nr = row["r"].strip().upper() if c == 0 else val.strip().upper()
        if nn == row["n"] and nr == row["r"]:
            return True
        if not nn and not nr:
            if row["id"]:
                self.db.del_student(row["id"])
            row.update({"id": None, "n": "", "r": ""})
            self._render()
            self._msg("Saved automatically.")
            return True
        if reg_key(nr) and self.db.dup_reg(self.cid, reg_key(nr), row["id"]):
            self._msg("REJECTED: This registration number is already used in this class. Enter a different number.", True)
            if not row["id"]:
                row["n"], row["r"] = nn, ""
            self._render()
            if reopen:
                self.after(10, lambda: self._edit(r, 1))
            return False
        try:
            if not row["id"]:
                row["id"] = self.db.add_student(self.cid, nn, nr)
                row["n"], row["r"] = nn, nr
                if self.rows[-1]["n"] or self.rows[-1]["r"]:
                    self.rows.append({"id": None, "n": "", "r": ""})
                self._render()
                self._msg("Student registered.")
            else:
                self.db.upd_student(row["id"], nn, nr)
                row["n"], row["r"] = nn, nr
                self._render()
                self._msg("Saved automatically.")
            return True
        except sqlite3.IntegrityError:
            self._msg("REJECTED: This registration number is already used in this class. Your change was not saved.", True)
            sel = self.lb.curselection()
            if sel:
                (idx,) = sel
                self._select_cls(idx)
            return False

    def _new_cls(self):
        self._save_ed()
        dlg = DarkInputDialog(self, "New Class", "Enter a name for the new class:")
        if not dlg.result or not dlg.result.strip():
            return
        try:
            nid = self.db.add_class(dlg.result.strip())
            self._load_classes(nid)
        except sqlite3.IntegrityError:
            messagebox.showwarning("Duplicate Class", "A class with this name already exists.", parent=self)

    def _ren_cls(self):
        if not self.cid:
            return
        self._save_ed()
        dlg = DarkInputDialog(self, "Rename Class", "Enter a new name for this class:", initial=self.cname)
        if not dlg.result or not dlg.result.strip():
            return
        try:
            self.db.rename_class(self.cid, dlg.result.strip())
            self._load_classes(self.cid)
        except sqlite3.IntegrityError:
            messagebox.showwarning("Duplicate Class", "A class with this name already exists.", parent=self)

    def _del_cls(self):
        if not self.cid:
            return
        self._kill_ed()
        dlg = DarkConfirmDialog(
            self, "Delete Class",
            f"Are you sure you want to delete '{self.cname}' and all of its registered students?",
            confirm_text="Delete Class", danger=True,
        )
        if dlg.confirmed:
            self.db.del_class(self.cid)
            self._load_classes()

    def _get_class_rows(self, cid):
        return [(s["name"] or "", s["reg"] or "") for s in self.db.students(cid)]

    def _exp_cls(self):
        if not self.cid:
            return
        self._save_ed()
        exp = self.base_dir / "Exports"
        exp.mkdir(parents=True, exist_ok=True)
        path = filedialog.asksaveasfilename(
            parent=self, title="Export Class", initialdir=str(exp),
            initialfile=f"{safe_name(self.cname)}.xlsx",
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
        )
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        try:
            title = unique_sheet_title(self.cname, set())
            write_native_xlsx(path, [(title, self._get_class_rows(self.cid))])
            self._msg(f"Exported to: {path}")
            messagebox.showinfo("Export Complete", f"Saved to:\n{path}", parent=self)
        except Exception as e:
            messagebox.showerror("Export Failed", f"Could not export:\n{e}", parent=self)

    def _exp_multi_cls(self):
        if not self.cls_list:
            return
        self._save_ed()
        dlg = ExportClassesDialog(self, self.cls_list, default_cid=self.cid)
        if not dlg.selected:
            return
        exp = self.base_dir / "Exports"
        exp.mkdir(parents=True, exist_ok=True)
        default_name = (
            f"{safe_name(dlg.selected[0][1])}.xlsx"
            if len(dlg.selected) == 1
            else "BAF_Classes_Export.xlsx"
        )
        path = filedialog.asksaveasfilename(
            parent=self, title="Export Selected Classes", initialdir=str(exp),
            initialfile=default_name, defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        try:
            used_titles = set()
            sheets = [
                (unique_sheet_title(cname, used_titles), self._get_class_rows(cid))
                for cid, cname in dlg.selected
            ]
            write_native_xlsx(path, sheets)
            count = len(dlg.selected)
            self._msg(f"Exported {count} class(es) to: {path}")
            messagebox.showinfo("Export Complete", f"Exported {count} class(es) to:\n{path}", parent=self)
        except Exception as e:
            messagebox.showerror("Export Failed", f"Could not export:\n{e}", parent=self)

    def _build_exe(self):
        self._save_ed()
        self._msg("Building --windowed EXE... please wait.")
        self.update_idletasks()
        ok, info = build_windowed_exe()
        if ok:
            self._msg(f"EXE built: {info}")
            messagebox.showinfo("Build Complete", f"Windowed EXE created at:\n{info}", parent=self)
        else:
            self._msg("EXE build failed.", True)
            messagebox.showerror("Build Failed", info, parent=self)

    def _close(self):
        try:
            self._save_ed()
        except Exception:
            pass
        finally:
            try:
                self.db.conn.close()
            except Exception:
                pass
            self.destroy()

def build_windowed_exe():
    script = Path(__file__).resolve()
    py_exe = Path(sys.executable)
    if py_exe.name.lower() == "pythonw.exe":
        py_exe = py_exe.with_name("python.exe")
    cmd = [
        str(py_exe), "-m", "PyInstaller",
        "--noconfirm", "--onefile", "--windowed",
        "--name", "BAF_Register",
        "--distpath", str(script.parent),
        str(script),
    ]
    res = subprocess.run(cmd, capture_output=True, text=True)
    if res.returncode == 0:
        return True, str(script.parent / "BAF_Register.exe")
    return False, (res.stderr or res.stdout or "Make sure pyinstaller is installed (pip install pyinstaller).")

if __name__ == "__main__":
    if "--windowed" in sys.argv and not getattr(sys, "frozen", False):
        ok, msg = build_windowed_exe()
        print("SUCCESS:" if ok else "ERROR:", msg)
        sys.exit(0 if ok else 1)

    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w")

    base = get_data_dir()
    app = App(DB(base / "baf_student_register.db"), base)
    app.mainloop()
