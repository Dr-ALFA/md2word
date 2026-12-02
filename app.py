"""واجهة سطح المكتب: محوّل Markdown إلى Word."""
import ctypes
import json
import os
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, font as tkfont, messagebox, ttk

from converter import DIRECTIONS, THEMES, Converter

try:  # السحب والإفلات (اختياري)
    from tkinterdnd2 import DND_FILES, TkinterDnD
    BaseTk = TkinterDnD.Tk
except Exception:  # pragma: no cover
    DND_FILES = None
    BaseTk = tk.Tk

try:  # وضوح الخطوط على الشاشات عالية الدقة
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass

APP_NAME = "MD2Word"
SETTINGS = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), APP_NAME,
                        "settings.json")
MD_EXT = (".md", ".markdown", ".txt")

PREFERRED_FONTS = ["Sakkal Majalla", "Simplified Arabic", "Traditional Arabic", "Arial",
                   "Tahoma", "Calibri", "Times New Roman", "Segoe UI", "Cairo", "Amiri",
                   "Noto Naskh Arabic", "Dubai", "Arabic Typesetting"]

# ألوان الواجهة
BG = "#F3F5F9"
CARD = "#FFFFFF"
BORDER = "#E2E6ED"
TEXT = "#1F2633"
MUTED = "#6B7385"
UI = "Segoe UI"


_RLE, _PDF = chr(0x202B), chr(0x202C)


def R(text):
    """يضبط ترتيب النص العربي المختلط بالإنجليزي في عناصر Tk (التي تعرض من اليسار لليمين)."""
    return _RLE + text + _PDF if text and not text.startswith(_RLE) else text


def _short(path, parts=2):
    p = os.path.normpath(path).split(os.sep)
    return path if len(p) <= parts else "…" + os.sep + os.sep.join(p[-parts:])


def _mix(hex_color, other="#FFFFFF", t=0.5):
    a = [int(hex_color.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(other.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    return "#%02X%02X%02X" % tuple(round(x + (y - x) * t) for x, y in zip(a, b))


def _size(n):
    return "%.0f B" % n if n < 1024 else "%.1f KB" % (n / 1024) if n < 1024 ** 2 \
        else "%.1f MB" % (n / 1024 ** 2)


class CheckBox(tk.Frame):
    """مربع اختيار بتصميم مسطّح."""

    def __init__(self, master, text, variable, scale=1.0):
        super().__init__(master, bg=CARD, cursor="hand2")
        self.var, self.accent = variable, "#2E74B5"
        n = round(18 * scale)
        self.n = n
        self.box = tk.Canvas(self, width=n, height=n, bg=CARD, highlightthickness=0)
        self.box.pack(side="right", padx=(6, 0))
        self.lbl = tk.Label(self, text=R(text), bg=CARD, fg=TEXT, font=(UI, 10))
        self.lbl.pack(side="right")
        for w in (self, self.box, self.lbl):
            w.bind("<Button-1>", self._toggle)
        self.draw()

    def _toggle(self, _=None):
        self.var.set(not self.var.get())
        self.draw()

    def set_accent(self, color):
        self.accent = color
        self.draw()

    def draw(self):
        c, n = self.box, self.n
        c.delete("all")
        if self.var.get():
            c.create_rectangle(1, 1, n - 1, n - 1, fill=self.accent, outline=self.accent)
            c.create_line(n * .22, n * .52, n * .43, n * .72, n * .78, n * .3, fill="#FFFFFF",
                          width=max(2, n // 8), capstyle="round", joinstyle="round")
        else:
            c.create_rectangle(1, 1, n - 1, n - 1, fill=CARD, outline="#AEB5C2",
                               width=max(1, n // 12))


class FlatButton(tk.Label):
    """زر مسطّح بتأثير مرور الفأرة."""

    def __init__(self, master, text, command, bg, fg="#FFFFFF", hover=None, font=None,
                 padx=14, pady=7):
        super().__init__(master, text=R(text), bg=bg, fg=fg, cursor="hand2", padx=padx,
                         pady=pady, font=font or (UI, 10))
        self.command, self.enabled = command, True
        self.set_colors(bg, fg, hover)
        self.bind("<Enter>", lambda e: self.enabled and self.config(bg=self.hover))
        self.bind("<Leave>", lambda e: self.config(bg=self.base))
        self.bind("<Button-1>", lambda e: self.enabled and self.command())

    def set_colors(self, bg, fg=None, hover=None):
        self.base, self.hover = bg, hover or _mix(bg, "#000000", 0.12)
        self.config(bg=bg, fg=fg or self.cget("fg"))

    def set_enabled(self, on):
        self.enabled = on
        self.config(cursor="hand2" if on else "arrow",
                    fg=self.cget("fg") if on else "#E6E6E6")


class Card(tk.Frame):
    def __init__(self, master, title, icon=""):
        super().__init__(master, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        head = tk.Frame(self, bg=CARD)
        head.pack(fill="x", padx=16, pady=(12, 6))
        tk.Label(head, text=R((icon + "  " if icon else "") + title), bg=CARD, fg=TEXT,
                 font=(UI, 11, "bold")).pack(side="right")
        self.head = head
        self.body = tk.Frame(self, bg=CARD)
        self.body.pack(fill="both", expand=True, padx=16, pady=(0, 14))


class App(BaseTk):
    def __init__(self, initial_files=()):
        super().__init__()
        self.title("محوّل Markdown إلى Word")
        self.configure(bg=BG)
        self.k = max(1.0, self.winfo_fpixels("1i") / 96)  # معامل تكبير الشاشة
        self.geometry("%dx%d" % (760 * self.k, 740 * self.k))
        self.minsize(int(680 * self.k), int(680 * self.k))
        self.files = []
        self.settings = self._load_settings()
        self.theme_name = self.settings.get("theme") if self.settings.get("theme") in THEMES \
            else next(iter(THEMES))

        self._init_styles()
        self._build_header()
        main = tk.Frame(self, bg=BG)
        main.pack(fill="both", expand=True, padx=18, pady=(14, 0))
        self._build_files(main)
        self._build_options(main)
        self._build_output(main)
        self._build_footer()
        self._apply_theme()
        self._refresh_files()

        for f in initial_files:
            self._add(f)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------ الأنماط
    def _init_styles(self):
        st = ttk.Style(self)
        st.theme_use("clam")
        st.configure(".", font=(UI, 10), background=CARD, foreground=TEXT)
        st.configure("Treeview", rowheight=int(30 * self.k), borderwidth=0, background=CARD,
                     fieldbackground=CARD, font=(UI, 10))
        st.configure("Treeview.Heading", font=(UI, 9, "bold"), background="#F7F8FB",
                     foreground=MUTED, borderwidth=0, relief="flat", padding=6)
        st.map("Treeview.Heading", background=[("active", "#EEF1F6")])
        st.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        st.configure("TCombobox", padding=5, arrowsize=int(12 * self.k), fieldbackground=CARD,
                     bordercolor=BORDER, lightcolor=CARD, darkcolor=CARD, background="#F7F8FB")
        st.map("TCombobox", fieldbackground=[("readonly", CARD)],
               selectbackground=[("readonly", CARD)], selectforeground=[("readonly", TEXT)])
        st.configure("TEntry", padding=5)
        st.layout("Slim.Vertical.TScrollbar", [("Vertical.Scrollbar.trough", {
            "sticky": "ns", "children": [("Vertical.Scrollbar.thumb",
                                          {"expand": "1", "sticky": "nswe"})]})])
        st.configure("Slim.Vertical.TScrollbar", background="#C9CED8", troughcolor=CARD,
                     borderwidth=0, relief="flat", width=int(8 * self.k))

    # ------------------------------------------------ الترويسة
    def _build_header(self):
        self.header = tk.Frame(self, height=int(96 * self.k))
        self.header.pack(fill="x")
        self.header.pack_propagate(False)
        inner = tk.Frame(self.header)
        inner.pack(side="right", padx=24, pady=16)
        self.h_title = tk.Label(inner, text=R("محوّل Markdown إلى Word"), fg="#FFFFFF",
                                font=(UI, 18, "bold"))
        self.h_title.pack(anchor="e")
        self.h_sub = tk.Label(inner, text=R("حوّل ملفاتك إلى مستندات Word منسّقة وجاهزة، "
                              "مع دعم كامل للعربية"), font=(UI, 10))
        self.h_sub.pack(anchor="e")
        self.h_badge = tk.Label(self.header, text="MD → DOCX", font=("Consolas", 13, "bold"),
                                padx=12, pady=6)
        self.h_badge.pack(side="left", padx=24)
        self.header_parts = [self.header, inner, self.h_title, self.h_sub]

    # ------------------------------------------------ الملفات
    def _build_files(self, parent):
        card = Card(parent, "الملفات", "📄")
        card.pack(fill="both", expand=True)
        self.count_lbl = tk.Label(card.head, bg=CARD, fg=MUTED, font=(UI, 9))
        self.count_lbl.pack(side="right", padx=8)
        self.clear_btn = FlatButton(card.head, "مسح الكل", self.clear, bg=CARD, fg=MUTED,
                                    hover="#F1F3F7", font=(UI, 9), padx=8, pady=3)
        self.clear_btn.pack(side="left")
        self.remove_btn = FlatButton(card.head, "إزالة المحدد", self.remove_selected, bg=CARD,
                                     fg=MUTED, hover="#F1F3F7", font=(UI, 9), padx=8, pady=3)
        self.remove_btn.pack(side="left")
        self.add_btn = FlatButton(card.head, "＋ إضافة ملفات", self.add_files, bg="#000000",
                                  font=(UI, 9, "bold"), padx=10, pady=3)
        self.add_btn.pack(side="left", padx=(0, 6))

        box = tk.Frame(card.body, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        box.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(box, columns=("size", "folder", "name"), show="headings",
                                 height=6, selectmode="extended")
        self.tree.heading("name", text=R("اسم الملف"), anchor="e")
        self.tree.heading("folder", text=R("المجلد"), anchor="e")
        self.tree.heading("size", text=R("الحجم"), anchor="center")
        k = self.k
        self.tree.column("name", anchor="e", width=int(220 * k))
        self.tree.column("folder", anchor="e", width=int(260 * k))
        self.tree.column("size", anchor="center", width=int(80 * k), stretch=False)
        self.tree.tag_configure("odd", background="#FAFBFD")
        sb = ttk.Scrollbar(box, orient="vertical", command=self.tree.yview,
                           style="Slim.Vertical.TScrollbar")

        def autohide(lo, hi):  # يظهر شريط التمرير عند الحاجة فقط
            if float(lo) <= 0 and float(hi) >= 1:
                sb.pack_forget()
            elif not sb.winfo_ismapped():
                sb.pack(side="left", fill="y", before=self.tree)
            sb.set(lo, hi)
        self.tree.configure(yscrollcommand=autohide)
        self.tree.pack(side="right", fill="both", expand=True)
        self.tree.bind("<Delete>", lambda e: self.remove_selected())

        # منطقة الإفلات عند عدم وجود ملفات
        self.drop = tk.Frame(box, bg="#FAFBFD", cursor="hand2")
        self.drop_icon = tk.Label(self.drop, text="⬇", font=(UI, 26), bg="#FAFBFD")
        self.drop_icon.pack(pady=(26, 2))
        msg = "اسحب ملفات Markdown وأفلتها هنا" if DND_FILES else "لا توجد ملفات بعد"
        tk.Label(self.drop, text=msg, font=(UI, 11, "bold"), bg="#FAFBFD", fg=TEXT).pack()
        tk.Label(self.drop, text=R("أو اضغط هنا لاختيارها من جهازك"), font=(UI, 9),
                 bg="#FAFBFD", fg=MUTED).pack(pady=(2, 20))
        for w in [self.drop] + list(self.drop.winfo_children()):
            w.bind("<Button-1>", lambda e: self.add_files())

        if DND_FILES:
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self._on_drop)

    # ------------------------------------------------ الخيارات
    def _build_options(self, parent):
        card = Card(parent, "التنسيق", "🎨")
        card.pack(fill="x", pady=12)
        b = card.body

        # القوالب كأزرار ألوان
        tk.Label(b, text=R("القالب"), bg=CARD, fg=MUTED, font=(UI, 9)).pack(anchor="e")
        chips = tk.Frame(b, bg=CARD)
        chips.pack(fill="x", pady=(4, 12))
        self.chips = {}
        for name, th in THEMES.items():
            chip = tk.Frame(chips, bg=CARD, highlightthickness=2, cursor="hand2")
            chip.pack(side="right", padx=(0, 8))
            n = int(18 * self.k)
            dot = tk.Canvas(chip, width=n, height=n, bg=CARD, highlightthickness=0)
            dot.create_oval(1, 1, n - 1, n - 1, fill="#" + th["heading"], outline="")
            dot.pack(side="right", padx=(8, 4), pady=6)
            lbl = tk.Label(chip, text=R(name), bg=CARD, fg=TEXT, font=(UI, 9))
            lbl.pack(side="right", padx=(0, 10))
            for w in (chip, dot, lbl):
                w.bind("<Button-1>", lambda e, n=name: self._select_theme(n))
            self.chips[name] = chip

        grid = tk.Frame(b, bg=CARD)
        grid.pack(fill="x")
        for c in range(3):
            grid.columnconfigure(c, weight=1, uniform="opt")

        available = set(tkfont.families(self))
        fonts = [f for f in PREFERRED_FONTS if f in available] or ["Arial"]
        s = self.settings
        self.font_var = tk.StringVar(value=s.get("font", fonts[0]))
        self.size_var = tk.StringVar(value=s.get("size", "14"))
        self.dir_var = tk.StringVar(value=s.get("direction", DIRECTIONS[0]))
        self.justify_var = tk.BooleanVar(value=s.get("justify", True))
        self.pages_var = tk.BooleanVar(value=s.get("pages", True))
        self.open_var = tk.BooleanVar(value=s.get("open", True))

        def field(col, label, widget_factory):
            f = tk.Frame(grid, bg=CARD)
            f.grid(row=0, column=col, sticky="ew", padx=(8 if col else 0, 0))
            tk.Label(f, text=label, bg=CARD, fg=MUTED, font=(UI, 9)).pack(anchor="e")
            widget_factory(f).pack(fill="x", pady=(4, 0))

        field(2, "الخط", lambda f: ttk.Combobox(f, textvariable=self.font_var, values=fonts,
                                                 justify="right"))
        field(1, "الحجم", lambda f: ttk.Combobox(
            f, textvariable=self.size_var, justify="right",
            values=["11", "12", "13", "14", "15", "16", "18"]))
        field(0, "اتجاه النص", lambda f: ttk.Combobox(
            f, textvariable=self.dir_var, state="readonly", values=DIRECTIONS, justify="right"))

        checks = tk.Frame(b, bg=CARD)
        checks.pack(fill="x", pady=(14, 0))
        self.checks = []
        for text, var in (("محاذاة الطرفين", self.justify_var),
                          ("ترقيم الصفحات", self.pages_var),
                          ("فتح الملف بعد التحويل", self.open_var)):
            cb = CheckBox(checks, text, var, self.k)
            cb.pack(side="right", padx=(0, 22))
            self.checks.append(cb)

    # ------------------------------------------------ الحفظ
    def _build_output(self, parent):
        card = Card(parent, "مكان الحفظ", "📁")
        card.pack(fill="x")
        b = card.body
        self.out_var = tk.StringVar(value=self.settings.get("out", ""))
        self.out_lbl = tk.Label(b, bg="#F7F8FB", fg=TEXT, anchor="e", padx=10, pady=7,
                                font=(UI, 9), highlightthickness=1,
                                highlightbackground=BORDER)
        self.out_lbl.pack(side="right", fill="x", expand=True)
        FlatButton(b, "تغيير…", self.choose_out, bg="#EEF1F6", fg=TEXT, font=(UI, 9),
                   padx=12).pack(side="left", padx=(8, 0))
        self.reset_out = FlatButton(b, "نفس المجلد", lambda: self._set_out(""), bg=CARD,
                                    fg=MUTED, hover="#F1F3F7", font=(UI, 9), padx=8)
        self.reset_out.pack(side="left")
        self._set_out(self.out_var.get())

    # ------------------------------------------------ أسفل النافذة
    def _build_footer(self):
        foot = tk.Frame(self, bg=BG)
        foot.pack(fill="x", padx=18, pady=16)
        self.convert_btn = FlatButton(foot, "تحويل إلى Word", self.start, bg="#000000",
                                      font=(UI, 12, "bold"), pady=11)
        self.convert_btn.pack(fill="x")
        self.progress_bg = tk.Frame(foot, bg="#E3E7EE", height=int(4 * self.k))
        self.progress_bg.pack(fill="x", pady=(10, 0))
        self.progress_bar = tk.Frame(self.progress_bg)
        self.progress_bar.place(x=0, y=0, relheight=1, relwidth=0)
        self.status = tk.Label(foot, text=R("جاهز"), bg=BG, fg=MUTED, anchor="e", font=(UI, 9))
        self.status.pack(fill="x", pady=(6, 0))

    # ------------------------------------------------ القالب
    def _select_theme(self, name):
        self.theme_name = name
        self._apply_theme()

    def _apply_theme(self):
        th = THEMES[self.theme_name]
        main, accent = "#" + th["heading"], "#" + th["accent"]
        for w in self.header_parts:
            w.config(bg=main)
        self.h_sub.config(fg=_mix(main, "#FFFFFF", 0.75))
        self.h_badge.config(bg=_mix(main, "#FFFFFF", 0.15), fg="#FFFFFF")
        self.convert_btn.set_colors(main)
        self.add_btn.set_colors(accent)
        self.progress_bar.config(bg=accent)
        self.drop_icon.config(fg=accent)
        for name, chip in self.chips.items():
            sel = name == self.theme_name
            chip.config(highlightbackground=accent if sel else BORDER,
                        highlightcolor=accent if sel else BORDER)
        st = ttk.Style(self)
        st.map("Treeview", background=[("selected", _mix(accent, "#FFFFFF", 0.82))],
               foreground=[("selected", TEXT)])
        for cb in self.checks:
            cb.set_accent(accent)

    # ------------------------------------------------ الملفات
    def _add(self, path):
        path = os.path.abspath(path)
        if os.path.isdir(path):
            for n in sorted(os.listdir(path)):
                if n.lower().endswith(MD_EXT):
                    self._add(os.path.join(path, n))
            return
        if path not in self.files and os.path.isfile(path):
            self.files.append(path)
            self._refresh_files()

    def _refresh_files(self):
        self.tree.delete(*self.tree.get_children())
        for i, p in enumerate(self.files):
            self.tree.insert("", "end", iid=str(i), tags=("odd",) if i % 2 else (),
                             values=(_size(os.path.getsize(p)), _short(os.path.dirname(p)),
                                     os.path.basename(p)))
        n = len(self.files)
        self.count_lbl.config(text="(%d)" % n if n else "")
        if n:
            self.drop.place_forget()
        else:
            self.drop.place(relx=0, rely=0, relwidth=1, relheight=1)

    def _on_drop(self, event):
        for p in self.tk.splitlist(event.data):
            if os.path.isdir(p) or p.lower().endswith(MD_EXT):
                self._add(p)

    def add_files(self):
        paths = filedialog.askopenfilenames(
            title="اختر ملفات Markdown",
            filetypes=[("Markdown", "*.md *.markdown *.txt"), ("كل الملفات", "*.*")])
        for p in paths:
            self._add(p)

    def remove_selected(self):
        sel = {int(i) for i in self.tree.selection()}
        self.files = [f for i, f in enumerate(self.files) if i not in sel]
        self._refresh_files()

    def clear(self):
        self.files.clear()
        self._refresh_files()

    def _set_out(self, d):
        self.out_var.set(d)
        self.out_lbl.config(text=d or R("نفس مجلد كل ملف"),
                            fg=TEXT if d else MUTED)

    def choose_out(self):
        d = filedialog.askdirectory(title="اختر مجلد الحفظ")
        if d:
            self._set_out(d)

    # ------------------------------------------------ التحويل
    def _set_status(self, text, color=MUTED):
        self.status.config(text=R(text), fg=color)

    def start(self):
        if not self.files:
            self.add_files()
            return
        try:
            size = float(self.size_var.get())
        except ValueError:
            messagebox.showerror("خطأ", "حجم الخط غير صالح.")
            return
        conv = Converter(font=self.font_var.get().strip() or "Arial", size=size,
                         theme=self.theme_name, direction=self.dir_var.get(),
                         justify=self.justify_var.get(), page_numbers=self.pages_var.get())
        self.convert_btn.set_enabled(False)
        self.convert_btn.config(text=R("جارٍ التحويل…"))
        self.progress_bar.place(relwidth=0)
        threading.Thread(target=self._run, args=(conv, list(self.files)), daemon=True).start()

    def _run(self, conv, files):
        done, errors = [], []
        for i, src in enumerate(files, 1):
            self.after(0, self._set_status, "جارٍ تحويل: " + os.path.basename(src))
            out_dir = self.out_var.get().strip() or os.path.dirname(src)
            dst = os.path.join(out_dir, os.path.splitext(os.path.basename(src))[0] + ".docx")
            try:
                conv.convert(src, dst)
                done.append(dst)
            except PermissionError:
                errors.append("%s: الملف مفتوح في Word، أغلقه ثم أعد المحاولة."
                              % os.path.basename(dst))
            except Exception as e:
                errors.append("%s: %s" % (os.path.basename(src), e))
            self.after(0, lambda v=i / len(files): self.progress_bar.place(relwidth=v))
        self.after(0, self._finish, done, errors)

    def _finish(self, done, errors):
        self.convert_btn.set_enabled(True)
        self.convert_btn.config(text=R("تحويل إلى Word"), fg="#FFFFFF")
        if errors:
            self._set_status("تم تحويل %d، وفشل %d" % (len(done), len(errors)), "#B42318")
            messagebox.showerror("أخطاء", "\n".join(errors))
        else:
            self._set_status("✓ تم تحويل %d ملف بنجاح" % len(done), "#137333")
        if done and self.open_var.get():
            if len(done) == 1:
                os.startfile(done[0])
            else:
                subprocess.Popen(["explorer", os.path.dirname(done[0])])

    # ------------------------------------------------ الإعدادات
    def _load_settings(self):
        try:
            with open(SETTINGS, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    def _on_close(self):
        data = {"theme": self.theme_name, "font": self.font_var.get(),
                "size": self.size_var.get(), "direction": self.dir_var.get(),
                "justify": self.justify_var.get(), "pages": self.pages_var.get(),
                "open": self.open_var.get(), "out": self.out_var.get()}
        try:
            os.makedirs(os.path.dirname(SETTINGS), exist_ok=True)
            with open(SETTINGS, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=1)
        except Exception:
            pass
        self.destroy()


if __name__ == "__main__":
    App(sys.argv[1:]).mainloop()
