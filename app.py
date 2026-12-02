"""واجهة سطح المكتب: محوّل Markdown إلى Word."""
import os
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, font as tkfont, messagebox, ttk

from converter import DIRECTIONS, THEMES, Converter

PREFERRED_FONTS = ["Sakkal Majalla", "Simplified Arabic", "Traditional Arabic", "Arial",
                   "Tahoma", "Calibri", "Times New Roman", "Segoe UI", "Cairo", "Amiri",
                   "Noto Naskh Arabic", "Dubai", "Arabic Typesetting"]


class App(tk.Tk):
    def __init__(self, initial_files=()):
        super().__init__()
        self.title("محوّل Markdown إلى Word")
        self.geometry("640x560")
        self.minsize(560, 500)
        self.files = []
        self.ui_font = ("Segoe UI", 10)
        self.option_add("*Font", self.ui_font)

        style = ttk.Style(self)
        if "vista" in style.theme_names():
            style.theme_use("vista")
        style.configure("Big.TButton", font=("Segoe UI", 12, "bold"), padding=8)

        root = ttk.Frame(self, padding=14)
        root.pack(fill="both", expand=True)

        # ---------------- الملفات
        files_box = ttk.LabelFrame(root, text="  ملفات Markdown  ", labelanchor="ne", padding=8)
        files_box.pack(fill="both", expand=True)

        btns = ttk.Frame(files_box)
        btns.pack(side="right", fill="y", padx=(8, 0))
        ttk.Button(btns, text="إضافة ملفات…", command=self.add_files).pack(fill="x", pady=2)
        ttk.Button(btns, text="إزالة المحدد", command=self.remove_selected).pack(fill="x", pady=2)
        ttk.Button(btns, text="مسح الكل", command=self.clear).pack(fill="x", pady=2)

        self.listbox = tk.Listbox(files_box, selectmode="extended", height=8,
                                  justify="right", activestyle="none")
        sb = ttk.Scrollbar(files_box, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        self.listbox.pack(side="right", fill="both", expand=True)
        sb.pack(side="left", fill="y")

        # ---------------- الخيارات
        opts = ttk.LabelFrame(root, text="  التنسيق  ", labelanchor="ne", padding=8)
        opts.pack(fill="x", pady=10)
        for c in (1, 3):
            opts.columnconfigure(c, weight=1)

        available = set(tkfont.families(self))
        fonts = [f for f in PREFERRED_FONTS if f in available] or ["Arial"]

        self.font_var = tk.StringVar(value=fonts[0])
        self.size_var = tk.StringVar(value="14")
        self.theme_var = tk.StringVar(value=next(iter(THEMES)))
        self.dir_var = tk.StringVar(value=DIRECTIONS[0])
        self.justify_var = tk.BooleanVar(value=True)
        self.pages_var = tk.BooleanVar(value=True)
        self.open_var = tk.BooleanVar(value=True)

        def row(r, col, label, widget):
            ttk.Label(opts, text=label).grid(row=r, column=col + 1, sticky="e", padx=4, pady=4)
            widget.grid(row=r, column=col, sticky="ew", padx=4, pady=4)

        row(0, 2, "الخط:", ttk.Combobox(opts, textvariable=self.font_var, values=fonts,
                                         justify="right"))
        row(0, 0, "الحجم:", ttk.Combobox(opts, textvariable=self.size_var, width=6,
                                          values=["11", "12", "13", "14", "15", "16", "18"],
                                          justify="right"))
        row(1, 2, "القالب:", ttk.Combobox(opts, textvariable=self.theme_var, state="readonly",
                                           values=list(THEMES), justify="right"))
        row(1, 0, "الاتجاه:", ttk.Combobox(opts, textvariable=self.dir_var, state="readonly",
                                            values=DIRECTIONS, justify="right"))

        checks = ttk.Frame(opts)
        checks.grid(row=2, column=0, columnspan=4, sticky="e", pady=(6, 0))
        for text, var in (("ضبط النص (محاذاة الطرفين)", self.justify_var),
                          ("ترقيم الصفحات", self.pages_var),
                          ("فتح الملف بعد التحويل", self.open_var)):
            ttk.Checkbutton(checks, text=text, variable=var).pack(side="right", padx=8)

        # ---------------- مجلد الحفظ
        out = ttk.LabelFrame(root, text="  مكان الحفظ  ", labelanchor="ne", padding=8)
        out.pack(fill="x")
        self.out_var = tk.StringVar(value="")
        ttk.Button(out, text="اختيار…", command=self.choose_out).pack(side="left")
        ttk.Entry(out, textvariable=self.out_var, justify="right").pack(
            side="left", fill="x", expand=True, padx=6)
        ttk.Label(out, text="(فارغ = نفس مجلد الملف)").pack(side="right")

        # ---------------- التحويل
        self.convert_btn = ttk.Button(root, text="تحويل إلى Word", style="Big.TButton",
                                      command=self.start)
        self.convert_btn.pack(fill="x", pady=(12, 4))
        self.progress = ttk.Progressbar(root, mode="determinate")
        self.progress.pack(fill="x")
        self.status = ttk.Label(root, text="أضف ملفات .md للبدء", anchor="e")
        self.status.pack(fill="x", pady=(4, 0))

        for f in initial_files:
            self._add(f)

    # ------------------------------------------------ أحداث
    def _add(self, path):
        path = os.path.abspath(path)
        if path not in self.files and os.path.isfile(path):
            self.files.append(path)
            self.listbox.insert("end", os.path.basename(path))
            self.status.config(text="عدد الملفات: %d" % len(self.files))

    def add_files(self):
        paths = filedialog.askopenfilenames(
            title="اختر ملفات Markdown",
            filetypes=[("Markdown", "*.md *.markdown *.txt"), ("كل الملفات", "*.*")])
        for p in paths:
            self._add(p)

    def remove_selected(self):
        for i in reversed(self.listbox.curselection()):
            self.listbox.delete(i)
            del self.files[i]

    def clear(self):
        self.listbox.delete(0, "end")
        self.files.clear()

    def choose_out(self):
        d = filedialog.askdirectory(title="اختر مجلد الحفظ")
        if d:
            self.out_var.set(d)

    def start(self):
        if not self.files:
            messagebox.showwarning("تنبيه", "أضف ملف Markdown واحداً على الأقل.")
            return
        try:
            size = float(self.size_var.get())
        except ValueError:
            messagebox.showerror("خطأ", "حجم الخط غير صالح.")
            return
        conv = Converter(font=self.font_var.get().strip() or "Arial", size=size,
                         theme=self.theme_var.get(), direction=self.dir_var.get(),
                         justify=self.justify_var.get(), page_numbers=self.pages_var.get())
        self.convert_btn.config(state="disabled")
        self.progress.config(maximum=len(self.files), value=0)
        threading.Thread(target=self._run, args=(conv, list(self.files)), daemon=True).start()

    def _run(self, conv, files):
        done, errors = [], []
        for i, src in enumerate(files, 1):
            self.after(0, self.status.config, {"text": "جارٍ تحويل: " + os.path.basename(src)})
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
            self.after(0, self.progress.config, {"value": i})
        self.after(0, self._finish, done, errors)

    def _finish(self, done, errors):
        self.convert_btn.config(state="normal")
        self.status.config(text="تم تحويل %d ملف" % len(done))
        if errors:
            messagebox.showerror("أخطاء", "\n".join(errors))
        if done and self.open_var.get():
            if len(done) == 1:
                os.startfile(done[0])
            else:
                subprocess.Popen(["explorer", os.path.dirname(done[0])])
        elif done and not errors:
            messagebox.showinfo("تم", "تم التحويل بنجاح:\n" + "\n".join(done))


if __name__ == "__main__":
    App(sys.argv[1:]).mainloop()
