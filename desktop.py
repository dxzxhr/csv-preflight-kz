"""Bilingual desktop application for CSV Preflight KZ."""
import tkinter as tk
from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import openpyxl
import crm

LABELS = {
    "open": ("Открыть файл", "Open file"), "sheet": ("Лист Excel", "Excel sheet"),
    "sep": ("Разделитель", "Separator"), "encoding": ("Кодировка", "Encoding"),
    "key": ("Уникальный номер", "Unique record key"), "id": ("ИИН / БИН", "IIN / BIN"),
    "sum": ("Сумма", "Amount"), "run": ("Проверить", "Validate"),
    "report": ("Отчёт JSON", "JSON report"), "export": ("Выгрузить CSV", "Export CSV"),
    "line": ("Строка", "Line"), "code": ("Проблема", "Problem"),
    "first": ("Первая строка", "First line"),
    "intro": ("Выберите CSV или XLSX с заголовками в первой строке.",
              "Select a CSV or XLSX with headers in the first row."),
    "ready": ("Проверьте выбор колонок. Для нескольких дел на клиента выберите номер дела.",
              "Check column mapping. For multiple cases per customer, use a case number."),
    "busy": ("Обработка…", "Working…"),
    "stats": ("Записей {}   ·   Ошибок {}   ·   {}", "Records {}   ·   Issues {}   ·   {}"),
    "ok": ("Готово к выгрузке", "Ready to export"), "bad": ("Выгрузка заблокирована", "Export blocked"),
    "saved": ("Файл сохранён", "File saved"),
    "read": ("Проверьте файл, кодировку, разделитель и уникальность заголовков.",
             "Check the file, encoding, delimiter and header uniqueness."),
    "map": ("Выберите все поля. Для суммы нужна отдельная колонка.",
            "Map all fields. Amount requires its own column."),
    "write": ("Выберите новое имя файла и доступную папку.", "Choose a new filename in a writable folder."),
    "width": ("Неверное количество полей", "Wrong column count"),
    "cell": ("Формула, ошибка или неподходящий тип ячейки", "Formula, error or unsupported cell type"),
    "identity": ("ИИН / БИН — формат или контрольная цифра", "IIN / BIN format or check digit"),
    "amount": ("Неверная сумма", "Invalid amount"), "duplicate": ("Повтор номера", "Duplicate key"),
    "conflict": ("Один номер, разные реквизиты или суммы", "Same key, conflicting ID or amount"),
    "empty": ("Нет записей", "No records"), "invalid": ("Недопустимый номер", "Invalid key"),
    "limit": ("Показаны первые 1 000 ошибок. Полный список в JSON.", "First 1,000 issues shown. See JSON for all."),
    "note": ("Локальная проверка  /  Исходный файл остаётся без изменений",
             "Offline validation  /  Original file stays unchanged"),
}
ALIASES = {"key": ["ун", "record_id", "case_id", "номер дела"],
           "id": ["иин/бин", "иин", "бин", "iin_bin", "iin", "bin", "id"],
           "sum": ["сумма", "amount", "сумма платежа"]}


def inspect_file(path, options):
    sheets = []
    if path.suffix.lower() == ".xlsx":
        with closing(openpyxl.load_workbook(path, read_only=True, keep_links=False)) as book:
            sheets = [s.title for s in book.worksheets]
        options["sheet"] = options["sheet"] or sheets[0]
    with closing(crm.rows(path, **options)) as source:
        try:
            return sheets, crm.header(source)
        except ValueError:
            return sheets, []


def validate(path, options, names, mapping):
    with closing(crm.rows(path, **options)) as source:
        if crm.header(source) != names:
            raise ValueError
        return crm.check(source, names, *mapping, excel=path.suffix.lower() == ".xlsx")


class App:
    def __init__(self, root):
        self.root = root
        self.pool = ThreadPoolExecutor(max_workers=1)
        self.lang = 0
        self.path = self.result = None
        self.names = []
        self.status = "intro"
        self.busy = False
        root.title("CSV Preflight KZ   /   0.2.0")
        root.geometry("940x640")
        root.minsize(790, 540)
        root.configure(bg="#f2f5f9")
        style = ttk.Style()
        style.theme_use("clam")
        style.configure(".", font=("Segoe UI", 10), background="#f2f5f9", foreground="#193249")
        style.configure("TButton", padding=(14, 8), borderwidth=0, background="#dce6ef")
        style.configure("Go.TButton", background="#056b60", foreground="white")
        style.map("Go.TButton", background=[("disabled", "#dce6ef"), ("active", "#04584e")],
                  foreground=[("disabled", "#627383")])
        style.configure("Treeview", rowheight=28, fieldbackground="white", background="white")
        style.configure("Treeview.Heading", padding=6, background="#e2eaf2")
        top = tk.Frame(root, bg="#132d43", padx=24, pady=16)
        top.pack(fill="x")
        tk.Label(top, text="CSV Preflight   /   KZ", bg="#132d43", fg="white",
                 font=("Segoe UI", 17, "bold")).pack(side="left")
        ttk.Button(top, text="RU  /  EN", command=self.switch).pack(side="right")
        body = ttk.Frame(root, padding=(24, 16))
        body.pack(fill="both", expand=True)
        self.labels, self.box, self.buttons = {}, {}, {}
        bar = ttk.Frame(body)
        bar.pack(fill="x")
        self.buttons["open"] = ttk.Button(bar, command=self.choose)
        self.buttons["open"].pack(side="left")
        self.filename = ttk.Label(bar, font=("Segoe UI", 10, "bold"))
        self.filename.pack(side="left", padx=14)
        fields = ttk.Frame(body)
        fields.pack(fill="x", pady=10)
        for i, name in enumerate(("sheet", "sep", "encoding", "key", "id", "sum")):
            col, row = i % 3, i // 3 * 2
            fields.columnconfigure(col, weight=1, uniform="c")
            label = self.labels[name] = ttk.Label(fields)
            label.grid(row=row, column=col, sticky="w", pady=(5, 3))
            box = self.box[name] = ttk.Combobox(fields, state="readonly")
            box.grid(row=row+1, column=col, sticky="ew", padx=(0, 10))
            box.bind("<<ComboboxSelected>>", self.refresh if i < 3 else self.reset)
        for k, vals in (("sep", [";", ",", "Tab"]), ("encoding", ["UTF-8", "Windows-1251"])):
            self.box[k]["values"] = vals
            self.box[k].current(0)
        actions = ttk.Frame(body)
        actions.pack(fill="x", pady=(4, 12))
        for k, cmd in (("run", self.run), ("report", lambda: self.save(False)),
                       ("export", lambda: self.save(True))):
            button = self.buttons[k] = ttk.Button(actions, command=cmd, style="Go.TButton" if k == "run" else "TButton")
            button.pack(side="left", padx=(0, 10))
        self.summary = ttk.Label(body, font=("Segoe UI", 10, "bold"))
        self.summary.pack(anchor="w", pady=(0, 8))
        frame = ttk.Frame(body)
        frame.pack(fill="both", expand=True)
        self.table = ttk.Treeview(frame, columns=("line", "code", "first"), show="headings", height=5)
        for k in ("line", "first"):
            self.table.column(k, width=135, stretch=False, anchor="center")
        self.table.column("code", anchor="w")
        scroll = ttk.Scrollbar(frame, command=self.table.yview)
        self.table.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.table.pack(fill="both", expand=True)
        self.note = ttk.Label(body, foreground="#526879")
        self.note.pack(anchor="w", pady=(8, 0))
        self.draw()

    def t(self, k):
        return LABELS[k][self.lang]

    def switch(self):
        self.lang ^= 1
        self.draw()

    def draw(self):
        for k, w in {**self.labels, **self.buttons}.items():
            w.configure(text=self.t(k))
        for k in ("line", "code", "first"):
            self.table.heading(k, text=self.t(k))
        self.table.delete(*self.table.get_children())
        r = self.result
        text = self.t(self.status)
        if r:
            text = self.t("stats").format(r.total, len(r.issues), self.t("bad" if r.issues else "ok"))
            for i in r.issues[:1000]:
                self.table.insert("", "end", values=(i.line, self.t("invalid" if i.code == "key" else i.code), i.first or ""))
        self.summary.configure(text=text, foreground="#a93225" if (r and r.issues) or self.status == "read" else "#07675e")
        self.note.configure(text=self.t("limit" if r and len(r.issues) > 1000 else "note"))
        excel = self.path and self.path.suffix.lower() == ".xlsx"
        for k, box in self.box.items():
            enabled = excel if k == "sheet" else (not excel if k in ("sep", "encoding") else self.names)
            box.configure(state="readonly" if enabled and not self.busy else "disabled")
        for k, active in {"open": True, "run": self.names, "report": r, "export": r and not r.issues}.items():
            self.buttons[k].configure(state="normal" if active and not self.busy else "disabled")

    def job(self, func, callback, *args):
        self.busy = True
        self.status = "busy"
        self.draw()
        future = self.pool.submit(func, *args)

        def finish():
            if not future.done():
                self.root.after(75, finish)
                return
            self.busy = False
            if future.exception():
                self.status = "read"
            else:
                callback(future.result())
            self.draw()
        finish()

    def choose(self):
        name = filedialog.askopenfilename(filetypes=[("CSV / Excel", "*.csv *.xlsx")])
        if name:
            self.path = Path(name)
            self.filename.configure(text=self.path.name)
            self.box["sheet"].set("")
            self.box["sheet"]["values"] = ()
            self.refresh()

    def options(self):
        return dict(sheet=self.box["sheet"].get(), sep=[";", ",", "\t"][self.box["sep"].current()],
                    encoding=["utf-8-sig", "cp1251"][self.box["encoding"].current()])

    def refresh(self, event=None):
        if not self.path:
            return
        self.result = None
        self.names = []
        for k in ALIASES:
            self.box[k].set("")
        self.job(inspect_file, self.loaded, self.path, self.options())

    def loaded(self, info):
        sheets, self.names = info
        self.box["sheet"]["values"] = sheets
        if sheets and not self.box["sheet"].get():
            self.box["sheet"].current(0)
        for k, aliases in ALIASES.items():
            self.box[k]["values"] = self.names
            matches = [c for c in self.names if c.lower() in aliases]
            if len(matches) == 1:
                self.box[k].set(matches[0])
        self.status = "ready" if self.names else "read"

    def reset(self, event=None):
        self.result = None
        self.status = "ready"
        self.draw()

    def run(self):
        mapping = [self.box[k].get() for k in ALIASES]
        self.result = None
        if not all(mapping) or mapping[2] in mapping[:2]:
            self.status = "map"
            self.draw()
            return
        self.job(validate, self.done, self.path, self.options(), self.names, mapping)

    def done(self, result):
        self.result = result
        self.status = "ready"

    def save(self, export):
        suffix = ".csv" if export else ".json"
        name = filedialog.asksaveasfilename(defaultextension=suffix, confirmoverwrite=False,
                                            initialfile="crm.csv" if export else "report.json")
        if name:
            try:
                (self.result.export if export else self.result.report)(name)
            except (OSError, ValueError):
                messagebox.showerror("CSV Preflight KZ", self.t("write"))
            else:
                messagebox.showinfo("CSV Preflight KZ", self.t("saved"))


if __name__ == "__main__":
    window = tk.Tk()
    App(window)
    window.mainloop()
