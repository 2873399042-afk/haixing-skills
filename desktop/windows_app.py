"""小海星感统教案 Windows 桌面入口。"""
import json
import re
import sys
from pathlib import Path
from types import SimpleNamespace
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from scripts import generate as g


class Window:
    def __init__(self, root):
        self.root = root
        root.title("小海星 · 感统教案")
        root.geometry("780x560")
        root.minsize(620, 500)
        self.plan = self.source = None
        pages = ttk.Notebook(root)
        pages.pack(fill="both", expand=True, padx=16, pady=16)
        new = ttk.Frame(pages, padding=14)
        edit = ttk.Frame(pages, padding=14)
        pages.add(new, text=" 新建教案 ")
        pages.add(edit, text=" 局部重出 ")
        for page in (new, edit):
            page.columnconfigure(1, weight=1)
        self.name = self.entry(new, 0, "学员姓名")
        from datetime import date
        today = date.today()
        self.month = self.entry(new, 1, "计划月份", f"{today.year}年{today.month}月")
        self.teacher = self.entry(new, 2, "康复人员", "殷素素")
        self.site = self.entry(new, 3, "场地", "感统室01")
        ttk.Label(new, text="每行填写一节课的日期和时间，例如  12.8  9:00-10:00").grid(row=4, columnspan=2, sticky="w", pady=8)
        self.schedule = tk.Text(new, height=7, font=("Microsoft YaHei UI", 11))
        self.schedule.grid(row=5, columnspan=2, sticky="nsew")
        new.rowconfigure(5, weight=1)
        self.repeat = tk.BooleanVar()
        for page, row in ((new, 6), (edit, 6)):
            ttk.Checkbutton(page, text="活动不足时允许复用", variable=self.repeat).grid(row=row, columnspan=2, sticky="w", pady=6)
        ttk.Button(new, text="生成 Word 和本地计划…", command=lambda: self.run(self.create)).grid(row=7, columnspan=2, sticky="e")
        self.source_label = ttk.Label(edit, text="请选择之前生成的 .plan.json 文件")
        self.source_label.grid(row=0, column=1, sticky="w", padx=8)
        ttk.Button(edit, text="打开计划…", command=lambda: self.run(self.load)).grid(row=0, column=0)
        self.table = ttk.Treeview(edit, columns=("date", "time", "activities"), show="headings", height=5)
        for key, title, width in (("date", "日期", 60), ("time", "时间", 110), ("activities", "已选活动", 350)):
            self.table.heading(key, text=title)
            self.table.column(key, width=width, stretch=key == "activities")
        self.table.grid(row=1, columnspan=2, sticky="nsew", pady=8)
        edit.rowconfigure(1, weight=1)
        self.table.bind("<<TreeviewSelect>>", self.select)
        self.action = self.entry(edit, 2, "修改项目", "改课时", ["改课时", "补一节课", "替换活动"])
        self.day = self.entry(edit, 3, "课次日期")
        self.time = self.entry(edit, 4, "课程时间")
        catbox = ttk.Frame(edit)
        catbox.grid(row=5, columnspan=2, sticky="ew")
        self.category = self.entry(catbox, 0, "替换类别", g.CATS[0], g.CATS)
        self.activity = self.entry(catbox, 1, "新活动（留空随机）")
        catbox.columnconfigure(1, weight=1)
        ttk.Button(edit, text="另存修订版…", command=lambda: self.run(self.revise)).grid(row=7, columnspan=2, sticky="e")

    def entry(self, page, row, label, default="", choices=None):
        ttk.Label(page, text=label).grid(row=row, column=0, sticky="w", pady=5, padx=(0, 10))
        value = tk.StringVar(value=default)
        widget = (ttk.Combobox(page, textvariable=value, values=choices, state="readonly")
                  if choices else ttk.Entry(page, textvariable=value))
        widget.grid(row=row, column=1, sticky="ew", pady=4)
        return value

    def run(self, action):
        try:
            action()
        except Exception as exc:
            messagebox.showerror("未完成", str(exc), parent=self.root)

    def create(self):
        dates, times = [], []
        for i, line in enumerate(self.schedule.get("1.0", "end").splitlines(), 1):
            if line.strip():
                parts = line.split(maxsplit=1)
                if len(parts) != 2:
                    raise ValueError(f"排课第 {i} 行须填写日期和时间，如 12.8 9:00-10:00")
                dates.append(parts[0])
                times.append(parts[1])
        plan = g.new_plan(self.name.get().strip(), self.month.get().strip(), dates, "",
                          self.teacher.get().strip(), self.site.get().strip(), times,
                          allow_repeat=self.repeat.get())
        self.save(plan)

    def load(self):
        path = filedialog.askopenfilename(filetypes=[("本地计划", "*.json")])
        if path:
            self.show_plan(Path(path))

    def show_plan(self, path):
        plan = g.validate_saved_plan(json.loads(path.read_text(encoding="utf-8")))
        self.plan, self.source = plan, path
        self.source_label.configure(text=path.name)
        self.table.delete(*self.table.get_children())
        for lesson in plan["课次"]:
            names = "、".join(lesson["活动"][cat]["名称"] for cat in g.CATS)
            self.table.insert("", "end", values=(lesson["日期"], lesson["时间"], names))
        self.table.selection_set(self.table.get_children()[0])

    def select(self, _event):
        selected = self.table.selection()
        if selected:
            values = self.table.item(selected[0], "values")
            self.day.set(values[0])
            self.time.set(values[1])

    def revise(self):
        if self.plan is None:
            raise ValueError("请先打开本地计划。")
        options = SimpleNamespace(set_time=[], add_lesson=[], replace_activity=[], allow_repeat=self.repeat.get())
        day = self.day.get().strip()
        if self.action.get() == "替换活动":
            choice = self.activity.get().strip()
            options.replace_activity.append(f"{day}={self.category.get()}" + (f"={choice}" if choice else ""))
        else:
            target = options.set_time if self.action.get() == "改课时" else options.add_lesson
            target.append(f"{day}={self.time.get().strip()}")
        self.save(g.revise_plan(self.plan, options), self.source)

    def save(self, plan, source=None):
        stem = re.sub(r'[<>:"/\\|?*]', "-", f"{plan['姓名']}_{plan['月份']}_教案")
        path = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Word 文档", "*.docx")],
                                           initialfile=stem + ("_修订" if source else "") + ".docx")
        if not path:
            return
        out = Path(path)
        snapshot = out.with_suffix(".plan.json")
        if source and snapshot.resolve() == source.resolve():
            raise ValueError("请给修订版选择一个新文件名，以保留原计划。")
        if snapshot.exists() and not messagebox.askyesno("确认替换计划", f"同时替换已有计划文件？\n{snapshot}"):
            return
        g.export_plan(plan, out, snapshot, source)
        self.show_plan(snapshot)
        messagebox.showinfo("生成成功", f"Word 教案和计划文件已保存到\n{out.parent}\n\n{out.name}\n{snapshot.name}")


def main():
    root = tk.Tk()
    Window(root)
    if len(sys.argv) == 3 and sys.argv[1] == "--self-test":
        root.update()
        directory = Path(sys.argv[2])
        plan = g.new_plan("测试学员", "2026年12月", ["12.8"], "9:00-10:00", "", "", None, allow_repeat=False)
        out = directory / "test.docx"
        g.export_plan(plan, out, out.with_suffix(".plan.json"))
        source = out.with_suffix(".plan.json")
        saved = g.validate_saved_plan(json.loads(source.read_text(encoding="utf-8")))
        options = SimpleNamespace(set_time=["12.8=10:00-11:00"], add_lesson=[], replace_activity=[], allow_repeat=False)
        revised = g.revise_plan(saved, options)
        revised_out = directory / "revised.docx"
        g.export_plan(revised, revised_out, revised_out.with_suffix(".plan.json"), source)
        root.destroy()
    else:
        root.mainloop()


if __name__ == "__main__":
    main()
