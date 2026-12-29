# -*- coding: utf-8 -*-
"""离线桌面界面：手工录入 / OCR 预填核对 / 档案匹配预览 / 出卡与写台账。"""
from __future__ import annotations

import json
import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import config
import pipeline
from material_master import MaterialMaster
from normalize import to_text

COLUMNS = [
    "code", "name", "spec", "unit", "qty", "batch", "prod_date",
    "shelf", "expire", "supplier", "date", "remark", "handler",
]
HEADINGS = {
    "code": "物料编码", "name": "品名", "spec": "规格", "unit": "单位",
    "qty": "数量", "batch": "批号", "prod_date": "生产日期",
    "shelf": "保质期", "expire": "到期日", "supplier": "供应商",
    "date": "入库日期", "remark": "备注", "handler": "经手人",
}
WIDTHS = {
    "code": 90, "name": 240, "spec": 120, "unit": 70, "qty": 80,
    "batch": 110, "prod_date": 105, "shelf": 80, "expire": 105,
    "supplier": 110, "date": 105, "remark": 260, "handler": 70,
}


class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        root.title("物料标示卡工具链 · 离线重建版")
        root.geometry("1280x720")
        self.master = MaterialMaster()
        self.items: list[dict] = []
        self.report: list[dict] = []

        top = ttk.Frame(root, padding=8)
        top.pack(fill="x")
        ttk.Button(top, text="手工新增行", command=self.add_row).pack(side="left", padx=3)
        ttk.Button(top, text="导入 JSON", command=self.load_json).pack(side="left", padx=3)
        ttk.Button(top, text="OCR 图片预填", command=self.ocr_prefill).pack(side="left", padx=3)
        ttk.Button(top, text="匹配档案核对", command=self.match_only).pack(side="left", padx=3)
        ttk.Button(top, text="编辑选中行", command=self.edit_selected).pack(side="left", padx=3)
        ttk.Button(top, text="删除选中行", command=self.delete_selected).pack(side="left", padx=3)
        ttk.Button(top, text="保存草稿", command=self.save_json).pack(side="left", padx=3)
        ttk.Button(top, text="出卡并写台账", command=self.generate).pack(side="right", padx=3)
        self.var_wps = tk.BooleanVar(value=config.preview_with_wps())
        ttk.Checkbutton(top, text="出卡后自动用 WPS 打开", variable=self.var_wps,
                        command=self.save_wps_flag).pack(side="right", padx=6)

        frm = ttk.Frame(root, padding=(8, 0))
        frm.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(frm, columns=COLUMNS, show="headings", selectmode="browse")
        for k in COLUMNS:
            self.tree.heading(k, text=HEADINGS[k])
            self.tree.column(k, width=WIDTHS[k], anchor="w")
        vsb = ttk.Scrollbar(frm, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(frm, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscroll=vsb.set, xscroll=hsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        self.tree.bind("<Double-1>", lambda _e: self.edit_selected())

        bottom = ttk.Frame(root, padding=8)
        bottom.pack(fill="x")
        ttk.Label(bottom, text="核对提示 / 匹配报告：").pack(anchor="w")
        self.log = tk.Text(bottom, height=7, wrap="word")
        self.log.pack(fill="x")

    def _refresh(self):
        self.tree.delete(*self.tree.get_children())
        for it in self.items:
            self.tree.insert("", "end", values=[to_text(it.get(k)) for k in COLUMNS])

    def _say(self, msg: str):
        self.log.insert("end", msg.rstrip() + "\n")
        self.log.see("end")

    def save_wps_flag(self):
        """把「出卡后自动用 WPS 打开」写回 任务配置.json，下次启动保持该选择。"""
        cfg = config.load_task_config()
        cfg["preview_with_wps"] = bool(self.var_wps.get())
        config.save_task_config(cfg)
        self._say("任务配置已保存：出卡后自动用 WPS 打开 = " + ("开" if self.var_wps.get() else "关"))

    def add_row(self):
        self.items.append({"date": "", "remark": ""})
        self._refresh()
        self.edit_selected()

    def edit_selected(self):
        sel = self.tree.selection()
        if not sel:
            return
        idx = self.tree.index(sel[0])
        self._edit_dialog(idx)

    def _edit_dialog(self, idx: int):
        win = tk.Toplevel(self.root)
        win.title(f"编辑第 {idx + 1} 行")
        win.geometry("520x560")
        vars_ = {k: tk.StringVar(value=to_text(self.items[idx].get(k))) for k in COLUMNS}
        canvas = ttk.Frame(win, padding=10)
        canvas.pack(fill="both", expand=True)
        for i, k in enumerate(COLUMNS):
            ttk.Label(canvas, text=HEADINGS[k]).grid(row=i, column=0, sticky="w", pady=3, padx=4)
            ttk.Entry(canvas, textvariable=vars_[k], width=44).grid(row=i, column=1, pady=3)

        def save():
            self.items[idx].update({k: vars_[k].get().strip() for k in COLUMNS})
            self._refresh()
            win.destroy()

        ttk.Button(win, text="保存", command=save).pack(pady=6)

    def delete_selected(self):
        sel = self.tree.selection()
        if sel:
            idx = self.tree.index(sel[0])
            del self.items[idx]
            self._refresh()

    def load_json(self):
        p = filedialog.askopenfilename(filetypes=[("JSON", "*.json")])
        if not p:
            return
        data = json.loads(Path(p).read_text(encoding="utf-8-sig"))
        rows = data.get("items", []) if isinstance(data, dict) else data
        self.items = [dict(r) for r in rows]
        self._refresh()
        self._say(f"已导入 {len(self.items)} 行：{p}")

    def save_json(self):
        p = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("JSON", "*.json")])
        if not p:
            return
        Path(p).write_text(json.dumps(self.items, ensure_ascii=False, indent=2), encoding="utf-8")
        self._say(f"草稿已保存：{p}")

    def ocr_prefill(self):
        p = filedialog.askopenfilename(filetypes=[("图片", "*.jpg *.jpeg *.png *.bmp")])
        if not p:
            return
        try:
            import ocr_prefill
            draft = ocr_prefill.prefill_image(p, self.master)
        except Exception as e:
            messagebox.showerror("OCR 不可用", str(e))
            return
        self.items = draft["items"]
        if draft["supplier"]:
            for it in self.items:
                it.setdefault("supplier", draft["supplier"])
        self._refresh()
        self._say(f"OCR 预填 {len(self.items)} 行，旋转 {draft['rotation']}°，供应商 {draft['supplier'] or '未识别'}")
        self._say(draft["reminder"])

    def match_only(self):
        if not self.items:
            return
        filled, self.report = self.master.fill(self.items)
        self.items = filled
        self._refresh()
        self._say("=== 档案匹配核对 ===")
        for r in self.report:
            if r["code"]:
                self._say(f"#{r['index']} {r['name']} -> {r['code']} ({r['reason']}, {r['score']})")
            else:
                self._say(f"#{r['index']} {r['name']} -> 编码留空：{r['reason']}")
                for c in r["candidates"][:3]:
                    self._say(f"   候选 {c['code']} {c['name']} {c['spec']} ({c['score']})")

    def generate(self):
        if not self.items:
            messagebox.showinfo("提示", "请先录入或导入物料行")
            return
        try:
            res = pipeline.run(self.items, open_wps=bool(self.var_wps.get()))
        except Exception as e:
            messagebox.showerror("出卡失败", str(e))
            return
        self._say(f"出卡完成：{res['card_path']}")
        self._say("已用 WPS 表格打开预览" if res.get("wps_opened") else "未找到 WPS，请手动打开成品文件")
        self._say(f"台账已更新：{res['ledger_path']} {res['batch_stats']} {res['material_stats']}")
        low = [r for r in res["match_report"] if not r["code"]]
        if low:
            self._say(f"注意：{len(low)} 行编码留空（新品待金蝶建档 / 需人工确认）")
        messagebox.showinfo("完成", f"标示卡已生成并在 WPS 中打开：\n{res['card_path']}")


def main():
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
