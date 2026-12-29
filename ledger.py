# -*- coding: utf-8 -*-
"""《供应商与物料台账.xlsx》六表结构与去重写入（§6、§11）。"""
from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import config
from card_builder import safe_save
from normalize import clean_remark, date_str, expire_state, extract_manufacturer, split_manufacturer, to_text
from qr_codec import decode as decode_qr

FIELD_DESC = [
    ("① 供应商清单", "供应商编码", "SUP001 这样的固定编号，程序内部用，不用改"),
    ("① 供应商清单", "供应商名称", "营业执照/单据抬头的全称"),
    ("① 供应商清单", "简称", "标示卡和核对表里显示的名字，越短越好"),
    ("① 供应商清单", "识别关键词", "单据照片上一定会出现的字，多个用 / 隔开"),
    ("① 供应商清单", "单据类型", "销售单 / 送货单 / 出库单 / 访销订单…"),
    ("① 供应商清单", "单据方向", "这家单据拍照后一般要转多少度才正；写 自动 也行"),
    ("① 供应商清单", "默认备注", "这家单据生成的卡片上默认写什么（入库 / 盘库）"),
    ("① 供应商清单", "状态", "启用 / 停用；停用的不参与识别"),
    ("② 物料清单", "物料编码", "以单据/系统里的编码为准，前面的 0 不能省"),
    ("② 物料清单", "物料名称", "建议和《即时库存.xlsx》一致，程序会拿它做纠错参考"),
    ("② 物料清单", "规格", "长*宽*高 这种写法，乘号统一用 *"),
    ("② 物料清单", "单位", "个 / 桶 / 箱 / kg…"),
    ("② 物料清单", "主要供应商", "这种物料主要是谁供的"),
    ("② 物料清单", "最近数量、最近单据日期", "程序识别后自动回填，也可以手改"),
    ("② 物料清单", "备注", "存档用完整备注，含生产商等不上标示卡的信息"),
    ("③ 采集表单", "整张表", "平时新增供应商/物料就填这里；金额自动算（=数量*单价）"),
    ("⑤ 盘点表", "整张表", "手机扫物料卡上的二维码后自动填一行；差异自动算（实盘-账面）"),
    ("⑤ 盘点表", "扫码原文", "手机扫出来那串原始文字，留着备查"),
    ("⑥ 批次效期台账", "整张表", "出卡时自动登记每批；距到期 4 个月内标红临期，过期标红"),
    ("⑥ 批次效期台账", "剩余天数/状态", "由到期日自动算；临期 / 过期 / 正常"),
]

COL_WIDTHS = {
    "① 供应商清单": [12, 34, 16, 30, 14, 11, 11, 12, 16, 9, 20],
    "② 物料清单": [13, 36, 20, 10, 16, 12, 15, 14, 24],
    "③ 采集表单": [13, 18, 13, 36, 20, 10, 12, 10, 12, 26],
    "④ 字段说明": [18, 24, 70],
    "⑤ 盘点表": [20, 13, 34, 18, 15, 10, 12, 12, 10, 13, 16, 60],
    "⑥ 批次效期台账": [13, 13, 36, 20, 16, 12, 10, 13, 11, 13, 18, 11, 10],
}


def _style_header(ws):
    for c in ws[1]:
        c.font = Font(name=config.FONT_NAME, size=11, bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.fill = PatternFill("solid", fgColor="D9E2F3")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{max(2, ws.max_row)}"
    for i, w in enumerate(COL_WIDTHS.get(ws.title, []), 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def ensure_ledger(path: Path = config.LEDGER_XLSX) -> openpyxl.Workbook:
    """加载或新建六张一维表，不做合并单元格。"""
    path = Path(path)
    if path.exists():
        wb = openpyxl.load_workbook(path)
    else:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
    for name, headers in config.LEDGER_SHEETS.items():
        if name not in wb.sheetnames:
            ws = wb.create_sheet(name)
            ws.append(headers)
        else:
            ws = wb[name]
            if ws.max_row == 0 or [c.value for c in ws[1]] != headers:
                ws.delete_rows(1, ws.max_row)
                ws.append(headers)
        _style_header(ws)

    # ④ 字段说明：补空表，并补入后续新增的说明条目
    ws4 = wb["④ 字段说明"]
    existing = {(to_text(ws4.cell(r, 1).value), to_text(ws4.cell(r, 2).value))
                for r in range(1, ws4.max_row + 1)}
    for row in FIELD_DESC:
        if (row[0], row[1]) not in existing:
            ws4.append(list(row))

    # ③ 采集表单：金额公式；⑤ 盘点表：差异公式
    ws3, ws5 = wb["③ 采集表单"], wb["⑤ 盘点表"]
    for r in range(2, max(42, ws3.max_row + 1)):
        if ws3.cell(r, 9).value is None:
            ws3.cell(r, 9).value = f'=IF(AND(G{r}<>"",H{r}<>""),G{r}*H{r},"")'
    for r in range(2, max(82, ws5.max_row + 1)):
        if ws5.cell(r, 9).value is None:
            ws5.cell(r, 9).value = f'=IF(AND(G{r}<>"",H{r}<>""),H{r}-G{r},"")'
    return wb


def _headers(ws) -> List[str]:
    return [to_text(c.value) for c in ws[1]]


def _row_dict(ws, r: int) -> Dict:
    hs = _headers(ws)
    vals = [ws.cell(r, i + 1).value for i in range(len(hs))]
    return dict(zip(hs, vals))


def _fill_only_empty(ws, r: int, values: Dict[str, object]):
    """只补旧记录的空字段，不覆盖已有非空值（§11.2）。"""
    hs = _headers(ws)
    changed = False
    for col, h in enumerate(hs, 1):
        v = values.get(h)
        if v in (None, ""):
            continue
        cur = ws.cell(r, col).value
        if cur is None or cur == "":
            ws.cell(r, col).value = v
            changed = True
    return changed


def batch_key(item: Dict) -> str:
    """§11.1 批次去重键。"""
    code, name, spec, batch, prod = (
        to_text(item.get(k)) for k in ("code", "name", "spec", "batch", "prod_date")
    )
    if code:
        return f"{code}|{batch}|{prod}"
    return f"NEW|{name}|{spec}|{batch}"


def material_key(item: Dict) -> str:
    code, name = to_text(item.get("code")), to_text(item.get("name"))
    return code or f"NAME|{name}"


def _delete_rows(ws, row_indices: List[int]):
    for r in sorted(set(row_indices), reverse=True):
        if r >= 2:
            ws.delete_rows(r, 1)


def _batch_values(item: Dict, in_date: str, today: dt.date) -> Dict[str, object]:
    prod = date_str(item.get("prod_date"))
    shelf = to_text(item.get("shelf"))
    expire = date_str(item.get("expire"))
    left, status = expire_state(expire, today)
    return {
        "入库日期": in_date or date_str(item.get("date")),
        "物料编码": to_text(item.get("code")),
        "物料名称": to_text(item.get("name")),
        "规格": to_text(item.get("spec")),
        "批号": to_text(item.get("batch")),
        "数量": to_text(item.get("qty")),
        "单位": to_text(item.get("unit")),
        "生产日期": prod,
        "保质期": shelf,
        "到期日": expire,
        "供应商": to_text(item.get("supplier")),
        "剩余天数": left,
        "状态": status,
    }


def upsert_batches(items: List[Dict], in_date: str,
                   path: Path = config.LEDGER_XLSX) -> Tuple[Path, Dict[str, int]]:
    """⑥ 批次效期台账：同批次不串并，空批次旧行清理，临期/过期标红。"""
    wb = ensure_ledger(path)
    ws = wb["⑥ 批次效期台账"]
    today = dt.date.today()
    hs = _headers(ws)
    col_of = {h: i + 1 for i, h in enumerate(hs)}

    # §11.3 删除同物料的空批号空生产日期旧行（补登后不会出现空行+实填行并存）
    obsolete = []
    for item in items:
        if not (to_text(item.get("batch")) or date_str(item.get("prod_date"))):
            continue
        code, name, spec = (to_text(item.get(k)) for k in ("code", "name", "spec"))
        for r in range(2, ws.max_row + 1):
            row = _row_dict(ws, r)
            if to_text(row.get("批号")) or to_text(row.get("生产日期")):
                continue
            if (code and to_text(row.get("物料编码")) == code) or (
                not code and to_text(row.get("物料名称")) == name
                and to_text(row.get("规格")) == spec
            ):
                obsolete.append(r)
    _delete_rows(ws, obsolete)

    stats = {"added": 0, "updated": 0, "cleaned": len(obsolete)}
    for item in items:
        key = batch_key(item)
        vals = _batch_values(item, in_date, today)
        found = None
        for r in range(2, ws.max_row + 1):
            row = _row_dict(ws, r)
            row_key = batch_key({
                "code": row.get("物料编码"), "name": row.get("物料名称"),
                "spec": row.get("规格"), "batch": row.get("批号"),
                "prod_date": row.get("生产日期"),
            })
            if row_key == key:
                found = r
                break
        if found is None:
            ws.append([vals.get(h) for h in hs])
            found = ws.max_row
            stats["added"] += 1
        else:
            _fill_only_empty(ws, found, vals)
            # 入库日期以本次实际入库日为准，避免沿用旧单据日期
            if in_date and "入库日期" in col_of:
                ws.cell(found, col_of["入库日期"]).value = in_date
            stats["updated"] += 1
        # 剩余天数与状态由到期日实时计算
        if vals["到期日"]:
            left, status = expire_state(vals["到期日"], today)
            ws.cell(found, col_of["剩余天数"]).value = left
            ws.cell(found, col_of["状态"]).value = status

    red = PatternFill("solid", fgColor="FFC7CE")
    rng = f"M2:M{max(2, ws.max_row)}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"过期"'], fill=red))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"临期"'], fill=red))
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{max(2, ws.max_row)}"
    return safe_save(wb, path), stats


def upsert_material(items: List[Dict], supplier_short: str = "",
                    path: Path = config.LEDGER_XLSX,
                    archive_remarks: Optional[List[str]] = None,
                    doc_dates: Optional[List[str]] = None) -> Tuple[Path, Dict[str, int]]:
    """② 物料清单：按编码（无编码按名称）合并，只补空不覆盖；备注含生产商仅存档。"""
    wb = ensure_ledger(path)
    ws = wb["② 物料清单"]
    hs = _headers(ws)
    col_of = {h: i + 1 for i, h in enumerate(hs)}
    stats = {"added": 0, "updated": 0}
    for idx, item in enumerate(items):
        key = material_key(item)
        archive = (archive_remarks[idx] if archive_remarks and idx < len(archive_remarks)
                   else clean_remark(item.get("remark")))
        vals = {
            "物料编码": to_text(item.get("code")),
            "物料名称": to_text(item.get("name")),
            "规格": to_text(item.get("spec")),
            "单位": to_text(item.get("unit")),
            "主要供应商": supplier_short or to_text(item.get("supplier")),
            "最近数量": to_text(item.get("qty")),
            "最近单据日期": (doc_dates[idx] if doc_dates and idx < len(doc_dates) and doc_dates[idx]
                        else date_str(item.get("date"))),
            "来源": "物料标示卡",
            "备注": archive,
        }
        found = None
        for r in range(2, ws.max_row + 1):
            row = _row_dict(ws, r)
            if material_key({"code": row.get("物料编码"), "name": row.get("物料名称")}) == key:
                found = r
                break
        if found is None:
            ws.append([vals.get(h) for h in hs])
            stats["added"] += 1
        else:
            _fill_only_empty(ws, found, vals)
            # 已有备注不覆盖；按生产商名称判重，仅把缺失的生产商补进存档备注
            manuf_name = extract_manufacturer(archive)
            if manuf_name and "备注" in col_of:
                cur = to_text(ws.cell(found, col_of["备注"]).value)
                if manuf_name not in cur:
                    ws.cell(found, col_of["备注"]).value = (
                        (cur + "；" if cur else "") + split_manufacturer(archive)[1])
            stats["updated"] += 1
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{max(2, ws.max_row)}"
    return safe_save(wb, path), stats


def sync_suppliers(master, path: Path = config.LEDGER_XLSX) -> Tuple[Path, int]:
    """① 供应商清单：只补新增，不覆盖已有行。"""
    wb = ensure_ledger(path)
    ws = wb["① 供应商清单"]
    hs = _headers(ws)
    added = 0
    for s in master.suppliers:
        code = to_text(s.get("id")) or to_text(s.get("code"))
        found = any(to_text(ws.cell(r, 1).value) == code for r in range(2, ws.max_row + 1))
        if found:
            continue
        vals = {
            "供应商编码": code,
            "供应商名称": to_text(s.get("name")),
            "简称": to_text(s.get("short")),
            "识别关键词": "/".join(to_text(k) for k in (s.get("keywords") or [])),
            "单据类型": to_text(s.get("doc_type")),
            "单据方向": to_text(s.get("rotation")),
            "默认备注": to_text(s.get("note")),
            "状态": "启用" if s.get("enabled", True) else "停用",
        }
        ws.append([vals.get(h, "") for h in hs])
        added += 1
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{max(2, ws.max_row)}"
    return safe_save(wb, path), added


def append_stocktake_scan(raw_text: str, path: Path = config.LEDGER_XLSX) -> Optional[int]:
    """⑤ 盘点表：扫码得到纯文本后写入一行；账面数量来自卡上数量，实盘手填。"""
    d = decode_qr(raw_text)
    if not d:
        return None
    wb = ensure_ledger(path)
    ws = wb["⑤ 盘点表"]
    hs = _headers(ws)
    vals = {
        "扫码时间": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "物料编号": d.get("code", ""),
        "物料名称": d.get("name", ""),
        "规格": d.get("spec", ""),
        "批号": d.get("batch", ""),
        "单位": d.get("unit", ""),
        "账面数量": d.get("qty", ""),
        "单据日期": d.get("date", ""),
        "供应商": d.get("supplier", ""),
        "扫码原文": raw_text,
    }
    ws.append([vals.get(h) for h in hs])
    r = ws.max_row
    ws.cell(r, 9).value = f'=IF(AND(G{r}<>"",H{r}<>""),H{r}-G{r},"")'
    safe_save(wb, path)
    return r
