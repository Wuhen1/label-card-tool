# -*- coding: utf-8 -*-
"""RapidOCR 离线预填层（§1、§2、§14）：只产出待核对的物料行，不参与出卡逻辑。"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from PIL import Image

from material_master import MaterialMaster
from normalize import date_str, to_text

HEADER_HINTS = {
    "name": ["品名", "物料名称", "名称", "商品名称", "货品名称"],
    "spec": ["规格", "型号", "规格型号"],
    "qty": ["数量", "入库数量", "件数"],
    "unit": ["单位", "计量单位"],
    "batch": ["批号", "批次", "生产批号"],
    "prod_date": ["生产日期", "生产日"],
    "shelf": ["保质期", "有效期", "保质期至"],
    "price": ["单价", "金额"],
    "code": ["物料编码", "编码", "货号", "编号"],
}

NUM_RE = re.compile(r"\d+(?:\.\d+)?")


class OCRUnavailable(RuntimeError):
    pass


def _engine():
    try:
        from rapidocr_onnxruntime import RapidOCR
    except ImportError as e:
        raise OCRUnavailable("未安装 rapidocr-onnxruntime，请手工录入物料行") from e
    return RapidOCR()


def _rotate(img: Image.Image, angle: int) -> Image.Image:
    if angle == 0:
        return img
    return img.rotate(angle, expand=True)


def _group_lines(result) -> List[Dict]:
    """把 OCR 检测框按 y 中心聚成文本行，按 x 排序。"""
    lines: List[Dict] = []
    items = result or []
    for box, text, score in items:
        xs = [p[0] for p in box]
        ys = [p[1] for p in box]
        cx = sum(xs) / len(xs)
        cy = sum(ys) / len(ys)
        placed = False
        for ln in lines:
            tol = min(12.0, max(5.0, ln["height"] * 0.35))
            if abs(ln["cy"] - cy) <= tol:
                ln["cells"].append((cx, to_text(text), float(score)))
                ln["cy"] = (ln["cy"] * ln["n"] + cy) / (ln["n"] + 1)
                ln["n"] += 1
                ln["height"] = max(ln["height"], max(ys) - min(ys))
                placed = True
                break
        if not placed:
            lines.append({"cy": cy, "height": max(ys) - min(ys),
                          "cells": [(cx, to_text(text), float(score))], "n": 1})
    for ln in lines:
        ln["cells"].sort(key=lambda c: c[0])
        ln["text"] = "  ".join(c[1] for c in ln["cells"])
        ln["score"] = sum(c[2] for c in ln["cells"]) / max(1, len(ln["cells"]))
    lines.sort(key=lambda l: l["cy"])
    return lines


def _detect_header(lines: List[Dict]) -> Optional[Tuple[int, Dict[str, float]]]:
    best = None
    for idx, ln in enumerate(lines[:30]):
        cols: Dict[str, float] = {}
        for cx, text, _ in ln["cells"]:
            for field, hints in HEADER_HINTS.items():
                if any(h in text for h in hints) and field not in cols:
                    cols[field] = cx
        if "name" in cols and len(cols) >= 2:
            if best is None or len(cols) > best[1][0]:
                best = (idx, (len(cols), cols))
    return (best[0], best[1][1]) if best else None


def _nearest(cols: Dict[str, float], x: float) -> Optional[str]:
    """按列中心就近归属；品名列通常更宽，给更大容错。"""
    cand = []
    for k, cx in cols.items():
        tol = 260 if k == "name" else 95
        if abs(x - cx) <= tol:
            cand.append((abs(x - cx) / (1.8 if k == "name" else 1.0), k))
    return min(cand)[1] if cand else None


def rows_from_lines(lines: List[Dict], cols: Dict[str, float]) -> List[Dict]:
    if "name" not in cols:
        return []
    rows: List[Dict] = []
    skip_words = ("合计", "总计", "签收", "签字", "盖章", "联系人", "电话", "地址",
                  "制单", "送货：", "单据日期", "客户名称", "购货单位", "采购订单",
                  "序号", "联存报", "标准中", "发货专用章")
    for ln in lines:
        if any(w in ln["text"] for w in skip_words):
            continue
        d: Dict[str, str] = {}
        for cx, t, _ in ln["cells"]:
            if any(h in t for h in ("名称", "规格", "数量", "单位", "单价", "金额", "备注")):
                continue
            field = _nearest(cols, cx)
            if not field or field in ("price", "code"):
                continue
            # 单元格把单位与数量连写，如 "个15" / "个 15"
            uq = re.match(r"^(千克|公斤|个|张|只|支|桶|箱|瓶|袋|包|卷|米|kg|KG|L)\s*(\d+(?:\.\d+)?)$", t)
            if uq:
                d.setdefault("unit", uq.group(1))
                d.setdefault("qty", uq.group(2))
                continue
            if field not in d:
                d[field] = (d.get(field, "") + " " + t).strip()
        if d.get("name") or (d.get("spec") and d.get("qty")):
            rows.append(d)
    return rows


def prefill_image(image_path, master: Optional[MaterialMaster] = None,
                  rotation="自动") -> Dict:
    """离线识别单据照片，返回 {supplier, rotation, lines, items, reminder}。

    items 是未经档案匹配、未经人工核对的预填草稿。
    """
    eng = _engine()
    img = Image.open(image_path).convert("RGB")
    header_text = ""
    best = None
    angles = [0, 90, 180, 270] if str(rotation) == "自动" else [int(rotation)]
    import numpy as np
    doc_words = ("送货单", "销售单", "出库单", "订单", "单据日期", "客户名称")
    for ang in angles:
        res, _ = eng(np.array(_rotate(img, ang)))
        lines = _group_lines(res)
        hdr = _detect_header(lines)
        head_txt = " ".join(l["text"] for l in lines[:4])
        tail_txt = " ".join(l["text"] for l in lines[-2:])
        score = (
            (25 if hdr else 0)
            + 8 * sum(1 for w in doc_words if w in head_txt)
            - 10 * sum(1 for w in ("送货单", "销售单", "出库单") if w in tail_txt)
            + sum(l["score"] for l in lines[:6])
        )
        if best is None or score > best[0]:
            best = (score, ang, lines, hdr)
    _, ang, lines, hdr = best
    header_text = " ".join(l["text"] for l in lines[:8])
    master = master or MaterialMaster()
    sup = master.match_supplier(header_text)

    if hdr:
        raw_rows = rows_from_lines(lines, hdr[1])
    else:
        # 无表头时按行文本整行原样给出，便于手工核对
        raw_rows = [{"name": ln["text"]} for ln in lines[3:] if ln["text"]]

    items = []
    for row in raw_rows:
        qty_raw = row.get("qty", "")
        m = NUM_RE.search(qty_raw)
        items.append({
            "code": row.get("code", "").strip(),
            "name": row.get("name", "").strip(),
            "spec": row.get("spec", "").strip(),
            "unit": row.get("unit", "").strip(),
            "qty": m.group(0) if m else "",
            "batch": row.get("batch", "").strip(),
            "prod_date": date_str(row.get("prod_date", "")),
            "shelf": row.get("shelf", "").strip(),
            "remark": "",
            "supplier": sup.get("short") if sup else "",
            "date": "",
        })
    return {
        "image": str(image_path),
        "rotation": ang,
        "supplier": sup.get("short") if sup else "",
        "doc_type": sup.get("doc_type") if sup else "",
        "lines": [l["text"] for l in lines],
        "items": items,
        "reminder": "OCR 仅作预填，必须人工核对品名/规格/数量/日期后再出卡",
    }
