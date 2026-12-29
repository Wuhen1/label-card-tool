# -*- coding: utf-8 -*-
"""MKC1 二维码协议编解码（§9）。"""
from __future__ import annotations

import io
from typing import Dict, Optional

import segno

from normalize import to_text

PREFIX = "MKC1"

# 固定字段顺序
FIELD_ORDER = [
    "编号", "名称", "规格", "批号", "生产日期", "保质期", "到期日",
    "数量", "单位", "日期", "供应商", "备注", "经手人", "生产商",
]

FIELD_TO_KEY = {
    "编号": "code",
    "名称": "name",
    "规格": "spec",
    "批号": "batch",
    "生产日期": "prod_date",
    "保质期": "shelf",
    "到期日": "expire",
    "数量": "qty",
    "单位": "unit",
    "日期": "date",
    "供应商": "supplier",
    "备注": "remark",
    "经手人": "handler",
    "生产商": "manufacturer",
}
KEY_TO_FIELD = {v: k for k, v in FIELD_TO_KEY.items()}

# 兼容旧标签别名
LABEL_ALIASES = {
    "材质": "批号",
    "批次": "批号",
    "品名": "名称",
    "型号": "规格",
    "物料编号": "编号",
    "编码": "编号",
    "物料名称": "名称",
    "生产日期": "生产日期",
}


def encode(item: Dict) -> str:
    """编码为 MKC1|标签:值|...；空字段省略。"""
    parts = [PREFIX]
    for field in FIELD_ORDER:
        val = to_text(item.get(FIELD_TO_KEY[field]))
        if val != "":
            # 备注/生产商正文不允许出现冒号，防止解析歧义
            if field in ("备注", "生产商"):
                val = val.replace("：", " ").replace(":", " ")
                val = " ".join(val.replace("；", "；").split())
            parts.append(f"{field}:{val}")
    return "|".join(parts)


def decode(raw: str) -> Dict[str, str]:
    """解析 MKC1 文本，兼容空段、旧标签别名、中英文冒号。"""
    out: Dict[str, str] = {}
    text = (raw or "").strip()
    if not text:
        return out
    segs = text.split("|")
    if segs and segs[0].strip().upper() == PREFIX:
        segs = segs[1:]
    for seg in segs:
        seg = seg.strip()
        if not seg:
            continue
        pos = seg.find(":")
        if pos < 0:
            pos = seg.find("：")
        if pos < 0:
            continue
        label = seg[:pos].strip()
        value = seg[pos + 1:].strip()
        canonical = LABEL_ALIASES.get(label, label)
        key = FIELD_TO_KEY.get(canonical)
        if key and value and key not in out:
            out[key] = value
    return out


def qr_png(item_or_text, scale: int = 4, error: str = "M") -> bytes:
    """本地生成二维码 PNG 字节（不联网）。"""
    text = item_or_text if isinstance(item_or_text, str) else encode(item_or_text)
    qr = segno.make(text, error=error)
    buf = io.BytesIO()
    qr.save(buf, kind="png", scale=scale, border=2)
    return buf.getvalue()
