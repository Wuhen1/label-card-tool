# -*- coding: utf-8 -*-
"""归一化、日期/保质期、备注清洗、名称尾部规格拆分。"""
from __future__ import annotations

import calendar
import datetime as dt
import re
import unicodedata
from typing import Optional, Tuple

from config import PROCESS_WORDS

_PUNCT_RE = re.compile(r"[\s\W_]+", re.UNICODE)
# 规格中的单位词与分隔符
_SPEC_UNIT_RE = re.compile(
    r"(千克|公斤|毫克|毫升|公斤|克|吨|升|个|张|只|支|桶|箱|瓶|袋|包|卷|米|套|台|件|"
    r"pcs|kg|mg|ml|cm|mm|oz|lb|pc|set|g|l|m)",
    re.IGNORECASE,
)
_SPEC_SEP_RE = re.compile(r"[\s/,\-_.*;:|　、，。；：]+")

_DATE_PATTERNS = [
    ("%Y-%m-%d", r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$"),
    ("%Y%m%d", r"^(\d{4})(\d{2})(\d{2})$"),
]

_SHELF_RE = re.compile(r"^\s*(\d+(?:\.\d+)?)\s*(年|个月|月|周|天|日)\s*$")
_TRAIL_SPEC_RE = re.compile(
    r"\s*(\d+(?:\.\d+)?\s*(?:[xX×*]\s*\d+(?:\.\d+)?){1,3}\s*[a-zA-Z]?|"
    r"\d+(?:\.\d+)?\s*(?:L|KG|kg|g|ml|ML)\s*/\s*(?:桶|瓶|袋|箱|个))\s*$"
)


def to_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def norm_name(s) -> str:
    """名称归一化：全角转半角、去空格、括号统一、小写、去标点与 丶·．。"""
    t = unicodedata.normalize("NFKC", to_text(s)).lower()
    t = t.replace("丶", "").replace("·", "").replace("．", "")
    t = _PUNCT_RE.sub("", t)
    return t


def norm_spec(s) -> str:
    """规格归一化：去空格、乘号统一 *、去单位词与分隔符。"""
    t = unicodedata.normalize("NFKC", to_text(s)).lower()
    t = t.replace("×", "*").replace("x", "*").replace("＊", "*")
    t = _SPEC_UNIT_RE.sub("", t)
    t = _SPEC_SEP_RE.sub("", t)
    return t


def parse_date(v) -> Optional[dt.date]:
    """解析常见日期格式；无效返回 None。"""
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and 20000 < float(v) < 80000:
        # Excel 日期序列号
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    s = unicodedata.normalize("NFKC", to_text(v))
    for _, pat in _DATE_PATTERNS:
        m = re.match(pat, s)
        if m:
            try:
                return dt.date(*(int(x) for x in m.groups()))
            except ValueError:
                return None
    return None


def date_str(v) -> str:
    d = parse_date(v)
    return d.isoformat() if d else ""


def parse_shelf(s) -> Optional[Tuple[float, str]]:
    """解析 '18个月' / '48个月' / '90天' / '1年' / '2周'，返回 (数值, 单位)。"""
    t = unicodedata.normalize("NFKC", to_text(s)).replace(" ", "")
    if not t:
        return None
    m = _SHELF_RE.match(t)
    if not m:
        return None
    return float(m.group(1)), m.group(2)


def add_shelf(prod: dt.date, shelf: str) -> Optional[dt.date]:
    """到期日 = 生产日期 + 保质期；月末溢出取当月最后一天。"""
    parsed = parse_shelf(shelf)
    if prod is None or parsed is None:
        return None
    n, unit = parsed
    if unit in ("个月", "月", "年"):
        months = int(round(n * (12 if unit == "年" else 1)))
        total = prod.year * 12 + (prod.month - 1) + months
        y, m0 = divmod(total, 12)
        m0 += 1
        day = min(prod.day, calendar.monthrange(y, m0)[1])
        return dt.date(y, m0, day)
    days = int(round(n * (7 if unit == "周" else 1)))
    return prod + dt.timedelta(days=days)


def expire_state(expire: str, today: Optional[dt.date] = None) -> Tuple[Optional[int], str]:
    """返回 (剩余天数, 状态)；无到期日均留空。距到期 ≤4 个月为临期。"""
    exp = parse_date(expire)
    if exp is None:
        return None, ""
    today = today or dt.date.today()
    left = (exp - today).days
    if left < 0:
        return left, "过期"
    four_months_later = add_shelf(today, "4个月")
    if four_months_later and exp <= four_months_later:
        return left, "临期"
    return left, "正常"


def is_process_remark(s: str) -> bool:
    return any(w in to_text(s) for w in PROCESS_WORDS)


def compact_packing(s: str) -> str:
    """装箱明细紧凑写法：每箱数量×箱数+零头 单位，单位只在末尾出现一次。"""
    t = to_text(s)
    # 去掉「每箱」等前缀描述；乘号只在装箱片段内归一，避免破坏 XDXO17B 等型号
    t = re.sub(r"^(?:每箱|每包|装箱明细|装箱|明细|数量)\s*[:：\-]?\s*", "", t)
    # 匹配 "3200×16+1700 个" / "20L×100 桶" / "5kg×4瓶/件" / "3200*16+1700个"
    m = re.search(
        r"(\d+(?:\.\d+)?(?:L|KG|kg|g|ml)?)\s*[×xX*]\s*(\d+)\s*(?:\+\s*(\d+(?:\.\d+)?))?\s*"
        r"(千克|公斤|个|张|只|支|桶|箱|瓶|袋|包|卷|米|kg|KG|L|l|g)(\s*/\s*(?:件|桶|箱|袋|包))?",
        t,
        re.IGNORECASE,
    )
    if m:
        per, boxes, extra, unit, suffix = m.groups()
        if extra not in (None, "", "0", "0.0"):
            head = f"{per}×{boxes}+{extra}"
        else:
            head = f"{per}×{boxes}"
        unit = unit + (re.sub(r"\s*/\s*", "/", suffix) if suffix else "")
        prefix = re.sub(r"[；;，,\s]+$", "", t[:m.start()].strip())
        tail = re.sub(r"^[；;，,\s]+", "", t[m.end():].strip())
        # 保留装箱片段前后的其他说明，只在片段处做紧凑化
        rebuilt = (prefix + "；" if prefix else "") + head + " " + unit
        if tail:
            rebuilt += "；" + tail
        return rebuilt
    return t


def clean_remark(s) -> str:
    """清洗备注：流程性说明清空、装箱紧凑、禁止冒号（含中文冒号）。"""
    t = to_text(s).strip()
    if not t or is_process_remark(t):
        return ""
    t = compact_packing(t)
    t = t.replace("：", " ").replace(":", " ")
    t = re.sub(r"[；;]\s*", "；", t)
    t = re.sub(r"\s+", " ", t).strip(" ；;")
    t = re.sub(r"；+", "；", t)
    return t


_MANUFACTURER_RE = re.compile(
    r"(?:^|[；;，,]\s*)(生产商|生产厂家|制造商|生产企业|制造厂商|厂家)"
    r"\s*[:：]?\s*([^；;，,]+)"
)


def split_manufacturer(s) -> Tuple[str, str]:
    """把「生产商/生产厂家/制造商 XXX」从备注中摘出，返回 (卡面备注, 存档生产商片段)。

    生产商只进台账存档，不出现在标示卡卡面、卡内清单与二维码中。
    """
    t = clean_remark(s)
    if not t:
        return "", ""
    found: list = []

    def _sub(m):
        label, name = m.group(1), m.group(2).strip()
        if not name:
            return m.group(0)
        found.append(f"{label} {name}")
        return ""

    card = _MANUFACTURER_RE.sub(_sub, t)
    card = re.sub(r"[；;，,]\s*", "；", card)
    card = re.sub(r"；+", "；", card).strip(" ；;，,")
    return card, "；".join(found)


def extract_manufacturer(s) -> str:
    """从备注中提取纯生产商名称（不含「生产商」标签）；无则返回空串。"""
    frag = split_manufacturer(s)[1]
    if not frag:
        return ""
    return re.sub(r"^(?:生产商|生产厂家|制造商|生产企业|制造厂商|厂家)\s*", "", frag.split("；")[0]).strip()


def split_trailing_spec(name: str, spec: str = "") -> Tuple[str, str]:
    """名称尾部的尺寸/规格拆到规格列，不留在品名。"""
    n = to_text(name)
    s = to_text(spec)
    m = _TRAIL_SPEC_RE.search(n)
    if not m:
        return n, s
    candidate = m.group(1).replace(" ", "")
    if s and norm_spec(candidate) != norm_spec(s) and candidate not in s:
        # 规格已有内容但不同，不强行覆盖，仅去掉名称尾部重复尺寸
        return n[:m.start()].strip(), s
    return n[:m.start()].strip(), candidate or s
