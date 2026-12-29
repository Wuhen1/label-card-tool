# -*- coding: utf-8 -*-
"""物料档案匹配、兜底批号与效期计算（§5、§7、§10、§14）。"""
from __future__ import annotations

import datetime as dt
import difflib
import json
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from config import (
    ALIAS_JSON, ARCHIVE_JSON, DICT_CORRECT_THRESHOLD, INSTOCK_XLSX,
    MATCH_THRESHOLD, SUPPLIER_JSON, UNCONFIRMED_BATCH_PREFIXES,
)
from normalize import (
    add_shelf, clean_remark, date_str, norm_name, norm_spec, parse_date,
    split_trailing_spec, to_text,
)


def _load_json(path: Path, default):
    if not path.exists():
        return default
    with path.open("r", encoding="utf-8-sig") as f:
        return json.load(f)


class MaterialMaster:
    """金蝶物料档案 + 人工别名 + 供应商配置的只读匹配引擎。"""

    def __init__(self, archive_path: Path = ARCHIVE_JSON,
                 alias_path: Path = ALIAS_JSON,
                 supplier_path: Path = SUPPLIER_JSON,
                 dict_path: Path = INSTOCK_XLSX):
        self.records: List[Dict] = _load_json(archive_path, [])
        self.by_code: Dict[str, Dict] = {
            to_text(r.get("code")): r for r in self.records if to_text(r.get("code"))
        }
        self.known_codes = set(self.by_code)
        self.entries = [
            (r, norm_name(r.get("name") or r.get("nn")), norm_spec(r.get("spec") or r.get("ns")))
            for r in self.records
        ]
        self.nn_index: Dict[str, List[Tuple[Dict, str, str]]] = {}
        for entry in self.entries:
            self.nn_index.setdefault(entry[1], []).append(entry)

        self.aliases: List[Dict] = _load_json(alias_path, [])
        self.alias_name: Dict[str, str] = {}
        self.alias_supplier_code: Dict[str, str] = {}
        for a in self.aliases:
            code = to_text(a.get("code"))
            for al in a.get("aliases") or []:
                self.alias_name[norm_name(al)] = code
            for sc in a.get("supplier_codes") or []:
                self.alias_supplier_code[norm_name(sc)] = code

        cfg = _load_json(supplier_path, {"suppliers": []})
        self.suppliers: List[Dict] = cfg.get("suppliers", []) if isinstance(cfg, dict) else cfg

        self.dict_entries: List[Tuple[str, str]] = self._load_dict(dict_path)

    @staticmethod
    def _load_dict(path: Path) -> List[Tuple[str, str]]:
        """可选词典纠偏：即时库存.xlsx 的标准名与单位。"""
        if not path.exists():
            return []
        try:
            import openpyxl
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            out = []
            for ws in wb.worksheets:
                headers = [to_text(c.value) for c in next(ws.iter_rows(max_row=1), [])]
                name_idx = next((i for i, h in enumerate(headers) if "名称" in h or "品名" in h), None)
                unit_idx = next((i for i, h in enumerate(headers) if "单位" in h), None)
                if name_idx is None:
                    continue
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if name_idx < len(row) and row[name_idx]:
                        nn = norm_name(row[name_idx])
                        unit = to_text(row[unit_idx]) if unit_idx is not None and unit_idx < len(row) else ""
                        if nn:
                            out.append((nn, unit))
            wb.close()
            return out
        except Exception:
            return []

    def match_supplier(self, text: str) -> Optional[Dict]:
        """按供应商配置中的 keywords 识别单据抬头。"""
        t = to_text(text)
        if not t:
            return None
        for s in self.suppliers:
            if s.get("enabled") is False:
                continue
            for kw in s.get("keywords") or []:
                if kw and to_text(kw) in t:
                    return s
        return None

    def _alias_lookup(self, item: Dict) -> Optional[str]:
        candidates = [
            item.get("note_name"), item.get("name"),
            item.get("supplier_code"), item.get("doc_code"), item.get("code"),
        ]
        for val in candidates:
            k = norm_name(val)
            if not k:
                continue
            if k in self.alias_name:
                return self.alias_name[k]
            if k in self.alias_supplier_code:
                return self.alias_supplier_code[k]
        return None

    def _similarity(self, doc_nn: str, doc_ns: str, rec_nn: str, rec_ns: str) -> float:
        if not doc_nn or not rec_nn:
            return 0.0
        if doc_nn == rec_nn:
            name_score = 1.0
        elif doc_nn in rec_nn or rec_nn in doc_nn:
            ratio = difflib.SequenceMatcher(None, doc_nn, rec_nn).ratio()
            name_score = 0.78 + 0.12 * ratio
        else:
            name_score = 0.9 * difflib.SequenceMatcher(None, doc_nn, rec_nn).ratio()

        if not doc_ns or not rec_ns:
            spec_delta = 0.0
        elif doc_ns == rec_ns:
            spec_delta = 0.06
        elif doc_ns in rec_ns or rec_ns in doc_ns:
            spec_delta = 0.02
        else:
            spec_delta = -0.12
        return min(1.0, max(0.0, name_score + spec_delta))

    def match_one(self, item: Dict, threshold: float = MATCH_THRESHOLD) -> Dict:
        """返回 {code, record, score, candidates, reason, dict_hint}。

        candidates 为低于阈值时列出的候选，交人工选定；宁可留空也不瞎填。
        """
        result: Dict = {
            "code": "", "record": None, "score": 0.0,
            "candidates": [], "reason": "", "dict_hint": None,
        }
        # ① 人工别名锁定（不受阈值限制）
        alias_code = self._alias_lookup(item)
        if alias_code and alias_code in self.by_code:
            result.update(code=alias_code, record=self.by_code[alias_code],
                          score=1.0, reason="人工别名锁定")
            return result

        # ② 单据自带真编码
        raw_code = to_text(item.get("code"))
        if raw_code in self.known_codes:
            result.update(code=raw_code, record=self.by_code[raw_code],
                          score=1.0, reason="单据真编码")
            return result

        # ③ 相似度匹配（假编码已因不在 known_codes 而自然落入此分支）
        doc_name = to_text(item.get("note_name") or item.get("name"))
        doc_spec = to_text(item.get("spec"))
        doc_nn = norm_name(doc_name)
        doc_ns = norm_spec(doc_spec)
        scored = []
        for rec, rec_nn, rec_ns in self.entries:
            s = self._similarity(doc_nn, doc_ns, rec_nn, rec_ns)
            if s > 0:
                scored.append((s, rec))
        scored.sort(key=lambda x: x[0], reverse=True)
        result["candidates"] = [
            {"code": to_text(r.get("code")), "name": to_text(r.get("name")),
             "spec": to_text(r.get("spec")), "unit": to_text(r.get("unit")),
             "score": round(s, 4)}
            for s, r in scored[:5] if s >= 0.55
        ]
        if scored and scored[0][0] >= threshold:
            score, rec = scored[0]
            result.update(code=to_text(rec.get("code")), record=rec,
                          score=round(score, 4), reason="相似度匹配")
            return result

        # 可选词典 0.72 二次纠偏（仅名字/单位，不赋编码）
        if self.dict_entries and doc_nn:
            best = (0.0, "")
            for dn, unit in self.dict_entries:
                r = difflib.SequenceMatcher(None, doc_nn, dn).ratio()
                if r > best[0]:
                    best = (r, unit)
            if best[0] >= DICT_CORRECT_THRESHOLD:
                result["dict_hint"] = {"unit": best[1], "score": round(best[0], 4)}

        result["reason"] = "低于阈值，编码留空待人工确认" if scored else "档案无候选，新品待建档"
        return result

    def fallback_batch(self, code: str, prod_date: str, date: str,
                       existing_batch: str = "") -> str:
        """§7 批号兜底；真实批号优先保留；其他段保持开放不臆造。"""
        b = to_text(existing_batch)
        if b:
            return b
        c = to_text(code)
        if c.startswith("040"):
            return date_str(prod_date)
        if c.startswith("054"):
            return date_str(date)
        # 030/033/070 等未确认段及无编码新品：留空
        return ""

    def fill(self, items: List[Dict], today=None, *, use_input_date: bool = False) -> Tuple[List[Dict], List[Dict]]:
        """标准填充：档案匹配、以档案为准、兜底批号、到期日、备注清洗。

        date 一律为入库当天（today），输入行里带的单据/发货日期仅存 doc_date 备查。
        """
        today = parse_date(today) or dt.date.today()
        today_s = today.isoformat()
        filled, report = [], []
        for idx, raw in enumerate(items):
            item = dict(raw)
            orig_name = to_text(item.get("note_name") or item.get("name"))
            name, spec = split_trailing_spec(item.get("name"), item.get("spec"))
            item["name"] = name
            if spec:
                item["spec"] = spec
            item["note_name"] = to_text(item.get("note_name")) or orig_name
            item["doc_date"] = date_str(item.get("doc_date") or item.get("date"))
            item["date"] = (date_str(item.get("date")) or today_s) if use_input_date else today_s
            item["prod_date"] = date_str(item.get("prod_date"))

            m = self.match_one(item)
            rec = m["record"]
            if rec:
                item["code"] = m["code"]
                item["name"] = to_text(rec.get("name")) or item["name"]
                arch_spec = to_text(rec.get("spec"))
                if arch_spec:
                    item["spec"] = arch_spec
                if not item.get("unit_override"):
                    arch_unit = to_text(rec.get("unit"))
                    if arch_unit:
                        item["unit"] = arch_unit
                if norm_name(item["name"]) != norm_name(item["note_name"]):
                    # 单据原叫法已保留在 note_name
                    pass
            else:
                item["code"] = ""
                if m["dict_hint"] and not to_text(item.get("unit")):
                    item["unit"] = m["dict_hint"]["unit"]

            item["batch"] = self.fallback_batch(
                item.get("code"), item.get("prod_date"), item.get("date"), item.get("batch")
            )
            shelf = to_text(item.get("shelf"))
            prod = parse_date(item.get("prod_date"))
            if shelf and prod:
                exp = add_shelf(prod, shelf)
                item["expire"] = exp.isoformat() if exp else ""
            elif to_text(item.get("expire")):
                item["expire"] = date_str(item.get("expire"))
            else:
                item["expire"] = ""
            item["remark"] = clean_remark(item.get("remark"))
            filled.append(item)
            report.append({
                "index": idx + 1,
                "name": item["name"],
                "note_name": item["note_name"],
                "code": item["code"],
                "score": m["score"],
                "reason": m["reason"],
                "candidates": m["candidates"],
                "dict_hint": m["dict_hint"],
            })
        return filled, report
