# -*- coding: utf-8 -*-
"""标准出卡流水线与命令行入口（§12）。"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import sys
from pathlib import Path
from typing import Dict, List, Optional

import card_builder
import config
import ledger
from material_master import MaterialMaster
from normalize import clean_remark, date_str, split_manufacturer, to_text


def run(items: List[Dict], out_path=None, date_str_value: Optional[str] = None,
        supplier_short: str = "", master: Optional[MaterialMaster] = None,
        overrides: Optional[Dict[int, Dict]] = None,
        ledger_path: Optional[Path] = None,
        open_wps: Optional[bool] = None) -> Dict:
    """§12 标准调用顺序：

    fill → build → refresh_qr → upsert_batches → upsert_material
    overrides 用于档案口径与单据口径不一致时，build 后直接改卡面再 refresh_qr。

    open_wps 默认 None = 按 任务配置.json 的 preview_with_wps 决定（默认开启）：
    出卡后自动用 WPS 打开成品；显式传 True/False 可覆盖。
    自动化测试可设环境变量 MKC_NO_WPS=1 抑制弹窗（仅当 open_wps=None 时生效）。
    """
    config.ensure_dirs()
    master = master or MaterialMaster()
    in_date = date_str(date_str_value) or dt.date.today().isoformat()
    out_path = Path(out_path) if out_path else config.OUTPUT_DIR / f"物料标示卡_{in_date.replace('-', '')}.xlsx"
    ledger_path = Path(ledger_path) if ledger_path else config.LEDGER_XLSX

    filled, report = master.fill(items, today=in_date)
    # 生产商用完整备注存档，卡面/二维码由 card_builder 自动剥离
    archive_remarks = [clean_remark(it.get("remark")) for it in filled]
    card_path = card_builder.build(filled, out_path, date_str_default=in_date)
    for idx, ov in (overrides or {}).items():
        card_path = card_builder.apply_unit_override(card_path, idx, **ov)
        if ov.get("remark"):
            archive_remarks[int(idx)] = clean_remark(ov["remark"])
    card_path, cards = card_builder.refresh_qr(card_path)
    ledger_path, bstats = ledger.upsert_batches(cards, in_date, ledger_path)
    ledger_path, mstats = ledger.upsert_material(
        cards, supplier_short, ledger_path, archive_remarks=archive_remarks,
        doc_dates=[it.get("doc_date", "") for it in filled])
    if supplier_short:
        ledger.sync_suppliers(master, ledger_path)

    wps_opened = False
    if open_wps is None:
        open_wps = config.preview_with_wps()
        if os.environ.get("MKC_NO_WPS", "").strip().lower() in ("1", "true", "yes"):
            open_wps = False
    if open_wps:
        import wps_preview
        wps_opened = wps_preview.open_in_wps(card_path)

    return {
        "card_path": str(card_path),
        "wps_opened": wps_opened,
        "ledger_path": str(ledger_path),
        "date": in_date,
        "items": cards,
        "match_report": report,
        "batch_stats": bstats,
        "material_stats": mstats,
    }


def main(argv=None):
    ap = argparse.ArgumentParser(description="物料标示卡工具链（离线）")
    ap.add_argument("--items", help="物料行 JSON 文件路径")
    ap.add_argument("--date", help="入库日期 YYYY-MM-DD（默认今天）")
    ap.add_argument("--out", help="标示卡 xlsx 输出路径")
    ap.add_argument("--supplier", default="", help="供应商简称")
    ap.add_argument("--ledger", help="台账 xlsx 路径（默认根目录）")
    ap.add_argument("--overrides", help='build 后口径覆盖 JSON，如 {"0":{"unit":"L","qty":2000}}')
    ap.add_argument("--ocr-image", help="单据照片；仅生成待核对草稿 JSON，不直接出卡")
    ap.add_argument("--report", help="把匹配报告写入指定 JSON")
    ap.add_argument("--wps", dest="wps", action="store_true", default=None,
                    help="出卡后强制用 WPS 打开预览（覆盖任务配置）")
    ap.add_argument("--no-wps", dest="wps", action="store_false",
                    help="出卡后不打开 WPS 预览（覆盖任务配置）")
    args = ap.parse_args(argv)

    if args.ocr_image:
        import ocr_prefill
        draft = ocr_prefill.prefill_image(args.ocr_image)
        out = Path(args.out) if args.out else Path(draft["image"]).with_suffix(".预填草稿.json")
        out.write_text(json.dumps(draft, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"OCR 预填草稿已保存：{out}")
        print(draft["reminder"])
        return 0

    if not args.items:
        ap.error("请提供 --items 或 --ocr-image")

    items = json.loads(Path(args.items).read_text(encoding="utf-8-sig"))
    if isinstance(items, dict):
        items = items.get("items", [])
    overrides = json.loads(args.overrides) if args.overrides else None
    want_wps = args.wps if args.wps is not None else config.preview_with_wps()
    res = run(items, out_path=args.out, date_str_value=args.date,
              supplier_short=args.supplier, overrides=overrides,
              ledger_path=args.ledger, open_wps=want_wps)
    if args.report:
        Path(args.report).write_text(
            json.dumps(res["match_report"], ensure_ascii=False, indent=2), encoding="utf-8")
    print("标示卡：", res["card_path"])
    print("WPS 预览：", "已打开" if res.get("wps_opened") else ("未开启" if not want_wps else "未找到 WPS"))
    print("台账：", res["ledger_path"])
    print("批次写入：", res["batch_stats"], "物料写入：", res["material_stats"])
    low = [r for r in res["match_report"] if not r["code"]]
    if low:
        print("以下行编码留空，待人工确认：")
        for r in low:
            print(f"  #{r['index']} {r['name']} -> {r['reason']}")
            for c in r["candidates"][:3]:
                print(f"     候选 {c['code']} {c['name']} {c['spec']} ({c['score']})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
