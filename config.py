# -*- coding: utf-8 -*-
"""全局路径与版式常量（所有规则来自《物料标示卡工具链_实现规格》）。"""
from __future__ import annotations

import json
import os
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = Path(os.environ.get("MKC_ROOT", str(HERE))).resolve()

DATA_DIR = HERE / "data"
OUTPUT_DIR = ROOT / "生成结果"
IMAGE_DIR = ROOT / "输入图片"

ARCHIVE_JSON = DATA_DIR / "物料档案.json"
ARCHIVE_XLSX = DATA_DIR / "物料档案.xlsx"
ALIAS_JSON = DATA_DIR / "档案别名.json"
SUPPLIER_JSON = DATA_DIR / "供应商配置.json"
LEDGER_XLSX = DATA_DIR / "供应商与物料台账.xlsx"
INSTOCK_XLSX = DATA_DIR / "即时库存.xlsx"

MATCH_THRESHOLD = 0.88
DICT_CORRECT_THRESHOLD = 0.72

# 8.2 列宽（字符单位）：A..N
CARD_COL_WIDTHS = {
    "A": 6, "B": 13, "C": 13, "D": 13, "E": 12, "F": 11,
    "G": 3.5, "H": 3.5,
    "I": 6, "J": 13, "K": 13, "L": 13, "M": 12, "N": 11,
}

# 每页 2 张卡，按行块向下堆叠；每块 27 行（数据行 20/21 行 × 20 磅），2 列布局
CARD_ROWS = 27
CARDS_PER_PAGE = 2
LEFT_COLS = ("A", "B", "C", "D", "E", "F")
RIGHT_COLS = ("I", "J", "K", "L", "M", "N")
GUTTER_COLS = ("G", "H")

# 8.1 页面设置
PAGE_ORIENTATION = "landscape"
PAGE_SCALE = 100
PAGE_MARGIN_LEFT = 0.25
PAGE_MARGIN_RIGHT = 0.25
PAGE_MARGIN_TOP = 0.20
PAGE_MARGIN_BOTTOM = 0.20

# 8.4 文字自适应
FONT_NAME = "宋体"
FONT_SIZE_BASE = 12
FONT_SIZE_MIN = 8
MAX_WRAP_LINES = 3

# 6. 台账六张表表头
LEDGER_SHEETS = {
    "① 供应商清单": ["供应商编码", "供应商名称", "简称", "识别关键词", "单据类型",
                 "单据方向", "默认备注", "联系人", "电话", "状态", "备注"],
    "② 物料清单": ["物料编码", "物料名称", "规格", "单位", "主要供应商",
               "最近数量", "最近单据日期", "来源", "备注"],
    "③ 采集表单": ["日期", "供应商", "物料编码", "物料名称", "规格",
               "单位", "数量", "单价", "金额", "备注"],
    "④ 字段说明": ["所属表", "字段", "说明"],
    "⑤ 盘点表": ["扫码时间", "物料编号", "物料名称", "规格", "批号",
             "单位", "账面数量", "实盘数量", "差异", "单据日期", "供应商", "扫码原文"],
    "⑥ 批次效期台账": ["入库日期", "物料编码", "物料名称", "规格", "批号",
                 "数量", "单位", "生产日期", "保质期", "到期日",
                 "供应商", "剩余天数", "状态"],
}

# §10.3 流程性说明关键词：命中即清空备注
PROCESS_WORDS = [
    "签收", "签字", "盖章", "审核", "制单", "物流", "财务", "发票",
    "收款", "退货", "质检报告", "保管", "仓管", "业务员", "电话",
    "地址", "联系人", "欠条",
]

# §8.6 清单工作表表头
MANIFEST_HEADERS = [
    "序号", "物料编号", "物料名称", "规格", "批号", "生产日期",
    "保质期", "到期日", "计量单位", "数量", "日期", "供应商", "经手人", "备注",
]

# §7 兜底批号未确认的编码段（不默认套生产日期）
UNCONFIRMED_BATCH_PREFIXES = ("030", "033", "070")

# 成品预览偏好（默认值）：出卡后直接用本机 WPS 表格打开，不使用网页/内置预览或 PNG 预览图
PREVIEW_WITH_WPS = True

# ---- 任务配置：可在同目录 任务配置.json 中直接改，不必改代码 ----
TASK_CONFIG_JSON = HERE / "任务配置.json"
DEFAULT_TASK_CONFIG = {
    "preview_with_wps": True,   # 出卡后自动用 WPS 表格打开成品
    "wps_exe": "",              # 可选：指定 WPS 程序路径，留空自动查找
}


def load_task_config() -> dict:
    """读取任务配置；文件不存在时按默认值创建。"""
    cfg = dict(DEFAULT_TASK_CONFIG)
    try:
        if TASK_CONFIG_JSON.is_file():
            data = json.loads(TASK_CONFIG_JSON.read_text(encoding="utf-8-sig"))
            if isinstance(data, dict):
                for k, v in data.items():
                    cfg[k] = v
        else:
            save_task_config(cfg)
    except (OSError, ValueError):
        pass
    return cfg


def save_task_config(cfg: dict) -> None:
    """写回任务配置（保留用户自定义的说明字段）。"""
    merged = dict(DEFAULT_TASK_CONFIG)
    merged.update(cfg or {})
    try:
        TASK_CONFIG_JSON.write_text(
            json.dumps(merged, ensure_ascii=False, indent=2), encoding="utf-8")
    except OSError:
        pass


def preview_with_wps() -> bool:
    """出卡后是否自动用 WPS 打开预览（读任务配置，缺省开启）。"""
    return bool(load_task_config().get("preview_with_wps", True))


def ensure_dirs() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    IMAGE_DIR.mkdir(parents=True, exist_ok=True)
