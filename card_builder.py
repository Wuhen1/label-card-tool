# -*- coding: utf-8 -*-
"""A4 横向一页两联《物料标示卡》生成器（§8、§9、§12、§14）。"""
from __future__ import annotations

import datetime as dt
import io
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor, TwoCellAnchor
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.pagebreak import Break
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage, ImageDraw, ImageFont

import config
from normalize import clean_remark, date_str, extract_manufacturer, parse_date, split_manufacturer, to_text
from qr_codec import encode, qr_png

EMU_PER_PX = 9525
PX_PER_CHAR = 7
EXTRA_PX = 5

THIN = Side(style="thin", color="000000")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

_FONT_CACHE: Dict[int, ImageFont.FreeTypeFont] = {}


def col_px(width_chars: float) -> int:
    return int(width_chars * PX_PER_CHAR + EXTRA_PX)


def col_emu(width_chars: float) -> int:
    return col_px(width_chars) * EMU_PER_PX


def col_start_emu(col_idx0: int) -> int:
    """第 col_idx0 列（0 基）左边缘的 EMU 偏移。"""
    letters = [get_column_letter(i + 1) for i in range(col_idx0)]
    return sum(col_emu(config.CARD_COL_WIDTHS.get(L, 8.43)) for L in letters)


def col_width_emu(col_idx0: int) -> int:
    return col_emu(config.CARD_COL_WIDTHS.get(get_column_letter(col_idx0 + 1), 8.43))


def _font(size_pt: int) -> ImageFont.FreeTypeFont:
    if size_pt not in _FONT_CACHE:
        paths = [
            r"C:\Windows\Fonts\simsun.ttc",
            r"C:\Windows\Fonts\simsun.ttf",
            r"C:\Windows\Fonts\msyh.ttc",
        ]
        for p in paths:
            if Path(p).exists():
                try:
                    _FONT_CACHE[size_pt] = ImageFont.truetype(p, int(size_pt * 96 / 72))
                    break
                except Exception:
                    continue
        else:
            _FONT_CACHE[size_pt] = ImageFont.load_default()
    return _FONT_CACHE[size_pt]


def text_px(text: str, size_pt: int) -> float:
    f = _font(size_pt)
    try:
        return f.getlength(text)
    except Exception:
        # 粗略兜底：中文按字号像素、ASCII 按半宽
        px = size_pt * 96 / 72
        return sum(px if ord(c) > 127 else px * 0.55 for c in text)


def wrap_text(text: str, size_pt: int, max_px: float) -> List[str]:
    """按真实字体宽度逐字折行，尽量在空格/分号处断开。"""
    if not text:
        return [""]
    lines, cur = [], ""
    for ch in text:
        trial = cur + ch
        if cur and text_px(trial, size_pt) > max_px:
            cut = max(cur.rfind(" "), cur.rfind("；"), cur.rfind(";"))
            if cut > len(cur) // 2:
                lines.append(cur[:cut].rstrip())
                cur = cur[cut + 1:] + ch
            else:
                lines.append(cur)
                cur = ch
        else:
            cur = trial
    if cur:
        lines.append(cur)
    return lines


def fit_text(ws, rows_range: Tuple[int, int], cols_range: Tuple[int, int],
             text: str, align: Alignment, bold: bool = False,
             base_height: float = 22.0) -> int:
    """§8.4 自适应：基准 12 号宋体逐号缩至 8 号，仍超宽则折行（≤3 行）并加高行高。"""
    r0, r1 = rows_range
    c0, c1 = cols_range
    width_px = sum(col_px(config.CARD_COL_WIDTHS.get(get_column_letter(i + 1), 8.43))
                   for i in range(c0, c1 + 1)) - 10
    chosen_size, lines = config.FONT_SIZE_MIN, []
    for size in range(config.FONT_SIZE_BASE, config.FONT_SIZE_MIN - 1, -1):
        if text_px(text, size) <= width_px:
            chosen_size, lines = size, [text]
            break
    if not lines:
        chosen_size = config.FONT_SIZE_MIN
        lines = wrap_text(text, chosen_size, width_px)
        if len(lines) > config.MAX_WRAP_LINES:
            # 实在放不下 3 行时，允许额外行以保证不截断
            pass
    for r in range(r0, r1 + 1):
        cell = ws.cell(r + 1, c0 + 1)
        cell.font = Font(name=config.FONT_NAME, size=chosen_size, bold=bold)
        cell.alignment = align
    max_lines = max(1, len(lines))
    need = max_lines * (chosen_size * 1.45) + 6
    if need > base_height:
        for r in range(r0, r1 + 1):
            cur = ws.row_dimensions[r + 1].height or base_height
            ws.row_dimensions[r + 1].height = max(cur, round(need, 1))
    return chosen_size


def _set_merged(ws, r0: int, c0: int, r1: int, c1: int, text=None,
                align: Alignment = LEFT, size: int = 12, bold: bool = False,
                adaptive: bool = False, base_height: float = 22.0):
    """0 基行列坐标写入合并区域；边框闭合；可选自适应字号/行高。"""
    if r1 > r0 or c1 > c0:
        ws.merge_cells(start_row=r0 + 1, start_column=c0 + 1,
                       end_row=r1 + 1, end_column=c1 + 1)
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            cell = ws.cell(r + 1, c + 1)
            cell.border = BORDER
    top = ws.cell(r0 + 1, c0 + 1)
    if text is not None:
        top.value = text
    if adaptive:
        fit_text(ws, (r0, r1), (c0, c1), to_text(text), align,
                 bold=bold, base_height=base_height)
    else:
        top.font = Font(name=config.FONT_NAME, size=size, bold=bold)
        top.alignment = align


def _setup_gutter(ws, total_rows: int):
    """两卡之间只保留沟槽正中一条竖线，G/H 其余区域填白遮住网格框。"""
    white = PatternFill(fill_type="solid", fgColor="FFFFFF")
    divider = Border(right=THIN)  # G 列右边 = G/H 分界 = 沟槽正中
    for r in range(1, total_rows + 1):
        gc, hc = ws.cell(r, 7), ws.cell(r, 8)
        gc.fill = white
        gc.border = divider
        hc.fill = white
        hc.border = Border()


def _qr_anchor_for(ws, card_start_row: int, left_col: int) -> TwoCellAnchor:
    """二维码铺满右上角 4 行 × 2 列合并格：标准 TwoCellAnchor，起止格分别落在实际行列内。"""
    c0, c1 = left_col + 4, left_col + 5
    r0, r1 = card_start_row, card_start_row + 3
    col_w = [col_width_emu(c0), col_width_emu(c1)]
    row_h = [int((ws.row_dimensions[r0 + i + 1].height or 22.0) * 12700) for i in range(4)]
    w, h = sum(col_w), sum(row_h)
    # 尽量铺满：按短边取正方形，仅留 1px 防裁切
    side = max(1, min(w, h) - 2 * EMU_PER_PX)
    ox, oy = (w - side) // 2, (h - side) // 2

    def locate(offset: int, sizes: List[int], start: int, end: int):
        idx, rem = start, offset
        while idx < end and rem > sizes[idx - start]:
            rem -= sizes[idx - start]
            idx += 1
        return idx, rem

    fc, fx = locate(ox, col_w, c0, c1)
    tc, tx = locate(ox + side, col_w, c0, c1)
    fr, fy = locate(oy, row_h, r0, r1)
    tr, ty = locate(oy + side, row_h, r0, r1)
    return TwoCellAnchor(
        editAs="twoCell",
        _from=AnchorMarker(col=fc, colOff=fx, row=fr, rowOff=fy),
        to=AnchorMarker(col=tc, colOff=tx, row=tr, rowOff=ty),
    )


def _base_row_height(r_in_card: int) -> float:
    if r_in_card == 0:
        return 28.0
    if r_in_card in (1, 2, 3):
        return 24.0
    if r_in_card == 4:
        return 22.0
    if r_in_card in (5, 6):
        return 17.0
    return 20.0


def _setup_sheet(ws, total_rows: int):
    ws.sheet_view.showGridLines = False
    for col, w in config.CARD_COL_WIDTHS.items():
        ws.column_dimensions[col].width = w
    for r in range(1, total_rows + 1):
        ws.row_dimensions[r].height = _base_row_height((r - 1) % config.CARD_ROWS)
    ws.print_area = f"A1:N{total_rows}"
    ws.page_setup.orientation = config.PAGE_ORIENTATION
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = False
    ws.page_setup.scale = config.PAGE_SCALE
    ws.page_margins.left = config.PAGE_MARGIN_LEFT
    ws.page_margins.right = config.PAGE_MARGIN_RIGHT
    ws.page_margins.top = config.PAGE_MARGIN_TOP
    ws.page_margins.bottom = config.PAGE_MARGIN_BOTTOM
    ws.page_margins.header = 0
    ws.page_margins.footer = 0
    ws.print_options.horizontalCentered = True
    ws.print_options.verticalCentered = False
    # 每块 CARD_ROWS 行（2 张卡）显式分页，保证 A4 横向一页两卡
    ws.row_breaks.brk = [Break(id=block * config.CARD_ROWS)
                         for block in range(1, total_rows // config.CARD_ROWS)]
    _setup_gutter(ws, total_rows)


def _draw_card(ws, card_start_row: int, left_col: int, item: Dict, qr_bytes: bytes):
    L = left_col
    c = lambda k: L + k  # 0..5
    r = lambda k: card_start_row + k  # 0..24
    remark = split_manufacturer(item.get("remark"))[0]
    d = parse_date(item.get("date"))
    month = d.month if d else ""
    day = d.day if d else ""
    year = d.year if d else ""
    qty = to_text(item.get("qty"))

    # 标题（0 行）+ 二维码区域（0..3 行 × c4..c5）
    _set_merged(ws, r(0), c(0), r(0), c(3), "物 料 标 示 卡",
                Alignment(horizontal="center", vertical="center"), size=16, bold=True)
    _set_merged(ws, r(0), c(4), r(3), c(5), None, CENTER)

    # 品名
    _set_merged(ws, r(1), c(0), r(1), c(3), f"品名：{to_text(item.get('name'))}",
                LEFT, adaptive=True, base_height=_base_row_height(1))
    # 规格 / 批号
    _set_merged(ws, r(2), c(0), r(2), c(1), f"规格：{to_text(item.get('spec'))}",
                LEFT, adaptive=True, base_height=_base_row_height(2))
    _set_merged(ws, r(2), c(2), r(2), c(3), f"批号：{to_text(item.get('batch'))}",
                LEFT, adaptive=True, base_height=_base_row_height(2))
    # 单位 / 日期
    _set_merged(ws, r(3), c(0), r(3), c(1), f"计量单位：{to_text(item.get('unit'))}",
                LEFT, adaptive=True, base_height=_base_row_height(3))
    _set_merged(ws, r(3), c(2), r(3), c(3), f"日期：{date_str(item.get('date'))}",
                LEFT, size=11)

    if remark:
        _set_merged(ws, r(4), c(0), r(4), c(1), "备注：", LEFT, size=11)
        _set_merged(ws, r(4), c(2), r(4), c(5), remark, LEFT,
                    adaptive=True, base_height=_base_row_height(4))
        hdr = 5
    else:
        hdr = 4

    # 台账表头（两行）
    _set_merged(ws, r(hdr), c(0), r(hdr), c(1), f"{year} 年", CENTER, size=11)
    _set_merged(ws, r(hdr), c(2), r(hdr + 1), c(2), "入库", CENTER, size=11)
    _set_merged(ws, r(hdr), c(3), r(hdr + 1), c(3), "出库", CENTER, size=11)
    _set_merged(ws, r(hdr), c(4), r(hdr + 1), c(4), "结存", CENTER, size=11)
    _set_merged(ws, r(hdr), c(5), r(hdr + 1), c(5), "经手人", CENTER, size=11)
    _set_merged(ws, r(hdr + 1), c(0), r(hdr + 1), c(0), "月", CENTER, size=11)
    _set_merged(ws, r(hdr + 1), c(1), r(hdr + 1), c(1), "日", CENTER, size=11)

    # 登记数据行：首行自动填年月、月日、入库、结存；出库/经手人留空
    first_data = hdr + 2
    vals = [month, day, qty, None, qty, None]
    for k, v in enumerate(vals):
        cell = ws.cell(r(first_data) + 1, c(k) + 1)
        cell.value = v
        cell.font = Font(name=config.FONT_NAME, size=11)
        cell.alignment = CENTER
        cell.border = BORDER
    for rr in range(first_data + 1, config.CARD_ROWS):
        for k in range(6):
            cell = ws.cell(r(rr) + 1, c(k) + 1)
            cell.border = BORDER
            cell.font = Font(name=config.FONT_NAME, size=11)
            cell.alignment = CENTER

    # 二维码按合并格锚定
    qi = XLImage(io.BytesIO(qr_bytes))
    qi.anchor = _qr_anchor_for(ws, card_start_row, L)
    ws.add_image(qi)


def _write_manifest(ws, items: List[Dict]):
    # O 列「生产商」隐藏存档：卡面与清单可见区不显示，但二维码与刷新流程可读取
    ws.append(config.MANIFEST_HEADERS + ["生产商"])
    for cell in ws[1]:
        cell.font = Font(name=config.FONT_NAME, size=11, bold=True)
        cell.alignment = CENTER
    for i, it in enumerate(items, 1):
        ws.append([
            i, to_text(it.get("code")), to_text(it.get("name")), to_text(it.get("spec")),
            to_text(it.get("batch")), date_str(it.get("prod_date")), to_text(it.get("shelf")),
            date_str(it.get("expire")), to_text(it.get("unit")), to_text(it.get("qty")),
            date_str(it.get("date")), to_text(it.get("supplier")), to_text(it.get("handler")),
            split_manufacturer(it.get("remark"))[0],
            to_text(it.get("manufacturer")) or extract_manufacturer(it.get("remark")),
        ])
    for col, width in zip("ABCDEFGHIJKLMN", [6, 12, 34, 18, 14, 13, 11, 13, 10, 12, 13, 18, 10, 46]):
        ws.column_dimensions[col].width = width
    ws.column_dimensions["O"].width = 36
    ws.column_dimensions["O"].hidden = True
    ws.freeze_panes = "A2"


def safe_save(wb, out_path: Path) -> Path:
    """§14：被 WPS/Excel 独占时先写自由备用名，避免直接失败。"""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(out_path)
        return out_path
    except PermissionError:
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        alt = out_path.with_name(f"{out_path.stem}_备用_{stamp}{out_path.suffix}")
        wb.save(alt)
        return alt


def build(items: List[Dict], out_path, date_str_default: Optional[str] = None) -> Path:
    """生成 A4 横向、一页两卡 xlsx + 清单页。"""
    items = [dict(it) for it in items]
    for it in items:
        # 生产商从备注中摘出，独立进入二维码；卡面与清单可见备注不含生产商
        it["manufacturer"] = to_text(it.get("manufacturer")) or extract_manufacturer(it.get("remark"))
        it["remark"] = split_manufacturer(it.get("remark"))[0]
    if date_str_default:
        for it in items:
            it.setdefault("date", date_str_default)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "物料标示卡"
    blocks = max(1, (len(items) + 1) // 2)
    total_rows = blocks * config.CARD_ROWS
    _setup_sheet(ws, total_rows)

    for idx, it in enumerate(items):
        block, side = divmod(idx, 2)
        start_row = block * config.CARD_ROWS
        left_col = 0 if side == 0 else 8  # A 或 I
        _draw_card(ws, start_row, left_col, it, qr_png(it))

    _write_manifest(wb.create_sheet("物料清单"), items)
    return safe_save(wb, Path(out_path))


def _cell_text(ws, row: int, col: int) -> str:
    v = ws.cell(row, col).value
    return "" if v is None else str(v).strip()


def _label_after(cell_text: str, label: str) -> str:
    s = cell_text.strip()
    if s.startswith(label):
        return s[len(label):].strip()
    return s


def _read_card(ws, start_row: int, left_col: int, manifest_row: Dict) -> Dict:
    """从卡面读取核心字段，其余（生产/保质/到期/供应商/经手人）取清单页。"""
    c = lambda k: left_col + k + 1
    r = lambda k: start_row + k + 1
    name = _label_after(_cell_text(ws, r(1), c(0)), "品名：")
    spec = _label_after(_cell_text(ws, r(2), c(0)), "规格：")
    batch = _label_after(_cell_text(ws, r(2), c(2)), "批号：")
    unit = _label_after(_cell_text(ws, r(3), c(0)), "计量单位：")
    date = _label_after(_cell_text(ws, r(3), c(2)), "日期：")
    year_txt = _cell_text(ws, r(4), c(0)) if not _cell_text(ws, r(4), c(2)) else _cell_text(ws, r(5), c(0))
    m = re.search(r"(\d{4})", year_txt)
    year = m.group(1) if m else ""
    remark = ""
    if _cell_text(ws, r(4), c(0)) == "备注：":
        remark = _cell_text(ws, r(4), c(2))
    # 首行登记数据定位：表头为 "入库" 所在行 + 1
    hdr_row = None
    for k in (4, 5):
        if _cell_text(ws, r(k), c(2)) == "入库":
            hdr_row = k
            break
    qty = ""
    if hdr_row is not None:
        qty = _cell_text(ws, r(hdr_row + 2), c(2))
        mm = _cell_text(ws, r(hdr_row + 2), c(0))
        dd = _cell_text(ws, r(hdr_row + 2), c(1))
        if mm and dd and not date:
            date = f"{year}-{int(mm):02d}-{int(dd):02d}" if year else ""
    out = dict(manifest_row)
    out.update({
        "name": name, "spec": spec, "batch": batch, "unit": unit,
        "date": date, "qty": qty, "remark": clean_remark(remark),
    })
    return out


def refresh_qr(out_path) -> Tuple[Path, List[Dict]]:
    """按卡面内容重刷二维码 + 同步清单页，返回 (路径, 卡片字段列表)。"""
    path = Path(out_path)
    wb = openpyxl.load_workbook(path)
    ws = wb["物料标示卡"]
    manifest = wb["物料清单"]
    if manifest.max_column < 15:
        manifest.cell(1, 15).value = "生产商"
        manifest.column_dimensions["O"].width = 36
        manifest.column_dimensions["O"].hidden = True
    m_rows = list(manifest.iter_rows(min_row=2, values_only=True))
    m_headers = [c.value for c in manifest[1]]
    m_key_map = {
        "物料编号": "code", "物料名称": "name", "规格": "spec", "批号": "batch",
        "生产日期": "prod_date", "保质期": "shelf", "到期日": "expire",
        "计量单位": "unit", "数量": "qty", "日期": "date", "供应商": "supplier",
        "经手人": "handler", "备注": "remark", "生产商": "manufacturer",
    }
    total_rows = max(config.CARD_ROWS,
                     int((ws.max_row // config.CARD_ROWS) * config.CARD_ROWS))

    # 清除旧二维码及历史虚线裁切线（仅保留非 4/7/12 列的其他图片）
    kept = []
    for img in ws._images:
        a = img.anchor
        frm_col = getattr(getattr(a, "_from", None), "col", None)
        if frm_col in (4, 7, 12):
            continue
        kept.append(img)
    ws._images = kept

    cards: List[Dict] = []
    for block in range(total_rows // config.CARD_ROWS):
        for side, left_col in enumerate((0, 8)):
            idx = block * 2 + side
            if idx >= len(m_rows):
                continue
            mrow = {m_key_map.get(h, h): v for h, v in zip(m_headers, m_rows[idx])}
            item = _read_card(ws, block * config.CARD_ROWS, left_col, mrow)
            cards.append(item)
            # 同步清单页卡面字段
            row_no = idx + 2
            updates = [
                (2, item.get("code")), (3, item.get("name")), (4, item.get("spec")),
                (5, item.get("batch")), (9, item.get("unit")), (10, item.get("qty")),
                (11, item.get("date")), (14, item.get("remark")),
                (15, item.get("manufacturer")),
            ]
            for col, val in updates:
                manifest.cell(row_no, col).value = val
            qi = XLImage(io.BytesIO(qr_png(item)))
            qi.anchor = _qr_anchor_for(ws, block * config.CARD_ROWS, left_col)
            ws.add_image(qi)
    saved = safe_save(wb, path)
    return saved, cards


def apply_unit_override(out_path, card_index: int, *, unit: Optional[str] = None,
                        qty: Optional[str] = None, spec: Optional[str] = None,
                        remark: Optional[str] = None,
                        manufacturer: Optional[str] = None) -> Path:
    """§12 已知坑处理：build 后直接改卡面与清单页，再 refresh_qr。"""
    wb = openpyxl.load_workbook(out_path)
    ws = wb["物料标示卡"]
    block, side = divmod(card_index, 2)
    left_col = 0 if side == 0 else 8
    r = lambda k: block * config.CARD_ROWS + k + 1
    c = lambda k: left_col + k + 1
    if unit is not None:
        _set_merged(ws, r(3) - 1, c(0) - 1, r(3) - 1, c(1) - 1,
                    f"计量单位：{unit}", LEFT, adaptive=True, base_height=24.0)
    if spec is not None:
        ws.cell(r(2), c(0)).value = f"规格：{spec}"
    if remark is not None:
        if _cell_text(ws, r(4), c(0)) == "备注：":
            ws.cell(r(4), c(2)).value = split_manufacturer(remark)[0]
    if qty is not None:
        hdr_row = 5 if _cell_text(ws, r(4), c(0)) == "备注：" else 4
        ws.cell(r(hdr_row + 2), c(2)).value = qty
        ws.cell(r(hdr_row + 2), c(4)).value = qty
    # 同步清单页
    mr = card_index + 2
    if unit is not None:
        wb["物料清单"].cell(mr, 9).value = unit
    if spec is not None:
        wb["物料清单"].cell(mr, 4).value = spec
    if qty is not None:
        wb["物料清单"].cell(mr, 10).value = qty
    if remark is not None:
        wb["物料清单"].cell(mr, 14).value = split_manufacturer(remark)[0]
    if manufacturer is not None or (remark is not None and extract_manufacturer(remark)):
        mfg = to_text(manufacturer) if manufacturer is not None else extract_manufacturer(remark)
        if mfg:
            mf_ws = wb["物料清单"]
            mf_ws.cell(1, 15).value = "生产商"
            mf_ws.column_dimensions["O"].width = 36
            mf_ws.column_dimensions["O"].hidden = True
            mf_ws.cell(mr, 15).value = mfg
    safe_save(wb, out_path)
    return refresh_qr(out_path)[0]
