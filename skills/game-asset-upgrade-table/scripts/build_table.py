"""
build_table.py  —  游戏美术资源升级表生成核心脚本
依赖：openpyxl, Pillow
安装：py -3 -m pip install openpyxl Pillow

用法：
    from build_table import build_upgrade_table, summarize
    out = build_upgrade_table(game_folder, game_name, theme_keywords, ref_images, modules)
"""

import os
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from PIL import Image as PILImage


# ── 颜色常量 ───────────────────────────────────────────────────────────────────
C_GOLD  = 'FFD700'
C_AMBER = 'FFF3CC'
C_LTGRN = 'F5FFF5'
P_COLOR = {'P1': 'CC0000', 'P2': 'CC6600', 'P3': '1A6E1A'}


def _mk_border(color='B8960C'):
    s = Side(style='thin', color=color)
    return Border(left=s, right=s, top=s, bottom=s)


def _resize(src, dst, max_w, max_h):
    """等比缩放图片至 max_w×max_h 以内，保存为 PNG，返回 (dst, new_w, new_h)。"""
    img = PILImage.open(src)
    if img.mode in ('RGBA', 'LA'):
        bg = PILImage.new('RGB', img.size, (255, 255, 255))
        bg.paste(img, mask=img.split()[-1])
        img = bg
    else:
        img = img.convert('RGB')
    w, h = img.size
    ratio = min(max_w / w, max_h / h)
    nw, nh = max(1, int(w * ratio)), max(1, int(h * ratio))
    img.resize((nw, nh), PILImage.LANCZOS).save(dst, 'PNG')
    return dst, nw, nh


def _px_to_pt(px):
    """像素转 Excel 行高单位（points）。"""
    return px * 0.75


def build_upgrade_table(
    game_folder: str,
    game_name: str,
    theme_keywords: str,
    ref_images: list,
    modules: list,
    title_bg: str = '1B3A1B',
    header_bg: str = '2E6B2E',
) -> str:
    """
    生成游戏美术资源升级表 xlsx 文件。

    参数
    ----
    game_folder     : 游戏根目录（含【老游戏截图】和【期望游戏效果图】子文件夹）
    game_name       : 游戏名称，用于标题和输出文件名
    theme_keywords  : 新主题关键词，用 | 分隔各条目
    ref_images      : 期望效果图列表，每项为
                      (文件名, 临时名, 锚点列字母, max_w, max_h)
    modules         : 模块列表，每项为
                      (编号, 模块名, 截图文件名或None, 老版特征, 新主题方向, 优先级)
    title_bg        : 标题行背景色（十六进制，不含#）
    header_bg       : 列标题行背景色

    返回
    ----
    str : 生成的 xlsx 文件路径
    """
    old_dir  = os.path.join(game_folder, '老游戏截图')
    ref_dir  = os.path.join(game_folder, '期望游戏效果图')
    tmp_dir  = os.path.join(game_folder, '_tmp_imgs')
    out_path = os.path.join(game_folder, f'{game_name}_资源升级表.xlsx')
    os.makedirs(tmp_dir, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = '老→新 资源对比（截图版）'

    # 列宽
    for col, w in zip('ABCDEF', [6, 24, 40, 44, 54, 10]):
        ws.column_dimensions[col].width = w

    BORDER   = _mk_border()
    CENTER   = Alignment(horizontal='center', vertical='center', wrap_text=True)
    WRAP_TOP = Alignment(wrap_text=True, vertical='top')

    # ── ROW 1：大标题 ──────────────────────────────────────────────────────────
    ws.row_dimensions[1].height = 44
    ws.merge_cells('A1:F1')
    c = ws['A1']
    c.value     = f'🎮  {game_name} 美术升级  ——  老游戏截图 vs 新主题设计方向'
    c.font      = Font(name='Arial', size=17, bold=True, color=C_GOLD)
    c.fill      = PatternFill('solid', start_color=title_bg)
    c.alignment = CENTER

    # ── ROW 2：参考图说明 ──────────────────────────────────────────────────────
    ws.row_dimensions[2].height = 28
    ws.merge_cells('A2:F2')
    c = ws['A2']
    c.value     = '★  新主题目标风格参考图  —  美术请以此图为整体调性基准'
    c.font      = Font(name='Arial', size=12, bold=True, color=C_GOLD)
    c.fill      = PatternFill('solid', start_color='2A4A2A')
    c.alignment = CENTER

    # ── ROW 3：期望效果图（并排嵌入） ─────────────────────────────────────────
    ws.merge_cells('A3:F3')
    ws.merge_cells('A4:F4')
    ws.row_dimensions[4].height = 6

    ref_max_h = 0
    for fname, tmp_name, anchor_col, mw, mh in ref_images:
        src = os.path.join(ref_dir, fname)
        if not os.path.exists(src):
            continue
        dst, nw, nh = _resize(src, os.path.join(tmp_dir, tmp_name), mw, mh)
        xi = XLImage(dst)
        xi.width, xi.height = nw, nh
        ws.add_image(xi, f'{anchor_col}3')
        ref_max_h = max(ref_max_h, nh)

    ws.row_dimensions[3].height = _px_to_pt(ref_max_h) + 4 if ref_max_h else 200

    # ── ROW 5：新主题关键词 ────────────────────────────────────────────────────
    ws.row_dimensions[5].height = 90
    ws.merge_cells('A5:F5')
    c = ws['A5']
    kw = theme_keywords.replace(' | ', '\n').replace('|', '\n')
    c.value     = f'新主题核心关键词（以参考图为准）：\n{kw}'
    c.font      = Font(name='Arial', size=10, color='3A2500')
    c.fill      = PatternFill('solid', start_color=C_AMBER)
    c.alignment = Alignment(wrap_text=True, vertical='center')

    # ── ROW 6：分区说明 ────────────────────────────────────────────────────────
    ws.row_dimensions[6].height = 30
    ws.merge_cells('A6:F6')
    c = ws['A6']
    c.value     = '▼  老游戏现状截图（逐模块）  —  对照上方参考图，按右侧描述完成美术替换'
    c.font      = Font(name='Arial', size=11, bold=True, color='FFFFFF')
    c.fill      = PatternFill('solid', start_color='3E6E1E')
    c.alignment = CENTER

    # ── ROW 7：列标题 ──────────────────────────────────────────────────────────
    ws.row_dimensions[7].height = 32
    HDR_FILL = PatternFill('solid', start_color=header_bg)
    for col, txt in enumerate([
        '#', '模块名称', '老游戏截图（实拍）',
        '老游戏现状 · 关键视觉特征',
        '新主题升级方向 · 改法说明（已对照参考图校正）',
        '优先级'
    ], 1):
        c = ws.cell(row=7, column=col, value=txt)
        c.font      = Font(name='Arial', size=11, bold=True, color='FFFFFF')
        c.fill      = HDR_FILL
        c.alignment = CENTER
        c.border    = BORDER

    # ── ROW 8+：模块数据 ───────────────────────────────────────────────────────
    DATA_START  = 8
    IMG_MAX_W   = 290
    IMG_MAX_H   = 220
    ROW_DEFAULT = 85

    for i, (num, name, screenshot, old_feat, new_dir_txt, prio) in enumerate(modules):
        row      = DATA_START + i
        alt_fill = PatternFill('solid', start_color=C_LTGRN if i % 2 == 0 else 'FFFFFF')

        def _cell(col, val, bold=False, italic=False, color='000000'):
            c = ws.cell(row=row, column=col, value=val)
            c.font   = Font(name='Arial', size=10, bold=bold, italic=italic, color=color)
            c.fill   = alt_fill
            c.border = BORDER
            return c

        c = _cell(1, num, bold=True);  c.alignment = CENTER
        c = _cell(2, name, bold=True); c.alignment = WRAP_TOP
        c = _cell(3, '' if screenshot else '⚠️ 待补截图',
                  italic=not screenshot, color='000000' if screenshot else '888888')
        c.alignment = CENTER
        c = _cell(4, old_feat);      c.alignment = WRAP_TOP
        c = _cell(5, new_dir_txt);   c.alignment = WRAP_TOP

        c = ws.cell(row=row, column=6, value=prio)
        c.font      = Font(name='Arial', size=11, bold=True, color='FFFFFF')
        c.fill      = PatternFill('solid', start_color=P_COLOR.get(prio, '888888'))
        c.alignment = CENTER
        c.border    = BORDER

        ws.row_dimensions[row].height = ROW_DEFAULT

        if screenshot:
            src = os.path.join(old_dir, screenshot)
            if os.path.exists(src):
                dst, nw, nh = _resize(src, os.path.join(tmp_dir, f'old_{i:03d}.png'),
                                      IMG_MAX_W, IMG_MAX_H)
                xi = XLImage(dst)
                xi.width, xi.height = nw, nh
                ws.add_image(xi, f'C{row}')
                ws.row_dimensions[row].height = max(_px_to_pt(nh) + 6, ROW_DEFAULT)

    wb.save(out_path)
    return out_path


def summarize(modules: list) -> tuple:
    """
    统计模块数量。

    返回
    ----
    (total, with_screenshot, no_screenshot, priority_counts)
    """
    total     = len(modules)
    with_shot = sum(1 for m in modules if m[2])
    no_shot   = total - with_shot
    p_counts  = {}
    for m in modules:
        p_counts[m[5]] = p_counts.get(m[5], 0) + 1
    return total, with_shot, no_shot, p_counts
