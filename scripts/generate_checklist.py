# -*- coding: utf-8 -*-
"""用 openpyxl 生成《回归验证清单.xlsx》。

数据源：scripts/scenarios_data.py（唯一数据源）。
输出：回归验证清单.xlsx（仓库根目录），并在 deliverables/ 下保留同名副本
工作表：
  1) 回归验证清单 —— 逐条场景（场景编号/模块/场景名称/优先级/自动化或人工/自动化覆盖/最少步骤/预期结果）
  2) 自动化覆盖汇总 —— 按模块统计自动化覆盖情况与总体统计
用法：python scripts/generate_checklist.py
"""
import os
import shutil
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)

from scenarios_data import EXISTING_CASES, MODULES, SCENARIOS

OUT_DIR = os.path.join(ROOT, "deliverables")
OUT_XLSX = os.path.join(ROOT, "回归验证清单.xlsx")
COPY_XLSX = os.path.join(OUT_DIR, "回归验证清单.xlsx")

HEADERS = ["场景编号", "模块", "场景名称", "优先级", "自动化或人工", "自动化覆盖", "最少步骤", "预期结果"]
WIDTHS = [16, 20, 30, 9, 14, 14, 62, 72]

HEAD_FILL = PatternFill("solid", fgColor="1F4E79")
HEAD_FONT = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="微软雅黑", size=10)
ALT_FILL = PatternFill("solid", fgColor="F2F7FB")
AUTO_FILL = PatternFill("solid", fgColor="E8F5E9")
MANUAL_FILL = PatternFill("solid", fgColor="FFF8E1")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
TOP_WRAP = Alignment(horizontal="left", vertical="top", wrap_text=True)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def build_scenarios_sheet(wb):
    """主表：逐条回归场景。"""
    ws = wb.create_sheet("回归验证清单")
    for idx, name in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=idx, value=name)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = CENTER
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(idx)].width = WIDTHS[idx - 1]
    for r, row in enumerate(SCENARIOS, start=2):
        for c, value in enumerate(row, start=1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = CENTER if c in (1, 4, 5, 6) else TOP_WRAP
            if r % 2 == 0:
                cell.fill = ALT_FILL
        mode = row[4]
        if mode == "自动化":
            ws.cell(row=r, column=5).fill = AUTO_FILL
        elif mode == "人工":
            ws.cell(row=r, column=5).fill = MANUAL_FILL
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:H%d" % (len(SCENARIOS) + 1)
    ws.row_dimensions[1].height = 26
    for r in range(2, len(SCENARIOS) + 2):
        ws.row_dimensions[r].height = 96
    return ws


def build_summary_sheet(wb):
    """汇总表：自动化覆盖列的统计（按模块 + 总体）。"""
    ws = wb.create_sheet("自动化覆盖汇总")
    case_map = dict((sid, (cid, trig)) for sid, cid, trig in EXISTING_CASES)
    title = ws.cell(row=1, column=1, value="UAT 回归验证清单 · 自动化覆盖汇总")
    title.font = Font(name="微软雅黑", size=13, bold=True, color="1F4E79")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
    note = ws.cell(row=2, column=1, value="统计口径：每个场景在「自动化或人工」列取值为「自动化」或「人工」；自动化覆盖列取值为「已覆盖」「部分覆盖」或「未覆盖」。统计仅覆盖本清单内的场景。")
    note.font = Font(name="微软雅黑", size=9, color="595959")
    note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=7)
    ws.row_dimensions[2].height = 30

    head = ["模块", "场景数", "自动化", "人工", "已覆盖", "部分覆盖", "未覆盖"]
    for idx, name in enumerate(head, start=1):
        cell = ws.cell(row=4, column=idx, value=name)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = CENTER
        cell.border = BORDER
    for w, i in zip([22, 10, 10, 10, 12, 12, 12], range(1, 8)):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 5
    total = [0, 0, 0, 0, 0, 0]
    for m in MODULES:
        rows = [s for s in SCENARIOS if s[1] == m]
        auto = len([s for s in rows if s[4] == "自动化"])
        manual = len([s for s in rows if s[4] == "人工"])
        full = len([s for s in rows if s[5] == "已覆盖"])
        part = len([s for s in rows if s[5] == "部分覆盖"])
        none = len([s for s in rows if s[5] == "未覆盖"])
        for c, value in enumerate([m, len(rows), auto, manual, full, part, none], start=1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = CENTER if c > 1 else TOP_WRAP
        total[0] += len(rows); total[1] += auto; total[2] += manual
        total[3] += full; total[4] += part; total[5] += none
        r += 1
    for c, value in enumerate(["合计", total[0], total[1], total[2], total[3], total[4], total[5]], start=1):
        cell = ws.cell(row=r, column=c, value=value)
        cell.font = Font(name="微软雅黑", size=10, bold=True)
        cell.fill = PatternFill("solid", fgColor="DDEBF7")
        cell.border = BORDER
        cell.alignment = CENTER if c > 1 else TOP_WRAP
    total_row = r
    r += 2

    ws.cell(row=r, column=1, value="总体统计").font = Font(name="微软雅黑", size=11, bold=True, color="1F4E79")
    r += 1
    auto_total = total[1]
    manual_total = total[2]
    rate = auto_total * 100.0 / total[0] if total[0] else 0.0
    covered_total = total[3] + total[4]
    cover_rate = covered_total * 100.0 / total[0] if total[0] else 0.0
    stats = [
        ("场景总数", total[0], "条"),
        ("覆盖模块数", len(MODULES), "个"),
        ("自动化场景数", auto_total, "条"),
        ("人工验证场景数", manual_total, "条"),
        ("自动化占比", "%.1f%%" % rate, "自动化场景数 / 场景总数"),
        ("已有自动化用例覆盖（已覆盖+部分覆盖）", covered_total, "条"),
        ("自动化用例覆盖率", "%.1f%%" % cover_rate, "（已覆盖+部分覆盖）/ 场景总数"),
        ("尚未被自动化覆盖（需人工验证）", total[5], "条"),
    ]
    for idx, name in enumerate(["统计项", "数值", "口径说明"], start=1):
        cell = ws.cell(row=r, column=idx, value=name)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = CENTER
        cell.border = BORDER
    r += 1
    for name, value, memo in stats:
        for c, v in enumerate([name, value, memo], start=1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = TOP_WRAP if c != 2 else CENTER
        r += 1

    r += 1
    ws.cell(row=r, column=1, value="场景与既有自动化用例对应关系").font = Font(name="微软雅黑", size=11, bold=True, color="1F4E79")
    r += 1
    for idx, name in enumerate(["场景编号", "模块", "场景名称", "既有自动化用例编号", "执行方式"], start=1):
        cell = ws.cell(row=r, column=idx, value=name)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = CENTER
        cell.border = BORDER
    for c, w in zip(range(1, 6), [16, 20, 30, 22, 20]):
        ws.column_dimensions[get_column_letter(c)].width = max(ws.column_dimensions[get_column_letter(c)].width or 0, w)
    r += 1
    for sid, cid, trig in EXISTING_CASES:
        row = next(s for s in SCENARIOS if s[0] == sid)
        for c, v in enumerate([sid, row[1], row[2], cid, trig], start=1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = TOP_WRAP if c == 3 else CENTER
        r += 1
    return ws


def main():
    if not os.path.isdir(OUT_DIR):
        os.makedirs(OUT_DIR)
    wb = Workbook()
    wb.remove(wb.active)
    build_scenarios_sheet(wb)
    build_summary_sheet(wb)
    wb.save(OUT_XLSX)
    shutil.copyfile(OUT_XLSX, COPY_XLSX)
    print("scenarios:", len(SCENARIOS))
    print("modules:", len(MODULES))
    print("saved:", OUT_XLSX)


if __name__ == "__main__":
    main()