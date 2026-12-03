# -*- coding: utf-8 -*-
"""《回归验证清单.xlsx》自检脚本。

断言项：
  1) 场景总数 >= 9
  2) 每行「自动化或人工」已填，取值属于 自动化 / 人工
  3) 每行「最少步骤」与「预期结果」非空
  4) 9 个模块齐全，且每个模块至少 1 个场景
  5) 「自动化覆盖」列已填，取值属于 已覆盖 / 部分覆盖 / 未覆盖
  6) 汇总表统计与主表一致

全部通过打印 VERIFY_OK 并退出 0；任一失败打印 VERIFY_FAIL 并退出 1。
用法：python scripts/verify.py [可选的 xlsx 路径]
"""
import os
import sys

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DEFAULT_XLSX = os.path.join(ROOT, "回归验证清单.xlsx")
COPY_XLSX = os.path.join(ROOT, "deliverables", "回归验证清单.xlsx")
XLSX = DEFAULT_XLSX

EXPECTED_MODULES = [
    "登录与权限",
    "会员 360",
    "SOP 执行",
    "匹配推荐",
    "招商报价与审批",
    "电子签",
    "活动报名与签到",
    "知识问答带出处",
    "驾驶舱指标",
]

REQUIRED_HEADERS = ["场景编号", "模块", "场景名称", "自动化或人工", "最少步骤", "预期结果"]
MODE_VALUES = ("自动化", "人工")
COVER_VALUES = ("已覆盖", "部分覆盖", "未覆盖")

results = []


def check(name, expected, actual, ok, detail=""):
    results.append((name, expected, actual, ok))
    status = "PASS" if ok else "FAIL"
    print("[%s] %s | expected=%s | actual=%s %s" % (status, name, expected, actual, detail))


def text_of(value):
    if value is None:
        return ""
    return str(value).strip()


def main(xlsx_path=None):
    global XLSX
    if xlsx_path:
        XLSX = xlsx_path
    if not os.path.isfile(XLSX):
        print("[FAIL] workbook_exists | expected=存在 | actual=缺失 | path=%s" % XLSX)
        print("VERIFY_FAIL")
        return 1
    check("workbook_exists", "存在", "存在", True)
    import hashlib
    if os.path.isfile(COPY_XLSX):
        h1 = hashlib.sha256(open(XLSX, "rb").read()).hexdigest()
        h2 = hashlib.sha256(open(COPY_XLSX, "rb").read()).hexdigest()
        check("deliverables_copy_identical", "sha256 一致", "一致" if h1 == h2 else "不一致", h1 == h2)
    else:
        check("deliverables_copy_identical", "存在", "缺失", False)
    wb = load_workbook(XLSX, data_only=True)
    if "回归验证清单" not in wb.sheetnames:
        print("[FAIL] sheet_present | expected=回归验证清单 | actual=%s" % wb.sheetnames)
        print("VERIFY_FAIL")
        return 1
    ws = wb["回归验证清单"]
    headers = [text_of(c.value) for c in ws[1]]
    missing = [h for h in REQUIRED_HEADERS if h not in headers]
    check("required_columns_present", "0 缺失", "%d 缺失" % len(missing), not missing, str(missing))

    col = {}
    for idx, name in enumerate(headers):
        if name and name not in col:
            col[name] = idx
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r is None:
            continue
        if all(v is None or text_of(v) == "" for v in r):
            continue
        rows.append(r)
    total = len(rows)
    check("scenario_count_at_least_9", ">=9", total, total >= 9)

    def cell(row, name):
        i = col.get(name, -1)
        if i < 0 or i >= len(row):
            return ""
        return text_of(row[i])

    bad_mode = []
    for r in rows:
        v = cell(r, "自动化或人工")
        if v == "" or v not in MODE_VALUES:
            bad_mode.append(cell(r, "场景编号") or "?")
    check("mode_filled_and_valid", "0 行异常", "%d 行异常" % len(bad_mode), not bad_mode, str(bad_mode))

    bad_steps = []
    bad_expect = []
    for r in rows:
        sid = cell(r, "场景编号") or "?"
        if len(cell(r, "最少步骤")) == 0:
            bad_steps.append(sid)
        if len(cell(r, "预期结果")) == 0:
            bad_expect.append(sid)
    check("min_steps_not_empty", "0 行为空", "%d 行为空" % len(bad_steps), not bad_steps, str(bad_steps))
    check("expected_result_not_empty", "0 行为空", "%d 行为空" % len(bad_expect), not bad_expect, str(bad_expect))

    bad_cover = []
    for r in rows:
        v = cell(r, "自动化覆盖")
        if v == "" or v not in COVER_VALUES:
            bad_cover.append(cell(r, "场景编号") or "?")
    check("automation_coverage_filled", "0 行异常", "%d 行异常" % len(bad_cover), not bad_cover, str(bad_cover))

    seen = []
    for r in rows:
        m = cell(r, "模块")
        if m not in seen:
            seen.append(m)
    missing_mod = [m for m in EXPECTED_MODULES if m not in seen]
    check("all_9_modules_present", "0 缺失", "%d 缺失" % len(missing_mod), not missing_mod, str(missing_mod))
    empty_mod = [m for m in EXPECTED_MODULES if not len([r for r in rows if cell(r, "模块") == m])]
    check("each_module_has_scenario", "0 模块为空", "%d 模块为空" % len(empty_mod), not empty_mod, str(empty_mod))

    dup_ids = []
    idcount = {}
    for r in rows:
        sid = cell(r, "场景编号")
        idcount[sid] = idcount.get(sid, 0) + 1
    for sid, n in idcount.items():
        if n > 1:
            dup_ids.append(sid)
    check("scenario_id_unique", "0 重复", "%d 重复" % len(dup_ids), not dup_ids, str(dup_ids))

    if "自动化覆盖汇总" not in wb.sheetnames:
        print("[FAIL] summary_sheet_present | expected=自动化覆盖汇总 | actual=缺失")
        results.append(("summary_sheet_present", "存在", "缺失", False))
    else:
        ss = wb["自动化覆盖汇总"]
        grid = [[text_of(val) for val in row] for row in ss.iter_rows(values_only=True)]
        total_row = None
        for row in grid:
            if row and row[0] == "合计":
                total_row = row
                break
        auto_cnt = len([r for r in rows if cell(r, "自动化或人工") == "自动化"])
        manual_cnt = len([r for r in rows if cell(r, "自动化或人工") == "人工"])
        ok_summary = total_row is not None and total_row[1] == str(total) and total_row[2] == str(auto_cnt) and total_row[3] == str(manual_cnt)
        tv = [text_of(x) for x in (total_row[1:4] if total_row else ["?", "?", "?"])]
        check("summary_totals_match_main_table", "总数/自动化/人工=%d/%d/%d" % (total, auto_cnt, manual_cnt),
              "总数/自动化/人工=%s/%s/%s" % (tv[0], tv[1], tv[2]), ok_summary)
        mod_rows = [row for row in grid if row and row[0] in EXPECTED_MODULES and len(row) >= 7]
        ok_mod = len(mod_rows) == len(EXPECTED_MODULES) and all(int(row[1]) >= 1 for row in mod_rows)
        check("summary_module_rows", "%d 行且每行场景数>=1" % len(EXPECTED_MODULES), "%d 行" % len(mod_rows), ok_mod)

    ok = all(item[3] for item in results)
    print("checks_total:", len(results))
    print("checks_failed:", len([item for item in results if not item[3]]))
    print("scenarios:", total)
    print("modules:", len(seen))
    print("automation:", len([r for r in rows if cell(r, "自动化或人工") == "自动化"]), "manual:", len([r for r in rows if cell(r, "自动化或人工") == "人工"]))
    print("VERIFY_OK" if ok else "VERIFY_FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else None))