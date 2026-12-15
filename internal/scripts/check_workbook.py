# -*- coding: utf-8 -*-
"""
用 openpyxl 核对管理总表和批次表的结构与数据（不启动 Excel）。
从工作台根目录运行：
  .venv/Scripts/python.exe -X utf8 internal/scripts/check_workbook.py [总表路径]
检查项：8 个 sheet、07 表头与数据、SPU ID 文本、03 钩子库变体与公式行号、00 说明页、批次表。
公式的实际计算结果需要人工在 Excel 里打开确认（文本格式列的公式从 openpyxl 文件打开时可能不自动重算，点一下单元格或按 F9 即可）。
"""
import sys
from pathlib import Path

from openpyxl import load_workbook

import init as x

ROOT = Path(__file__).resolve().parents[2]
MASTER = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else ROOT / "reports" / "防脱洗发水_素材制作与数据管理表_v1.0.xlsx"


def main():
    failures = []

    def check(cond, msg):
        print(("  ✅ " if cond else "  ❌ ") + msg)
        if not cond:
            failures.append(msg)

    wb = load_workbook(MASTER)
    print("== 结构 ==")
    check(wb.sheetnames[-1] == x.SHEET7_NAME and len(wb.sheetnames) == 8, f"8 个 sheet，07 在末尾: {wb.sheetnames[-1]}")

    print(f"== {x.SHEET7_NAME} ==")
    ws = wb[x.SHEET7_NAME]
    check([c.value for c in ws[1]][:len(x.SHEET7_HEADERS)] == x.SHEET7_HEADERS, "表头与 init.SHEET7_HEADERS 一致")
    rows = [r for r in ws.iter_rows(min_row=2, values_only=True) if r[1]]
    check(len(rows) > 0, f"数据行 {len(rows)} 条（0 条时先运行 export_workbook.py）")
    if rows:
        check(isinstance(rows[0][4], str) and rows[0][4].isdigit(), f"SPU ID 是文本: {rows[0][4]!r}")
        check(ws[f"{x.SHEET7_COL['预览标识']}2"].number_format == "@" and ws[f"{x.SHEET7_COL['SPU ID']}2"].number_format == "@",
              "预览标识 / SPU ID 列为文本格式")
        check(hasattr(rows[0][25], "year"), f"拆解日期是日期类型: {rows[0][25]}")
        check(ws.auto_filter.ref is not None, f"筛选范围: {ws.auto_filter.ref}")

    print("== 03 钩子库 ==")
    ws3 = wb[x.SHEET3_NAME]
    variants = {ws3.cell(r, 2).value: r for r in range(2, ws3.max_row + 1) if ws3.cell(r, 2).value}
    check(len(variants) == len(set(variants)), f"变体编号唯一，共 {len(variants)} 个")
    bad_k = [r for r in range(2, ws3.max_row + 1) if ws3.cell(r, 11).value and f"J{r}" not in ws3.cell(r, 11).value]
    bad_m = [r for r in range(2, ws3.max_row + 1) if ws3.cell(r, 13).value and f"L{r}" not in ws3.cell(r, 13).value]
    check(not bad_k and not bad_m, f"K/M 公式行号自检通过（异常行 K={bad_k} M={bad_m}）")
    for code, r in variants.items():
        if ws3.cell(r, 14).value == "大盘拆解":
            check("拆解稿 reports/" in str(ws3.cell(r, 15).value), f"{code} 备注含拆解稿路径")

    print("== 00 说明页 ==")
    ws0 = wb[x.SHEET0_NAME]
    texts = [str(ws0.cell(r, 1).value or "") for r in range(1, ws0.max_row + 1)]
    check(any(t.startswith("【Sheet结构】") and "07" in t for t in texts), "Sheet结构行含 07")

    print("== 批次表 ==")
    if rows:
        periods = sorted({r[0] for r in rows})
        for p in periods:
            path = ROOT / "reports" / p / f"拆解结果表_{p}.xlsx"
            check(path.is_file(), f"{p}: {path.name} 存在")
            if path.is_file():
                wb2 = load_workbook(path)
                check(wb2.sheetnames[:2] == [x.SHEET7_NAME, "组内中位数"], f"{p}: sheet {wb2.sheetnames}")

    print()
    print("✅ 工作簿校验全部通过" if not failures else "❌ 校验失败：\n  - " + "\n  - ".join(failures))
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
