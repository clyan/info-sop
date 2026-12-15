"""Drive Excel through COM to verify the management workbook end to end.

Writes a mock material into 01, mock snapshots into 02 (including an out-of-order
backfill and a same-day correction row), forces a full recalculation, then reads back
the formula results and asserts the expected values. Runs against a scratch copy so the
real workbook is untouched.

用法：
  .venv/Scripts/python.exe -X utf8 internal/scripts/verify_workbook.py [工作簿路径]
"""

import shutil
import sys
import time
from datetime import date
from pathlib import Path

import pywintypes
import win32api
import win32com.client
import win32process


ROOT = Path(__file__).resolve().parents[2]
SRC = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else ROOT / "reports" / "防脱洗发水_素材制作与数据管理表_v1.0.xlsx"
SCRATCH = ROOT / "internal" / "tmp" / "e2e_verify.xlsx"
EXCEL_EPOCH = date(1899, 12, 30)
BUSY = -2147418111  # RPC_E_CALL_REJECTED：Excel 启动、重算、保存期间会短暂拒绝 COM 调用


def serial(day):
    """Excel 日期序列值；COM 不接受 date 对象。"""
    return (day - EXCEL_EPOCH).days


def retry(action, attempts=60, delay=0.5):
    for attempt in range(attempts):
        try:
            return action()
        except pywintypes.com_error as error:
            if error.args[0] != BUSY or attempt == attempts - 1:
                raise
            time.sleep(delay)


def header_map(sheet):
    names = retry(lambda: sheet.Rows(1).Value)[0]
    return {name: i for i, name in enumerate(names, 1) if name}


def put(sheet, row, mapping, **values):
    for name, value in values.items():
        retry(lambda v=value, c=mapping[name]: setattr(sheet.Cells(row, c), "Value", v))


def read(sheet, row, col):
    return retry(lambda: sheet.Cells(row, col).Value)


def prop(obj, name):
    return retry(lambda: getattr(obj, name))


def main():
    SCRATCH.unlink(missing_ok=True)
    shutil.copy2(SRC, SCRATCH)
    app = win32com.client.DispatchEx("Excel.Application")
    retry(lambda: setattr(app, "Visible", False))
    retry(lambda: setattr(app, "DisplayAlerts", False))
    failures = []
    try:
        retry(lambda: setattr(app, "AutomationSecurity", 1))
        retry(lambda: app.Version)  # 探测 Excel 就绪
        book = retry(lambda: app.Workbooks.Open(str(SCRATCH), 0))  # UpdateLinks=0
        s1, s2, s3, s4 = (retry(lambda n=n: book.Worksheets(n)) for n in ("01_素材主表", "02_每日数据快照", "03_钩子库", "04_分镜脚本交付表"))
        h1, h2, h3, h4 = header_map(s1), header_map(s2), header_map(s3), header_map(s4)
        assert h1["视频ID(公式)"] == 8, "视频ID 应在 H 列"
        assert h2["更正标记"] == 7, "02 列位不对"
        assert h3["关联视频ID"] == 12, "关联视频ID 应在 L 列"

        # ---- 01 录入一条素材 ----
        spu = "6342511291148651095"
        put(s1, 2, h1, **{
            "SPU ID": spu, "SPU名称": "防脱固发洗发水", "入库日期": serial(date(2026, 12, 15)),
            "钩子代号": "H01", "变体编号": "H01-02", "版本号": "V1", "素材来源类型": "自拍口播",
            "首见日期": serial(date(2026, 12, 13)), "连续上榜天数": 3,
            "复刻潜力(1-5)": 4, "制作难度(1-5)": 2, "素材状态": "待分析",
        })
        # 第二条素材：没有快照，验证「无数据」
        put(s1, 3, h1, **{
            "SPU ID": spu, "SPU名称": "防脱固发洗发水", "入库日期": serial(date(2026, 12, 15)),
            "钩子代号": "H04", "变体编号": "H04-02", "版本号": "V1", "素材来源类型": "自拍口播",
        })
        retry(app.CalculateFullRebuild)
        vid = read(s1, 2, h1["视频ID(公式)"])
        print("视频ID =", vid)
        if vid != "001_1215_H01_V1":
            failures.append(f"视频ID 公式错误：{vid!r}，期望 '001_1215_H01_V1'（素材序号_MMDD_钩子_版本）")
        shown = prop(s1.Cells(2, h1["SPU ID"]), "Text")
        if shown != spu:
            failures.append(f"SPU ID 单元格显示为 {shown!r}，19 位数字被截断")
        if read(s1, 3, h1["视频ID(公式)"]) != "002_1215_H04_V1":
            failures.append("第二条素材视频ID 错误")

        # ---- 02 快照：先写 12-15，再补录 12-14（乱序），再加同日更正行 ----
        put(s2, 2, h2, **{"日期": serial(date(2026, 12, 15)), "视频ID": vid, "CTR%": 15.7, "浅层CVR%": 0.6, "3s完播%": 70.0})
        put(s2, 3, h2, **{"日期": serial(date(2026, 12, 14)), "视频ID": vid, "CTR%": 14.0, "浅层CVR%": 9.0, "3s完播%": 66.0})
        retry(app.CalculateFullRebuild)
        latest_cvr = read(s1, 2, h1["最新CVR(公式)"])
        print("最新CVR（乱序补录）=", latest_cvr, "(期望 0.6：按日期取 12-15，而非行序最后的 12-14)")
        if latest_cvr is None or abs(float(latest_cvr) - 0.6) > 1e-9:
            failures.append(f"最新CVR 取错：{latest_cvr!r}，期望 0.6")
        none_cvr = read(s1, 3, h1["最新CVR(公式)"])
        if none_cvr != "无数据":
            failures.append(f"无快照素材 最新CVR 应为「无数据」，实际 {none_cvr!r}")
        none_score = read(s1, 3, h1["最新评分(公式)"])
        if none_score not in ("", None):
            failures.append(f"无快照素材 评分应为空，实际 {none_score!r}")

        put(s2, 4, h2, **{"日期": serial(date(2026, 12, 15)), "视频ID": vid, "CTR%": 15.7, "浅层CVR%": 0.8, "3s完播%": 71.0, "更正标记": "更正", "备注": "更正 12-15 原记录"})
        retry(app.CalculateFullRebuild)
        latest_cvr2 = read(s1, 2, h1["最新CVR(公式)"])
        print("最新CVR（加同日更正行）=", latest_cvr2, "(期望 0.8：同日取最下面一条)")
        if latest_cvr2 is None or abs(float(latest_cvr2) - 0.8) > 1e-9:
            failures.append(f"同日更正行未被采用：{latest_cvr2!r}，期望 0.8")

        days = read(s1, 2, h1["距入库天数(公式)"])
        score = read(s1, 2, h1["最新评分(公式)"])
        expected_score = round(min(100, 0.8 / 8.95 * 100) * 0.4 + max(0, 7 - days) * 0.3 + 4 * 20 * 0.2 - 2 * 20 * 0.1, 1)
        print(f"距入库天数 = {days}，最新评分 = {score}，期望 {expected_score}")
        if score is None or abs(float(score) - expected_score) > 0.11:
            failures.append(f"评分错误：{score!r}，期望 {expected_score}")

        # ---- 03 钩子库关联 ----
        put(s3, 10, h3, **{"关联视频ID": vid, "状态": "测试中", "首次投放日期": serial(date(2026, 12, 15))})
        retry(app.CalculateFullRebuild)
        hook_3s = read(s3, 10, h3["最新3s完播%(公式)"])
        hook_days = read(s3, 10, h3["在投天数(公式)"])
        print("03 H01-02 最新3s完播 =", hook_3s, "(期望 71.0) 在投天数 =", hook_days)
        if hook_3s is None or abs(float(hook_3s) - 71.0) > 1e-9:
            failures.append(f"03 最新3s完播取错：{hook_3s!r}，期望 71.0")
        if h3["关联视频ID"] != 12:
            failures.append("03 关联视频ID 列位不对")

        # ---- 04 分镜表校验 ----
        put(s4, 2, h4, **{"关联视频ID": vid, "镜头序号": 1, "时间轴": "00:00-00:03", "钩子载体": "组合", "画面描述": "x", "字幕/口播文案": "y", "版权风险提示": "无"})
        put(s4, 3, h4, **{"关联视频ID": "999999_0101_H01_V1", "镜头序号": 1, "时间轴": "00:00-00:03", "钩子载体": "文案", "画面描述": "x", "字幕/口播文案": "y", "版权风险提示": "无"})
        retry(app.CalculateFullRebuild)
        good = retry(lambda: s4.Cells(2, 1).DisplayFormat.Interior.Color)
        bad = retry(lambda: s4.Cells(3, 1).DisplayFormat.Interior.Color)
        print(f"04 填充色 合法ID={good:#x} 非法ID={bad:#x} (期望不同，非法为 #ADCBF8)")
        if good == bad:
            failures.append("04 条件格式未区分合法/非法视频ID")

        # ---- 01 评分<60 红字 ----
        put(s1, 2, h1, **{"素材状态": "淘汰"})
        font_color = retry(lambda: s1.Cells(2, h1["最新评分(公式)"]).DisplayFormat.Font.Color)
        print(f"01 评分 {score} 条件格式字体色 = {font_color:#x} (评分<60 期望 0x0000C0 红色 BGR)")
        if score is not None and float(score) < 60 and font_color != 0x0000C0:
            failures.append(f"评分<60 未触发红字，字体色 {font_color:#x}")

        # ---- 07 拆解结果表 + 03 公式行号（export_workbook.py 写入的内容） ----
        s7 = retry(lambda: book.Worksheets("07_拆解结果表"))
        h7 = header_map(s7)
        if "SPU ID" not in h7 or "变体编号" not in h7:
            failures.append("07 表头缺少 SPU ID / 变体编号")
        else:
            n7 = sum(1 for r in range(2, 200) if read(s7, r, h7["素材名"]))
            spu7 = prop(s7.Cells(2, h7["SPU ID"]), "Text")
            print(f"07 共 {n7} 行；首行 SPU ID 显示为 {spu7!r}")
            if n7 == 0:
                failures.append("07 没有数据行，先运行 export_workbook.py")
            elif spu7 != "6342511291148651095":
                failures.append(f"07 SPU ID 显示为 {spu7!r}，19 位被截断")
        for r in range(2, 12):
            k = prop(s3.Cells(r, h3["在投天数(公式)"]), "Formula")
            m = prop(s3.Cells(r, h3["最新3s完播%(公式)"]), "Formula")
            if f"J{r}\"" not in k or f"L{r}" not in m:
                failures.append(f"03 第 {r} 行公式行号错误：K={k!r} M={m[:40]!r}")
        print("03 K/M 公式行号 2–11 行已核对")

        retry(lambda: book.Close(SaveChanges=False))
    except pywintypes.com_error as error:
        info = error.excepinfo[2] if error.excepinfo else ""
        print(f"COM 调用失败：{info or error.args}")
        return 1
    finally:
        try:
            retry(app.Quit, attempts=5)
        except pywintypes.com_error:
            pass
        try:
            pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
            handle = win32api.OpenProcess(1, False, pid)
            if handle:
                win32api.TerminateProcess(handle, 0)
        except Exception:
            pass
    time.sleep(0.5)
    SCRATCH.unlink(missing_ok=True)
    if failures:
        print("\n❌ 验证失败：")
        for f in failures:
            print("  -", f)
        return 1
    print("\n✅ 全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
