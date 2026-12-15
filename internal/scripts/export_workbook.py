# -*- coding: utf-8 -*-
"""
把数据库里的拆解结果导出到 Excel：
  1. 每期批次表 reports/<区间>/拆解结果表_<区间>.xlsx（07 + 组内中位数 + 前3秒 + 主体抽样）
  2. 管理总表的 07_拆解结果表（整表重写）和 03_钩子库 中脚本管理的行（按变体编号定位，只写非公式列，再按行重算公式）
从工作台根目录运行：
  .venv/Scripts/python.exe -X utf8 internal/scripts/export_workbook.py --period 20261211-20261213
  .venv/Scripts/python.exe -X utf8 internal/scripts/export_workbook.py --period 20261211-20261213 --no-master   # 只出批次表
写总表前先备份 .backup_日期；总表被 Excel 打开时直接报错退出。
"""
import argparse
import json
import shutil
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook

from db_schema import DB_PATH, ROOT, HOOK_TYPES, checkpoint, connect, init_db
import init as xlsx
from teardown_store import group_stats

DEFAULT_MASTER = ROOT / "reports" / "防脱洗发水_素材制作与数据管理表_v1.0.xlsx"
SHEET7 = xlsx.SHEET7_HEADERS
MEDIAN_HEADERS = ["指标", "防脱洗发水组中位数", "样本数"]
FRAME_HEADERS = ["素材名", "时间点", "画面和字幕", "在开头的作用", "关键帧"]
SEGMENT_HEADERS = ["素材名", "时间点", "看到的内容", "段落功能", "关键帧"]
MEDIAN_LABELS = (("ctr", "CTR%"), ("cvr_shallow", "浅层CVR%"), ("complete_3s", "3s完播%"), ("swipe_3s", "3s快滑%"), ("avg_play_seconds", "平均播放时长(s)"))


# ---------- 查询 ----------

def teardown_rows(conn, period_id=None):
    """07 表的行，字段名与 SHEET7_HEADERS 一致。"""
    sql = """SELECT t.*, v.preview_key, v.local_video, e.product_name, e.account, e.spu_id, e.source, e.export_file, e.row_number,
                    e.ctr, e.cvr_shallow, e.complete_3s, e.swipe_3s, e.avg_play_seconds
             FROM teardowns t JOIN videos v ON v.video_id = t.video_id
             JOIN leaderboard_entries e ON e.entry_id = t.leaderboard_entry_id"""
    rows = conn.execute(sql + (" WHERE t.period_id = ?" if period_id else "") + " ORDER BY t.period_id, t.rank",
                        (period_id,) if period_id else ()).fetchall()
    medians = {}
    result = []
    for r in rows:
        r = dict(r)
        if r["period_id"] not in medians:
            medians[r["period_id"]] = group_stats(conn, r["period_id"])
        med = medians[r["period_id"]]
        result.append({
            "区间": r["period_id"], "素材名": r["asset_name"], "预览标识": r["preview_key"], "商品短名": r["product_short_name"],
            "SPU ID": str(r["spu_id"]), "视频号": r["account"], "榜单排名": r["rank"], "类目排名": r["category_rank"],
            "钩子代号": r["hook_code"], "变体编号": r["hook_variant"], "钩子载体": r["hook_carrier"], "开场类型": r["opening_type"],
            "产品首现(秒)": r["product_first_seen_seconds"], "CTR%": r["ctr"], "浅层CVR%": r["cvr_shallow"], "3s完播%": r["complete_3s"],
            "组中位CTR%": med["ctr"], "组中位CVR%": med["cvr_shallow"], "组中位3s完播%": med["complete_3s"],
            "复刻潜力(1-5)": r["replica_potential"], "制作难度(1-5)": r["production_difficulty"], "复刻状态": r["replica_status"],
            "关联视频ID": r["related_video_id"], "一句话结论": r["conclusion"], "拆解稿路径": r["md_path"],
            "拆解日期": date.fromisoformat(r["created_at"][:10]),
        })
    return result


def frames_rows(conn, period_id):
    return conn.execute(
        """SELECT t.asset_name, f.t_start, f.t_end, f.caption, f.role, f.asset_path FROM teardown_frames f
           JOIN teardowns t ON t.teardown_id = f.teardown_id WHERE t.period_id = ? ORDER BY t.rank, f.seq""", (period_id,)).fetchall()


def segments_rows(conn, period_id):
    return conn.execute(
        """SELECT t.asset_name, s.t_list, s.content, s.function, s.asset_path, s.image_label FROM teardown_segments s
           JOIN teardowns t ON t.teardown_id = s.teardown_id WHERE t.period_id = ? ORDER BY t.rank, s.seq""", (period_id,)).fetchall()


# ---------- 写法 ----------

def fmt_ts(seconds):
    total_centi = int(round(float(seconds) * 100))
    minutes, centi = divmod(total_centi, 6000)
    sec, cs = divmod(centi, 100)
    return f"{minutes:02d}:{sec:02d}" if cs == 0 else f"{minutes:02d}:{sec:02d}.{cs:02d}"


def write_table(ws, rows, headers, first_row=2):
    """按表头名写 dict 行，或按顺序写 tuple 行。"""
    for r, row in enumerate(rows, first_row):
        values = [row.get(h) for h in headers] if isinstance(row, dict) else list(row)
        for c, value in enumerate(values, 1):
            cell = ws.cell(r, c, value)
            cell.alignment = xlsx.WRAP
            cell.border = xlsx.THIN


def write_sheet7(ws, rows):
    xlsx.clear_data(ws)
    write_table(ws, rows, SHEET7)
    ws.auto_filter.ref = f"A1:{xlsx.get_column_letter(len(SHEET7))}{max(len(rows) + 1, 2)}"


def build_period_workbook(conn, period_id, out_path):
    wb = Workbook()
    wb.remove(wb.active)
    ws7 = xlsx.build_sheet7(wb)
    write_sheet7(ws7, teardown_rows(conn, period_id))

    med = group_stats(conn, period_id)
    wsm = xlsx.make_sheet(wb, "组内中位数", MEDIAN_HEADERS, [22, 22, 10], tab_color="2E75B6")
    write_table(wsm, [(label, med[key], med["n"]) for key, label in MEDIAN_LABELS], MEDIAN_HEADERS)

    wsf = xlsx.make_sheet(wb, "前3秒", FRAME_HEADERS, [28, 14, 60, 40, 40], tab_color="2E75B6")
    write_table(wsf, [(r["asset_name"], fmt_ts(r["t_start"]) + (f"–{fmt_ts(r['t_end'])}" if r["t_end"] is not None else ""),
                       r["caption"], r["role"], r["asset_path"] or "") for r in frames_rows(conn, period_id)], FRAME_HEADERS)

    wss = xlsx.make_sheet(wb, "主体抽样", SEGMENT_HEADERS, [28, 18, 60, 36, 40], tab_color="2E75B6")
    write_table(wss, [(r["asset_name"], "、".join(fmt_ts(x) for x in json.loads(r["t_list"])), r["content"], r["function"],
                       f"{r['image_label']} {r['asset_path']}" if r["asset_path"] else "") for r in segments_rows(conn, period_id)], SEGMENT_HEADERS)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return len(wb.sheetnames)


# ---------- 主工作簿 ----------

def ensure_master_ready(master):
    lock = master.with_name(f"~${master.name}")
    if lock.exists():
        raise RuntimeError(f"总表正在 Excel 中打开（发现锁文件 {lock.name}），请关闭后重试")
    if not master.is_file():
        raise RuntimeError(f"总表不存在：{master}")


def backup_master(master):
    backup = master.with_name(f"{master.stem}.backup_{date.today():%Y%m%d}{master.suffix}")
    if not backup.exists():
        shutil.copy2(master, backup)
        return backup
    return None


def update_sheet0(ws):
    for row in ws.iter_rows(min_row=1, max_col=1):
        cell = row[0]
        if isinstance(cell.value, str) and cell.value.startswith("【Sheet结构】") and "07拆解结果表" not in cell.value:
            cell.value += "｜07拆解结果表=大盘拆解汇总(脚本导出，只读)"
            cell.alignment = xlsx.WRAP


def write_hooks(ws, conn):
    """03 表：按变体编号定位脚本管理的行，只写非公式列；新建行追加到末尾；最后对全表做公式行号自检。"""
    headers = {c.value: i for i, c in enumerate(ws[1], 1) if c.value}
    col = {name: xlsx.get_column_letter(i) for name, i in headers.items()}
    variant_col = headers["变体编号"]
    existing = {}
    last_row = 1
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, variant_col).value
        if v not in (None, ""):
            existing[str(v).strip()] = r
            last_row = max(last_row, r)

    rows = conn.execute(
        "SELECT * FROM hook_library WHERE managed_by IN ('script', 'seed') ORDER BY variant_code").fetchall()
    written = appended = 0
    for h in rows:
        r = existing.get(h["variant_code"])
        is_new = r is None
        if is_new:
            r = last_row + 1
            last_row = r
            appended += 1
        values = {
            "钩子代号": h["hook_code"], "变体编号": h["variant_code"], "类型名称": h["type_name"], "文案/要素": h["elements"],
            "钩子载体": h["carrier"], "触发点": h["triggers"], "复刻要点": h["replica_points"], "适用SPU类型": h["spu_type"],
            "状态": "候选" if is_new else None,  # 已有行的状态由用户维护，脚本不改
            "关联视频ID": h["related_video_id"], "来源": h["source"], "备注": h["note"],
        }
        if h["first_launch_date"]:
            values["首次投放日期"] = date.fromisoformat(h["first_launch_date"])
        for name, value in values.items():
            if value is not None and name in headers:
                c = ws[f"{col[name]}{r}"]
                c.value = value
                c.alignment = xlsx.WRAP
                c.border = xlsx.THIN
        ws[f"{col['变体编号']}{r}"].number_format = "@"
        ws[f"{col['关联视频ID']}{r}"].number_format = "@"
        xlsx.fill_formula(ws, col["在投天数(公式)"], xlsx.SHEET3_FORMULA_DAYS, r, r)
        xlsx.fill_formula(ws, col["最新3s完播%(公式)"], xlsx.SHEET3_FORMULA_3S, r, r)
        conn.execute("UPDATE hook_library SET sheet_row = ? WHERE variant_code = ?", (r, h["variant_code"]))
        written += 1

    # 公式行号自检：K/M 列有公式的格子必须等于按本行号生成的模板，否则覆盖
    fixed = 0
    checked = 0
    templates = (("在投天数(公式)", xlsx.SHEET3_FORMULA_DAYS), ("最新3s完播%(公式)", xlsx.SHEET3_FORMULA_3S))
    for r in range(2, ws.max_row + 1):
        for fcol, template in templates:
            cell = ws[f"{col[fcol]}{r}"]
            if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                continue
            checked += 1
            correct = template.replace("{r}", str(r))
            if cell.value != correct:
                cell.value = correct
                fixed += 1
                print(f"  🔧 03!{col[fcol]}{r} 公式已按行号修正")
    print(f"03 钩子库：写入 {written} 行（新增 {appended}），公式自检 {checked} 格，修正 {fixed} 格")
    return written, appended


def update_master(conn, master, period_id=None):
    ensure_master_ready(master)
    backup = backup_master(master)
    if backup:
        print(f"已备份：{backup.name}")
    try:
        wb = load_workbook(master)
    except PermissionError:
        raise RuntimeError(f"总表无法写入（可能正在 Excel 中打开）：{master}")
    if xlsx.SHEET7_NAME not in wb.sheetnames:
        xlsx.build_sheet7(wb)
    else:
        ws7 = wb[xlsx.SHEET7_NAME]
        actual = [c.value for c in ws7[1]]
        if actual[:len(SHEET7)] != SHEET7:
            raise RuntimeError(f"总表 {xlsx.SHEET7_NAME} 表头与当前定义不一致，先运行 init.py --upgrade {master}")
    write_sheet7(wb[xlsx.SHEET7_NAME], teardown_rows(conn, None))   # 07 永远写全量，跨区间累积
    update_sheet0(wb[xlsx.SHEET0_NAME])
    write_hooks(wb[xlsx.SHEET3_NAME], conn)
    try:
        wb.save(master)
    except PermissionError:
        raise RuntimeError(f"总表保存失败（可能正在 Excel 中打开）：{master}")
    print(f"✅ 总表已更新：{master.name}（07 共 {len(teardown_rows(conn, None))} 行）")


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--period", help="只导出该区间的批次表；总表 07 始终写全量")
    parser.add_argument("--db", type=Path, default=DB_PATH)
    parser.add_argument("--master", type=Path, default=DEFAULT_MASTER)
    parser.add_argument("--no-master", action="store_true", help="不动总表，只出批次表")
    parser.add_argument("--no-period-file", action="store_true", help="不出批次表，只更新总表")
    args = parser.parse_args()

    conn = connect(args.db)
    init_db(conn)
    periods = [args.period] if args.period else [r[0] for r in conn.execute("SELECT DISTINCT period_id FROM teardowns ORDER BY period_id")]
    if not args.no_period_file:
        for p in periods:
            if not conn.execute("SELECT 1 FROM teardowns WHERE period_id = ?", (p,)).fetchone():
                print(f"区间 {p} 没有拆解记录，跳过批次表")
                continue
            out = ROOT / "reports" / p / f"拆解结果表_{p}.xlsx"
            n = build_period_workbook(conn, p, out)
            print(f"✅ 批次表已生成：{out.relative_to(ROOT).as_posix()}（{n} 个 sheet）")
    if not args.no_master:
        update_master(conn, args.master)
    checkpoint(conn)
    conn.close()


if __name__ == "__main__":
    try:
        main()
    except RuntimeError as error:
        print(f"❌ {error}")
        sys.exit(1)
