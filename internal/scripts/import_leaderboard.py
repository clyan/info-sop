# -*- coding: utf-8 -*-
"""
把 prepare_creatives.py 产出的榜单 CSV 导入数据库。
从工作台根目录运行：
  .venv/Scripts/python.exe -X utf8 internal/scripts/import_leaderboard.py [CSV路径...] [--db internal/db/creative.db]
不传路径时导入 reports/*/洗护榜单_*.csv。同一区间重复导入按 (预览标识, 来源, 导出文件, 工作表, 行号) 覆盖，
并删除该区间里本次 CSV 已不存在的行，保证「CSV = 区间完整快照」。
--stats 打印防脱洗发水组中位数；--rebuild = 建表 + 导入全部 CSV + 导入全部拆解记录 JSON。
"""
import argparse
import csv
import re
import statistics
import sys
from datetime import date, datetime
from pathlib import Path

from db_schema import DB_PATH, ROOT, checkpoint, connect, init_db

DEFAULT_GROUP = "防脱洗发水"
METRIC_COLUMNS = (("CTR%", "ctr"), ("浅层CVR%", "cvr_shallow"), ("3s快滑率%", "swipe_3s"),
                  ("3s完播%", "complete_3s"), ("平均播放时长(s)", "avg_play_seconds"))
INT_COLUMNS = (("排名", "rank"), ("类目排名", "category_rank"), ("行号", "row_number"), ("下载尝试次数", "download_attempts"))
TEXT_COLUMNS = (("榜单类目", "category_group"), ("覆盖来源", "coverage"), ("来源", "source"),
                ("导出文件", "export_file"), ("工作表", "sheet_name"), ("商品类目", "product_category"),
                ("商品名称", "product_name"), ("内部SPU名称", "internal_spu"), ("SPU ID", "spu_id"),
                ("视频号", "account"), ("消费链路", "funnel"), ("预览标识", "preview_key"),
                ("下载状态", "download_status"))


def period_id_from_name(path):
    """洗护榜单_20261211-20261213.csv → 20261211-20261213"""
    match = re.fullmatch(r"洗护榜单_(\d{8}(?:-\d{8})?)\.csv", path.name)
    if not match:
        raise ValueError(f"文件名无法识别区间：{path.name}，期望 洗护榜单_YYYYMMDD[-YYYYMMDD].csv")
    return match.group(1)


def iso_date(raw):
    raw = str(raw).strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", raw):
        return raw
    if re.fullmatch(r"\d{8}", raw):
        return f"{raw[:4]}-{raw[4:6]}-{raw[6:]}"
    raise ValueError(f"无法识别日期：{raw!r}")


def read_csv_rows(path):
    with path.open(encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader(handle))
    if not rows:
        return []
    missing = {"统计开始", "统计结束", "覆盖来源", "预览标识"} - set(rows[0])
    if missing:
        raise ValueError(f"{path.name} 缺少列：{sorted(missing)}")
    return [row for row in rows if row.get("预览标识") is not None]


def to_float(raw):
    if raw is None or str(raw).strip() in ("", "-", "--", "—"):
        return None
    return float(str(raw).strip().replace("%", ""))


def to_int(raw):
    value = to_float(raw)
    return None if value is None else int(value)


def normalize_local_video(raw, csv_path):
    """CSV 的「本地视频」相对于榜单目录，归一成仓库相对路径（正斜杠）。"""
    if not raw or str(raw).strip() in ("", "-"):
        return None
    absolute = (csv_path.parent / str(raw).replace("\\", "/")).resolve()
    try:
        return absolute.relative_to(ROOT).as_posix()
    except ValueError:
        return absolute.as_posix()


def validate_spu(spu, path, line):
    spu = str(spu or "").strip()
    if not (spu.isdigit() and 15 <= len(spu) <= 20):
        raise ValueError(f"{path.name} 第 {line} 行 SPU ID 非法：{spu!r}（期望 15–20 位纯数字，按文本读取）")
    return spu


def import_csv(conn, csv_path):
    csv_path = Path(csv_path).resolve()
    period_id = period_id_from_name(csv_path)
    rows = read_csv_rows(csv_path)
    if not rows:
        print(f"跳过空榜单：{csv_path.name}")
        return 0
    rel_csv = csv_path.relative_to(ROOT).as_posix()
    now = datetime.now().isoformat(timespec="seconds")

    # 该区间可能已由其他路径的 CSV 导入过（例如 prepare 改了输出目录），沿用同一 period_id 则替换 csv_path
    conn.execute(
        """INSERT INTO periods (period_id, start_date, end_date, label, sources, csv_path, imported_at)
           VALUES (?, ?, ?, ?, ?, ?, ?)
           ON CONFLICT(period_id) DO UPDATE SET start_date=excluded.start_date, end_date=excluded.end_date,
             label=excluded.label, sources=excluded.sources, csv_path=excluded.csv_path, imported_at=excluded.imported_at""",
        (period_id, iso_date(rows[0]["统计开始"]), iso_date(rows[0]["统计结束"]),
         f"{iso_date(rows[0]['统计开始'])} ~ {iso_date(rows[0]['统计结束'])}", rows[0]["覆盖来源"], rel_csv, now))

    conn.execute("BEGIN IMMEDIATE")
    try:
        kept_entry_ids = []
        video_count = 0
        for offset, row in enumerate(rows, start=2):
            key = (row.get("预览标识") or "").strip()
            entry = {"period_id": period_id, "preview_key": key}
            for column, field in TEXT_COLUMNS:
                entry[field] = (row.get(column) or "").strip()
            for column, field in INT_COLUMNS:
                entry[field] = to_int(row.get(column))
            for column, field in METRIC_COLUMNS:
                entry[field] = to_float(row.get(column))
            entry["priority_queue"] = 1 if (row.get("优先队列") or "").strip() == "是" else 0
            validate_spu(entry["spu_id"], csv_path, offset)
            for required in ("rank", "category_rank", "category_group", "source", "export_file", "sheet_name", "row_number"):
                if entry[required] in (None, ""):
                    raise ValueError(f"{csv_path.name} 第 {offset} 行缺少必填列 {required}")

            video_id = None
            if key:
                local_video = normalize_local_video(row.get("本地视频"), csv_path)
                # asset_name 先用「短名_标识前8位」占位；已被拆解认领的 video 保留拆解 JSON 决定的正式素材名
                conn.execute(
                    """INSERT INTO videos (preview_key, asset_name, product_short_name, local_video, file_md5, first_seen_period)
                       VALUES (?, ?, ?, ?, ?, ?)
                       ON CONFLICT(preview_key) DO UPDATE SET
                         asset_name = CASE WHEN EXISTS (SELECT 1 FROM teardowns t WHERE t.video_id = videos.video_id)
                                           THEN videos.asset_name ELSE excluded.asset_name END,
                         product_short_name = CASE WHEN EXISTS (SELECT 1 FROM teardowns t WHERE t.video_id = videos.video_id)
                                           THEN videos.product_short_name ELSE excluded.product_short_name END,
                         local_video = COALESCE(NULLIF(excluded.local_video, ''), videos.local_video),
                         file_md5 = COALESCE(NULLIF(excluded.file_md5, ''), videos.file_md5),
                         first_seen_period = MIN(videos.first_seen_period, excluded.first_seen_period)""",
                    (key, f"{short_name(row.get('商品名称'))}_{key[:8]}", short_name(row.get("商品名称")),
                     local_video, (row.get("文件MD5") or "").strip(), period_id))
                video_id = conn.execute("SELECT video_id FROM videos WHERE preview_key = ?", (key,)).fetchone()[0]

            columns = list(entry)
            sql = f"""INSERT INTO leaderboard_entries ({','.join(columns + ['video_id'])})
                      VALUES ({','.join('?' * (len(columns) + 1))})
                      ON CONFLICT(period_id, preview_key, source, export_file, sheet_name, row_number) DO UPDATE SET
                      {','.join(f'{c}=excluded.{c}' for c in columns if c not in ('period_id', 'preview_key', 'source', 'export_file', 'sheet_name', 'row_number'))},
                      video_id=excluded.video_id
                      RETURNING entry_id"""
            entry_id = conn.execute(sql, [entry[c] for c in columns] + [video_id]).fetchone()[0]
            kept_entry_ids.append(entry_id)
            video_count += 1

        # 删除该区间本次 CSV 已不存在的行
        stale = conn.execute(
            "SELECT entry_id FROM leaderboard_entries WHERE period_id = ? AND entry_id NOT IN (%s)" % ",".join("?" * len(kept_entry_ids)),
            [period_id] + kept_entry_ids).fetchall() if kept_entry_ids else []
        for (entry_id,) in stale:
            conn.execute("DELETE FROM leaderboard_entries WHERE entry_id = ?", (entry_id,))
        conn.execute("COMMIT")
    except Exception:
        conn.execute("ROLLBACK")
        raise

    videos = conn.execute("SELECT COUNT(*) FROM videos").fetchone()[0]
    groups = conn.execute("SELECT COUNT(DISTINCT category_group) FROM leaderboard_entries WHERE period_id = ?", (period_id,)).fetchone()[0]
    print(f"区间 {period_id}: 导入 {video_count} 行，清理 {len(stale)} 行过期数据，类目 {groups} 个，videos 累计 {videos}")
    return video_count


def short_name(product_name):
    """从商品名称取短名：优先内部 SPU 名称，否则截取商品名称里「洗发水/洗发露/洗发皂/精华」之前的部分。"""
    text = str(product_name or "").strip()
    match = re.search(r"([一-龥A-Za-z0-9]{2,12}?(?:洗发水|洗发露|洗发皂|精华|护发素|发膜|套装))", text)
    return match.group(1) if match else (text[:12] or "未命名")


def group_stats(conn, period_id, group=DEFAULT_GROUP):
    """组内中位数：按榜单行逐行计算，跳过空值。"""
    columns = [field for _, field in METRIC_COLUMNS]
    rows = conn.execute(
        f"SELECT {','.join(columns)} FROM leaderboard_entries WHERE period_id = ? AND category_group = ?",
        (period_id, group)).fetchall()
    result = {"n": len(rows)}
    for column in columns:
        values = [row[column] for row in rows if row[column] is not None]
        result[column] = statistics.median(values) if values else None
    return result


def print_stats(conn):
    periods = [row[0] for row in conn.execute("SELECT period_id FROM periods ORDER BY start_date")]
    for period_id in periods:
        stats = group_stats(conn, period_id)
        print(f"区间 {period_id} {DEFAULT_GROUP} 组 {stats['n']} 行：CTR {stats['ctr']:.2f}% ｜ 浅层CVR {stats['cvr_shallow']:.2f}% ｜ "
              f"3s完播 {stats['complete_3s']:.2f}% ｜ 3s快滑 {stats['swipe_3s']:.2f}% ｜ 平均播放 {stats['avg_play_seconds']:.2f}s")


def rebuild(db_path):
    """建表 → 种子钩子 → 导入全部 CSV。拆解记录在 db 里，db 本身入 git，不需要从 JSON 重建。"""
    conn = connect(db_path)
    init_db(conn)
    from db_schema import seed_hooks
    seed_hooks(conn)
    csv_paths = sorted((ROOT / "reports").glob("*/洗护榜单_*.csv"))
    for path in csv_paths:
        import_csv(conn, path)
    checkpoint(conn)
    conn.close()
    print(f"✅ 重建完成：{len(csv_paths)} 个榜单 CSV")


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("paths", nargs="*", type=Path, help="榜单 CSV；缺省导入 reports/*/洗护榜单_*.csv")
    parser.add_argument("--db", type=Path, default=DB_PATH)
    parser.add_argument("--stats", action="store_true", help="打印各区间防脱洗发水组中位数")
    parser.add_argument("--rebuild", action="store_true", help="重建：建表 + 种子 + 导入全部 CSV 与 JSON")
    args = parser.parse_args()
    if args.rebuild:
        rebuild(args.db)
        return
    conn = connect(args.db)
    init_db(conn)
    paths = args.paths or sorted((ROOT / "reports").glob("*/洗护榜单_*.csv"))
    if not paths:
        print("没有找到榜单 CSV。先运行 prepare_creatives.py 生成 reports/<区间>/洗护榜单_<区间>.csv")
        sys.exit(1)
    for path in paths:
        import_csv(conn, path)
    if args.stats:
        print_stats(conn)
    checkpoint(conn)
    conn.close()


if __name__ == "__main__":
    main()
