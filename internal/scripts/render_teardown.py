# -*- coding: utf-8 -*-
"""
从数据库重新生成拆解稿 md。只读 SQLite，不依赖 JSON 文件（JSON 只是入库时的输入格式）。
从工作台根目录运行：
  .venv/Scripts/python.exe -X utf8 internal/scripts/render_teardown.py [--period 20261211-20261213 | --all] [--check] [--db ...]
--check 只比对内存渲染结果与磁盘 md，不写文件。
"""
import argparse
import json
import re
import string
import sys
from pathlib import Path

from db_schema import DB_PATH, HOOK_TYPES, checkpoint, connect, init_db
from teardown_store import group_stats, stats_context

ROOT = Path(__file__).resolve().parents[2]
TEMPLATE_PATH = Path(__file__).with_name("templates") / "teardown.md.tpl"
TEMPLATE = string.Template(TEMPLATE_PATH.read_text(encoding="utf-8"))


# ---------- 格式化 ----------

def fmt_num(value, suffix=""):
    return "—" if value is None else f"{value:.2f}{suffix}"


def fmt_ts(seconds):
    """0 → 00:00；0.25 → 00:00.25；170.1 → 02:50.10；184 → 03:04。用整数百分秒避免浮点漂移。"""
    total_centi = int(round(float(seconds) * 100))
    minutes, centi = divmod(total_centi, 6000)
    sec, cs = divmod(centi, 100)
    base = f"{minutes:02d}:{sec:02d}"
    return base if cs == 0 else f"{base}.{cs:02d}"


def fmt_range(t_start, t_end):
    return fmt_ts(t_start) if t_end is None else f"{fmt_ts(t_start)}–{fmt_ts(t_end)}"


def date_phrase(period_row):
    start, end = period_row["start_date"], period_row["end_date"]
    y1, m1, d1 = start.split("-")
    y2, m2, d2 = end.split("-")
    if start == end:
        return f"{int(y1)} 年 {int(m1)} 月 {int(d1)} 日"
    if y1 == y2 and m1 == m2:
        return f"{int(y1)} 年 {int(m1)} 月 {int(d1)}–{int(d2)} 日"
    if y1 == y2:
        return f"{int(y1)} 年 {int(m1)} 月 {int(d1)} 日–{int(m2)} 月 {int(d2)} 日"
    return f"{int(y1)} 年 {int(m1)} 月 {int(d1)} 日–{int(y2)} 年 {int(m2)} 月 {int(d2)} 日"


def duration_phrase(seconds):
    """170.1 → 2 分 50 秒；184 → 3 分 04 秒"""
    total = int(round(float(seconds)))
    minutes, sec = divmod(total, 60)
    return f"{minutes} 分 {sec:02d} 秒"


# ---------- 渲染 ----------

def render(conn, period_id, asset_name):
    t = conn.execute(
        """SELECT t.*, v.preview_key, v.local_video, v.duration_seconds, p.start_date, p.end_date, p.csv_path,
                  e.source, e.export_file, e.row_number, e.product_name, e.account, e.spu_id,
                  e.ctr, e.cvr_shallow, e.complete_3s, e.swipe_3s, e.avg_play_seconds
           FROM teardowns t
           JOIN videos v ON v.video_id = t.video_id
           JOIN periods p ON p.period_id = t.period_id
           JOIN leaderboard_entries e ON e.entry_id = t.leaderboard_entry_id
           WHERE t.period_id = ? AND t.asset_name = ?""", (period_id, asset_name)).fetchone()
    if not t:
        raise KeyError(f"数据库中没有拆解：{period_id}/{asset_name}")
    t = dict(t)
    ctx = stats_context(conn, t, period_id)

    data_notes = "".join(_format_note(n, ctx) for n in json.loads(t["data_notes"] or "[]"))
    med = group_stats(conn, period_id)

    frames = conn.execute("SELECT * FROM teardown_frames WHERE teardown_id = ? ORDER BY seq", (t["teardown_id"],)).fetchall()
    frame_rows = "\n".join(f"| {fmt_range(f['t_start'], f['t_end'])} | {f['caption']} | {f['role']} |" for f in frames)
    frame_links = _image_links(frames)
    segs = conn.execute("SELECT * FROM teardown_segments WHERE teardown_id = ? ORDER BY seq", (t["teardown_id"],)).fetchall()
    segment_rows = "\n".join(
        f"| {'、'.join(fmt_ts(x) for x in json.loads(s['t_list']))} | {s['content']} | {s['function']} |" for s in segs)
    segment_links = _image_links(segs)

    structure = ""
    if t["structure_notes"]:
        structure = "## 结构观察\n\n" + "\n".join(f"- {line}" if not line.startswith("- ") else line for line in t["structure_notes"].split("\n")) + "\n\n"

    cand = conn.execute("SELECT * FROM teardown_hook_candidates WHERE teardown_id = ? ORDER BY seq LIMIT 1", (t["teardown_id"],)).fetchone()

    values = {
        "product_short_name": t["product_short_name"],
        "conclusion": t["conclusion"],
        "date_phrase": date_phrase(t),
        "rank": str(t["rank"]),
        "product_name": t["product_name"],
        "account": t["account"],
        "spu_id": t["spu_id"],
        "duration_phrase": duration_phrase(t["duration_seconds"]) if t["duration_seconds"] else "—",
        "source": t["source"],
        "row_number": str(t["row_number"]),
        "entry_note": t["entry_note"] or "",
        "local_video": t["local_video"],
        "period": period_id,
        "ctr": fmt_num(t["ctr"]), "ctr_med": fmt_num(med["ctr"]),
        "complete_3s": fmt_num(t["complete_3s"]), "complete_3s_med": fmt_num(med["complete_3s"]),
        "cvr": fmt_num(t["cvr_shallow"]), "cvr_med": fmt_num(med["cvr_shallow"]),
        "swipe": fmt_num(t["swipe_3s"]), "swipe_med": fmt_num(med["swipe_3s"]),
        "avg_play": fmt_num(t["avg_play_seconds"]), "avg_play_med": fmt_num(med["avg_play_seconds"]),
        "group_n": str(med["n"]),
        "data_notes": data_notes,
        "data_commentary": t["data_commentary"],
        "frame_rows": frame_rows,
        "hook_code": t["hook_code"], "hook_type": HOOK_TYPES[t["hook_code"]],
        "carrier_display": t["hook_carrier_display"] or t["hook_carrier"],
        "hook_reasoning": t["hook_reasoning"],
        "side_caption": t["side_caption"] or "",
        "audio_notes": t["audio_notes"] or "",
        "frame_links": frame_links,
        "segment_rows": segment_rows,
        "segment_links": segment_links,
        "structure_section": structure,
        "cand_code": cand["candidate_code"], "cand_title": cand["candidate_title"], "cand_text": cand["candidate_text"],
        "test_title": cand["test_title"], "test_text": cand["test_text"],
    }
    return TEMPLATE.substitute(values)


def _image_links(rows):
    """只给带图且带链接文字的行生成链接行。asset_path 形如 reports/<区间>/assets/<素材名>/x.jpg，
    拆解稿在 reports/<区间>/ 下，所以链接取第 3 段起：assets/<素材名>/x.jpg。"""
    links = []
    for r in rows:
        if not (r["image_label"] and r["asset_path"]):
            continue
        relative = "/".join(Path(r["asset_path"]).parts[2:])
        links.append(f"[{r['image_label']}]({relative})")
    return " · ".join(links) + "\n\n" if links else ""


def _format_note(note, ctx):
    """data_notes 支持 {ctr_pct:.1f} 这类占位符；缺数据时报错而不是静默留空。"""
    try:
        return note.format(**ctx)
    except KeyError as error:
        raise KeyError(f"data_notes 占位符 {error} 没有对应的统计量；可用：{sorted(ctx)}") from None


def normalize(text):
    """比对用：统一换行，去掉行尾空白。"""
    return "\n".join(line.rstrip() for line in text.replace("\r\n", "\n").split("\n")).strip()


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--period", help="只渲染该区间，如 20261211-20261213")
    parser.add_argument("--all", action="store_true", help="渲染全部区间（默认）")
    parser.add_argument("--check", action="store_true", help="只比对不写")
    parser.add_argument("--db", type=Path, default=DB_PATH)
    args = parser.parse_args()

    conn = connect(args.db)
    init_db(conn)
    sql = "SELECT period_id, asset_name, md_path FROM teardowns" + (" WHERE period_id = ?" if args.period else "") + " ORDER BY period_id, rank"
    rows = conn.execute(sql, (args.period,) if args.period else ()).fetchall()
    if not rows:
        print("数据库中没有拆解记录。先运行 teardown_store.py import <json>")
        sys.exit(1)
    stale = 0
    for row in rows:
        rendered = render(conn, row["period_id"], row["asset_name"])
        target = ROOT / row["md_path"]
        if args.check:
            if not target.is_file():
                print(f"  ❌ {row['asset_name']} md 不存在：{row['md_path']}")
                stale += 1
            elif normalize(target.read_text(encoding="utf-8")) != normalize(rendered):
                print(f"  ⚠️  {row['asset_name']} md 与记录不一致，运行 render_teardown.py 重新生成")
                stale += 1
            else:
                print(f"  ✅ {row['asset_name']} md 与记录一致")
        else:
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(rendered, encoding="utf-8", newline="\n")
            print(f"  📝 {row['md_path']}")
    checkpoint(conn)
    conn.close()
    if args.check and stale:
        sys.exit(1)


if __name__ == "__main__":
    main()
