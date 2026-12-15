# -*- coding: utf-8 -*-
"""
生成单页拆解卡片 reports/拆解卡片.html：全部区间的数据内嵌为 JSON，页面用原生 JS 动态筛选/排序/展开。
从工作台根目录运行：
  .venv/Scripts/python.exe -X utf8 internal/scripts/render_cards.py
样式与交互在 templates/cards.html，改样式不用动这个脚本。
"""
import argparse
import json
import sys
from pathlib import Path

from db_schema import DB_PATH, HOOK_TYPES, ROOT, checkpoint, connect, init_db
from teardown_store import group_stats

TEMPLATE_PATH = Path(__file__).with_name("templates") / "cards.html"
OUT_PATH = ROOT / "reports" / "拆解卡片.html"


def build_data(conn):
    """卡片 JSON：资源路径全部相对于 reports/。"""
    periods = {}
    cards = []
    for t in conn.execute(
            """SELECT t.*, v.preview_key, v.local_video, v.duration_seconds, p.csv_path,
                      e.account, e.ctr, e.cvr_shallow, e.complete_3s, e.swipe_3s, e.avg_play_seconds
               FROM teardowns t JOIN videos v ON v.video_id = t.video_id
               JOIN periods p ON p.period_id = t.period_id
               JOIN leaderboard_entries e ON e.entry_id = t.leaderboard_entry_id
               ORDER BY t.period_id, t.rank""").fetchall():
        t = dict(t)
        period = t["period_id"]
        if period not in periods:
            med = group_stats(conn, period)
            periods[period] = {"period": period, "group_n": med["n"], "medians": {k: med[k] for k in
                             ("ctr", "cvr_shallow", "complete_3s", "swipe_3s", "avg_play_seconds")}}
        frames = conn.execute("SELECT t_start, t_end, asset_path, caption, role FROM teardown_frames WHERE teardown_id = ? ORDER BY seq",
                              (t["teardown_id"],)).fetchall()
        cards.append({
            "period": period, "teardown_id": t["teardown_id"], "asset_name": t["asset_name"], "preview_key": t["preview_key"],
            "rank": t["rank"], "category_rank": t["category_rank"], "account": t["account"],
            "hook_code": t["hook_code"], "hook_carrier": t["hook_carrier"], "opening_type": t["opening_type"],
            "duration": t["duration_seconds"], "product_first_seen": t["product_first_seen_seconds"],
            "conclusion": t["conclusion"], "structure_notes": t["structure_notes"],
            "replica_potential": t["replica_potential"], "production_difficulty": t["production_difficulty"],
            "replica_status": t["replica_status"], "related_video_id": t["related_video_id"],
            "ctr": t["ctr"], "cvr_shallow": t["cvr_shallow"], "complete_3s": t["complete_3s"], "swipe_3s": t["swipe_3s"],
            "avg_play_seconds": t["avg_play_seconds"], "medians": periods[period]["medians"],
            "frames": [{"t_start": f["t_start"], "t_end": f["t_end"], "caption": f["caption"], "role": f["role"],
                        "asset": "../" + f["asset_path"] if f["asset_path"] else None} for f in frames],
            "links": {"md": "../" + t["md_path"], "video": "../" + t["local_video"], "csv": "../" + t["csv_path"]},
        })
    return {"hooks": HOOK_TYPES, "periods": list(periods.values()), "cards": cards}


def write_page(data, output=OUT_PATH):
    """把数据注入模板写出单页 HTML。返回 (区间数, 卡片数)。"""
    template = TEMPLATE_PATH.read_text(encoding="utf-8")
    payload = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(template.replace("__DATA__", payload), encoding="utf-8", newline="\n")
    return len(data["periods"]), len(data["cards"])


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--db", type=Path, default=DB_PATH)
    parser.add_argument("--output", type=Path, default=OUT_PATH)
    args = parser.parse_args()
    conn = connect(args.db)
    init_db(conn)
    try:
        data = build_data(conn)
    finally:
        checkpoint(conn)
        conn.close()
    if not data["cards"]:
        print("数据库中没有拆解记录，先运行 teardown_store.py import <json>")
        sys.exit(1)
    n_periods, n_cards = write_page(data, args.output)
    print(f"✅ {args.output.relative_to(ROOT).as_posix()}（{n_periods} 个区间，{n_cards} 张卡片）")


if __name__ == "__main__":
    main()
