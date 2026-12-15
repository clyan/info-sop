# -*- coding: utf-8 -*-
"""
一条命令发布某区间的全部拆解产物：(可选)导入 JSON → 生成 md → 导出 Excel → 生成卡片 → 一致性检查。
从工作台根目录运行：
  .venv/Scripts/python.exe -X utf8 internal/scripts/publish.py --period 20261211-20261213 --json <拆解记录.json>...
  .venv/Scripts/python.exe -X utf8 internal/scripts/publish.py --period 20261211-20261213        # 只按数据库重新生成
JSON 是一次性输入，入库后 SQLite 是唯一真相，文件可删。任一步失败即停止并返回非 0。
"""
import argparse
import sys
from pathlib import Path

from db_schema import DB_PATH, ROOT, checkpoint, connect, init_db
import export_workbook
import render_cards
import render_teardown
import teardown_store


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--period", required=True, help="统计区间，如 20261211-20261213")
    parser.add_argument("--json", nargs="*", type=Path,
                        help="要新入库/更新的拆解记录 JSON（一次性输入，入库后可删）。不传则只按数据库重新生成产物")
    parser.add_argument("--db", type=Path, default=DB_PATH)
    parser.add_argument("--master", type=Path, default=export_workbook.DEFAULT_MASTER)
    parser.add_argument("--no-master", action="store_true", help="不更新管理总表")
    parser.add_argument("--no-cards", action="store_true", help="不生成 HTML 卡片")
    args = parser.parse_args()

    conn = connect(args.db)
    init_db(conn)
    try:
        # 1. 榜单必须已导入，否则 JSON 里的 period / preview_key 无法定位
        if not conn.execute("SELECT 1 FROM periods WHERE period_id = ?", (args.period,)).fetchone():
            print(f"❌ 区间 {args.period} 的榜单未导入，先运行：import_leaderboard.py reports/{args.period}/洗护榜单_{args.period}.csv")
            return 1

        # 2. 导入 JSON（可选）
        json_paths = args.json or []
        if json_paths:
            print(f"[1/5] 导入拆解记录 {len(json_paths)} 份")
            try:
                for path in json_paths:
                    teardown_store.import_json(path, conn=conn)
            except ValueError as error:
                print(error)
                return 1
        else:
            print("[1/5] 无新 JSON，按数据库重新生成")

        # 3. md
        print("[2/5] 生成拆解稿 md")
        for row in conn.execute("SELECT asset_name, md_path FROM teardowns WHERE period_id = ?", (args.period,)).fetchall():
            target = ROOT / row["md_path"]
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(render_teardown.render(conn, args.period, row["asset_name"]), encoding="utf-8", newline="\n")
            print(f"  📝 {row['md_path']}")

        # 4. Excel
        print("[3/5] 导出 Excel")
        out = ROOT / "reports" / args.period / f"拆解结果表_{args.period}.xlsx"
        n = export_workbook.build_period_workbook(conn, args.period, out)
        print(f"  ✅ {out.relative_to(ROOT).as_posix()}（{n} 个 sheet）")
        if not args.no_master:
            export_workbook.update_master(conn, args.master, args.period)

        # 5. 卡片（单页，含全部区间）
        if not args.no_cards:
            print("[4/5] 生成 HTML 卡片")
            n_periods, n_cards = render_cards.write_page(render_cards.build_data(conn))
            print(f"  ✅ {render_cards.OUT_PATH.relative_to(ROOT).as_posix()}（{n_periods} 个区间，{n_cards} 张卡片）")
        else:
            print("[4/5] 跳过 HTML 卡片")

        # 6. 检查
        print("[5/5] 一致性检查")
        fails, lines = teardown_store.check(conn, None if args.no_master else args.master)
        print("\n".join(lines))
        checkpoint(conn)
        if fails:
            print(f"\n❌ 发布完成但有 {fails} 项检查未通过")
            return 1
        print("\n✅ 发布完成")
        return 0
    finally:
        conn.close()


if __name__ == "__main__":
    sys.exit(main())
