# -*- coding: utf-8 -*-
"""
拆解数据库：建表、连接、钩子库种子。
从工作台根目录运行 .venv/Scripts/python.exe -X utf8 internal/scripts/db_schema.py [--db internal/db/creative.db]。
加 --seed-hooks 时把 init.py 里的 8 条自创钩子写入 hook_library（已存在的变体编号跳过）。
db 文件入 git，是拆解数据的唯一真相；榜单 CSV 和拆解记录 JSON 只是入库的输入格式。
改表结构时同时改 DDL（新建库）和 MIGRATIONS（旧库升级），两边列要一致。
"""
import argparse
import sqlite3
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
DB_PATH = ROOT / "internal" / "db" / "creative.db"
SCHEMA_VERSION = 2

HOOK_TYPES = {"H01": "痛点直击", "H02": "结果前置", "H03": "反常识", "H04": "悬念留白",
              "H05": "身份圈人", "H06": "权威背书", "H07": "负面警告", "H08": "声音前置"}
HOOK_CARRIERS = ("文案", "画面", "声音", "组合")
SPU_TYPES = ("洗发水", "染发", "头皮精华")
HOOK_STATUSES = ("候选", "测试中", "已验证", "衰减")
REPLICA_STATUSES = ("仅参考", "待复刻", "已排测试", "已复刻", "不复刻")

DDL = f"""
CREATE TABLE IF NOT EXISTS periods (
    period_id   TEXT PRIMARY KEY,
    start_date  TEXT NOT NULL,
    end_date    TEXT NOT NULL,
    label       TEXT NOT NULL,
    sources     TEXT NOT NULL,
    csv_path    TEXT NOT NULL UNIQUE,
    imported_at TEXT NOT NULL,
    CHECK (start_date <= end_date)
) STRICT;

CREATE TABLE IF NOT EXISTS videos (
    video_id           INTEGER PRIMARY KEY,
    preview_key        TEXT NOT NULL UNIQUE,
    asset_name         TEXT NOT NULL,
    product_short_name TEXT NOT NULL,
    local_video        TEXT,
    file_md5           TEXT,
    duration_seconds   REAL,
    width              INTEGER,
    height             INTEGER,
    first_seen_period  TEXT NOT NULL REFERENCES periods(period_id)
) STRICT;

CREATE TABLE IF NOT EXISTS leaderboard_entries (
    entry_id          INTEGER PRIMARY KEY,
    period_id         TEXT NOT NULL REFERENCES periods(period_id),
    video_id          INTEGER REFERENCES videos(video_id),
    preview_key       TEXT NOT NULL DEFAULT '',
    source            TEXT NOT NULL,
    export_file       TEXT NOT NULL,
    sheet_name        TEXT NOT NULL,
    row_number        INTEGER NOT NULL,
    rank              INTEGER NOT NULL,
    category_group    TEXT NOT NULL,
    category_rank     INTEGER NOT NULL,
    priority_queue    INTEGER NOT NULL DEFAULT 0,
    coverage          TEXT NOT NULL,
    product_category  TEXT NOT NULL,
    product_name      TEXT NOT NULL,
    internal_spu      TEXT NOT NULL,
    spu_id            TEXT NOT NULL,
    account           TEXT NOT NULL,
    funnel            TEXT NOT NULL,
    ctr               REAL,
    cvr_shallow       REAL,
    swipe_3s          REAL,
    complete_3s       REAL,
    avg_play_seconds  REAL,
    download_status   TEXT,
    download_attempts INTEGER,
    UNIQUE (period_id, preview_key, source, export_file, sheet_name, row_number),
    CHECK (spu_id GLOB '[0-9]*' AND length(spu_id) BETWEEN 15 AND 20)
) STRICT;
CREATE INDEX IF NOT EXISTS idx_lb_period_group ON leaderboard_entries(period_id, category_group);
CREATE INDEX IF NOT EXISTS idx_lb_preview ON leaderboard_entries(preview_key);
CREATE INDEX IF NOT EXISTS idx_lb_video ON leaderboard_entries(video_id);

CREATE TABLE IF NOT EXISTS teardowns (
    teardown_id               INTEGER PRIMARY KEY,
    period_id                 TEXT NOT NULL REFERENCES periods(period_id),
    video_id                  INTEGER NOT NULL REFERENCES videos(video_id),
    leaderboard_entry_id      INTEGER NOT NULL REFERENCES leaderboard_entries(entry_id),
    asset_name                TEXT NOT NULL,
    product_short_name        TEXT NOT NULL,
    rank                      INTEGER NOT NULL,
    category_rank             INTEGER NOT NULL,
    hook_code                 TEXT NOT NULL CHECK (hook_code IN ('H01','H02','H03','H04','H05','H06','H07','H08')),
    hook_variant              TEXT NOT NULL,
    hook_carrier              TEXT NOT NULL CHECK (hook_carrier IN ('文案','画面','声音','组合')),
    hook_carrier_display      TEXT,                 -- md 里「载体为…」的展示文字，如「画面＋字幕」；空则用 hook_carrier
    hook_reasoning            TEXT NOT NULL DEFAULT '',  -- 「主钩子记为…」后面的归类依据
    side_caption              TEXT,                 -- 画面固定文案/背书观察
    opening_type              TEXT NOT NULL,
    product_first_seen_seconds REAL,
    structure_notes           TEXT,
    conclusion                TEXT NOT NULL,
    entry_note                TEXT,                 -- 「素材与数据」首段的补充句，如「榜单中该视频只对应这一条商品行。」
    data_notes                TEXT,                 -- JSON 数组：中位数句后的附加统计句，支持 {{ctr_pct:.1f}} 等占位符
    audio_notes               TEXT,                 -- 音轨观察
    data_commentary           TEXT NOT NULL,
    replica_potential         INTEGER NOT NULL CHECK (replica_potential BETWEEN 1 AND 5),
    production_difficulty     INTEGER NOT NULL CHECK (production_difficulty BETWEEN 1 AND 5),
    replica_status            TEXT NOT NULL DEFAULT '仅参考'
                              CHECK (replica_status IN ('仅参考','待复刻','已排测试','已复刻','不复刻')),
    related_video_id          TEXT,
    md_path                   TEXT NOT NULL UNIQUE,
    json_path                 TEXT NOT NULL,
    created_at                TEXT NOT NULL,
    updated_at                TEXT NOT NULL,
    UNIQUE (period_id, video_id)
) STRICT;
CREATE INDEX IF NOT EXISTS idx_td_period ON teardowns(period_id);

CREATE TABLE IF NOT EXISTS teardown_frames (
    frame_id    INTEGER PRIMARY KEY,
    teardown_id INTEGER NOT NULL REFERENCES teardowns(teardown_id) ON DELETE CASCADE,
    seq         INTEGER NOT NULL,
    t_start     REAL NOT NULL,
    t_end       REAL,
    asset_path  TEXT,
    image_label TEXT,
    caption     TEXT NOT NULL,
    role        TEXT NOT NULL,
    UNIQUE (teardown_id, seq)
) STRICT;

CREATE TABLE IF NOT EXISTS teardown_segments (
    segment_id  INTEGER PRIMARY KEY,
    teardown_id INTEGER NOT NULL REFERENCES teardowns(teardown_id) ON DELETE CASCADE,
    seq         INTEGER NOT NULL,
    t_start     REAL NOT NULL,
    t_list      TEXT NOT NULL,
    content     TEXT NOT NULL,
    function    TEXT NOT NULL,
    asset_path  TEXT,
    image_label TEXT,
    UNIQUE (teardown_id, seq)
) STRICT;

CREATE TABLE IF NOT EXISTS teardown_hook_candidates (
    candidate_id    INTEGER PRIMARY KEY,
    teardown_id     INTEGER NOT NULL REFERENCES teardowns(teardown_id) ON DELETE CASCADE,
    seq             INTEGER NOT NULL,
    candidate_code  TEXT NOT NULL CHECK (candidate_code IN ('H01','H02','H03','H04','H05','H06','H07','H08')),
    candidate_title TEXT NOT NULL,
    candidate_text  TEXT NOT NULL,
    test_title      TEXT NOT NULL,
    test_text       TEXT NOT NULL,
    pending_verify  TEXT,
    UNIQUE (teardown_id, seq)
) STRICT;

CREATE TABLE IF NOT EXISTS hook_library (
    variant_code      TEXT PRIMARY KEY,
    hook_code         TEXT NOT NULL CHECK (hook_code IN ('H01','H02','H03','H04','H05','H06','H07','H08')),
    type_name         TEXT NOT NULL,
    elements          TEXT NOT NULL,
    carrier           TEXT NOT NULL CHECK (carrier IN ('文案','画面','声音','组合')),
    triggers          TEXT NOT NULL,
    replica_points    TEXT NOT NULL,
    spu_type          TEXT NOT NULL CHECK (spu_type IN ('洗发水','染发','头皮精华')),
    status            TEXT NOT NULL DEFAULT '候选' CHECK (status IN ('候选','测试中','已验证','衰减')),
    first_launch_date TEXT,
    related_video_id  TEXT,
    source            TEXT NOT NULL CHECK (source IN ('大盘拆解','自创','竞品参考')),
    note              TEXT,
    teardown_id       INTEGER REFERENCES teardowns(teardown_id),
    sheet_row         INTEGER,
    managed_by        TEXT NOT NULL DEFAULT 'script' CHECK (managed_by IN ('script','seed','manual')),
    created_at        TEXT NOT NULL,
    updated_at        TEXT NOT NULL
) STRICT;
"""


def connect(path=DB_PATH):
    """打开（或创建）数据库。自动提交模式，事务由调用方用 BEGIN 显式控制。"""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(path, isolation_level=None)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def checkpoint(conn):
    """把 WAL 内容写回主文件，db 入 git 时保证主文件是完整的。"""
    if conn.execute("PRAGMA journal_mode").fetchone()[0] == "wal":
        conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")


def init_db(conn):
    conn.executescript(DDL)
    migrate(conn)
    conn.execute(f"PRAGMA user_version = {SCHEMA_VERSION}")


# 增量迁移：user_version < N 的库逐级执行。只加列/表，不删不改，保持旧库可直接升级。
MIGRATIONS = {
    1: [],  # v1 是初始建表
    2: [
        "ALTER TABLE teardowns ADD COLUMN hook_carrier_display TEXT",
        "ALTER TABLE teardowns ADD COLUMN hook_reasoning TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE teardowns ADD COLUMN side_caption TEXT",
        "ALTER TABLE teardowns ADD COLUMN entry_note TEXT",
        "ALTER TABLE teardowns ADD COLUMN data_notes TEXT",
        "ALTER TABLE teardowns ADD COLUMN audio_notes TEXT",
    ],
}


def migrate(conn):
    current = conn.execute("PRAGMA user_version").fetchone()[0]
    for version in sorted(MIGRATIONS):
        if version <= current:
            continue
        for statement in MIGRATIONS[version]:
            try:
                conn.execute(statement)
            except sqlite3.OperationalError as error:
                # 重复列说明库被手工改过，跳过即可
                if "duplicate column" not in str(error).lower():
                    raise
        conn.execute(f"PRAGMA user_version = {version}")


def seed_hooks(conn):
    """把 init.py 的 8 条自创钩子写进 hook_library；已存在的变体编号跳过。"""
    import importlib.util
    spec = importlib.util.spec_from_file_location("init", Path(__file__).with_name("init.py"))
    init = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(init)
    now = datetime.now().isoformat(timespec="seconds")
    written = 0
    for record in init.hook_seed():
        if record.get("来源") != "自创":
            continue
        conn.execute(
            """INSERT OR IGNORE INTO hook_library
               (variant_code, hook_code, type_name, elements, carrier, triggers, replica_points, spu_type,
                status, source, managed_by, created_at, updated_at)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, '候选', '自创', 'seed', ?, ?)""",
            (record["变体编号"], record["钩子代号"], record["类型名称"], record["文案/要素"], record["钩子载体"],
             record["触发点"], record["复刻要点"], record["适用SPU类型"], now, now))
        written += conn.execute("SELECT changes()").fetchone()[0]
    return written


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--db", type=Path, default=DB_PATH)
    parser.add_argument("--seed-hooks", action="store_true", help="写入 init.py 的自创钩子种子")
    args = parser.parse_args()
    conn = connect(args.db)
    init_db(conn)
    print(f"✅ 数据库就绪: {args.db} (schema v{SCHEMA_VERSION})")
    if args.seed_hooks:
        n = seed_hooks(conn)
        total = conn.execute("SELECT COUNT(*) FROM hook_library").fetchone()[0]
        print(f"钩子种子: 新增 {n} 条，hook_library 共 {total} 条")
    checkpoint(conn)
    conn.close()


if __name__ == "__main__":
    main()
