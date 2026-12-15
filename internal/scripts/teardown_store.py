# -*- coding: utf-8 -*-
"""
拆解记录入库：校验 JSON、写 teardowns 及子表、回填 hook_library、一致性检查。
从工作台根目录运行：
  .venv/Scripts/python.exe -X utf8 internal/scripts/teardown_store.py import <拆解记录.json>... [--db internal/db/creative.db]
  .venv/Scripts/python.exe -X utf8 internal/scripts/teardown_store.py list [--period 20261211-20261213]
  .venv/Scripts/python.exe -X utf8 internal/scripts/teardown_store.py check [--excel] [--db ...]

JSON 记录（英文键、中文值）是拆解的唯一来源，md / Excel / HTML 都由它派生：
{
  "schema_version": 1,
  "period": "20261211-20261213",
  "preview_key": "1a1cae89…",
  "source_entry": {"source": "个护", "export_file": "个护1211-13.xlsx", "row_number": 695},
  "product_short_name": "防脱固发洗发水",
  "duration_seconds": 170.1, "video_width": 1080, "video_height": 1920,
  "conclusion": "一句话结论",
  "hook": {"code": "H01", "carrier": "组合", "carrier_display": "画面＋字幕", "opening_type": "痛点直击",
           "reasoning": "…", "product_first_seen_seconds": 10, "side_caption": "…"},
  "audio_notes": "…", "data_commentary": "…", "data_notes": ["…{ctr_pct:.1f}…"],
  "opening_frames": [{"t_start": 0, "t_end": 2, "caption": "…", "role": "…", "image": "0000.25.jpg", "image_label": "0.25 秒画面"}],
  "body_segments": [{"times": [5, 7], "content": "…", "function": "…", "image": "0014.00.jpg", "image_label": "产品近景"}],
  "structure_notes": ["…"],
  "hook_candidate": {"code": "H01", "title": "…", "text": "…", "test_title": "…", "test_text": "…", "pending_verify": "…",
                     "library": {"elements": "…", "carrier": "组合", "triggers": "与我相关,好奇", "replica_points": "…", "spu_type": "洗发水"}},
  "scores": {"replica_potential": 4, "production_difficulty": 3},
  "replica_status": "仅参考", "related_video_id": null
}
"""
import argparse
import json
import re
import statistics
import sys
from datetime import datetime
from pathlib import Path

from db_schema import DB_PATH, ROOT, HOOK_CARRIERS, HOOK_STATUSES, HOOK_TYPES, REPLICA_STATUSES, SPU_TYPES, checkpoint, connect, init_db

OPENING_TYPES = ("剧情冲突", "痛点直击", "结果前置", "产品静物前置", "口播自述", "对比展示", "其他")
DEFAULT_GROUP = "防脱洗发水"
METRICS = (("ctr", "CTR"), ("cvr_shallow", "浅层CVR"), ("complete_3s", "3s完播"), ("swipe_3s", "3s快滑"), ("avg_play_seconds", "平均播放"))
NAME_FORBIDDEN = re.compile(r'[\\/:*?"<>|\s]')


# ---------- 读取与校验 ----------

def load_record(path):
    path = Path(path).resolve()
    with path.open(encoding="utf-8") as handle:
        record = json.load(handle)
    # JSON 是一次性输入：入库后 SQLite 是唯一真相，文件可删。关键帧按 period 定位到 reports/<period>/assets/
    record["_path"] = path
    record["_period_dir"] = ROOT / "reports" / str(record.get("period", ""))
    return record


def _nonempty(record, field, errors, where=""):
    value = record.get(field)
    if value is None or (isinstance(value, str) and not value.strip()):
        errors.append(f"{where}{field} 不能为空")
    return value


def _check_times(value, errors, label, allow_single=True):
    items = value if isinstance(value, list) else [value] if allow_single else None
    if items is None:
        errors.append(f"{label} 必须是数值或数值列表")
        return []
    for item in items:
        if not isinstance(item, (int, float)) or isinstance(item, bool) or item < 0:
            errors.append(f"{label} 含非法时间戳：{item!r}")
    return items


def _check_image(record, image, errors, label):
    if image in (None, ""):
        return None
    asset_dir = record["_period_dir"] / "assets" / record.get("_asset_name", "")
    target = asset_dir / image
    if not target.is_file():
        available = sorted(p.name for p in asset_dir.iterdir()) if asset_dir.is_dir() else []
        errors.append(f"{label} 图片不存在：{target.relative_to(ROOT).as_posix() if target.is_relative_to(ROOT) else target}"
                      + (f"（目录现有：{available}）" if available else "（目录不存在）"))
    return f"assets/{record['_asset_name']}/{image}"


def validate(record, conn):
    """收集全部错误一次性返回；通过时返回空列表。"""
    errors = []
    period = _nonempty(record, "period", errors)
    preview_key = _nonempty(record, "preview_key", errors)
    short = _nonempty(record, "product_short_name", errors)
    if short and NAME_FORBIDDEN.search(str(short)):
        errors.append(f"product_short_name 不能含空白或 / \\ : * ? \" < > |：{short!r}")

    # 榜单定位
    entry = None
    if period and preview_key and short:
        record["_asset_name"] = f"{short}_{preview_key[:8]}"
        period_row = conn.execute("SELECT * FROM periods WHERE period_id = ?", (period,)).fetchone()
        if not period_row:
            errors.append(f"period 不存在：{period!r}，先运行 import_leaderboard.py 导入该区间榜单")
        else:
            record["_period_row"] = period_row
        source_entry = record.get("source_entry") or {}
        entry = conn.execute(
            """SELECT e.* FROM leaderboard_entries e JOIN videos v ON v.video_id = e.video_id
               WHERE e.period_id = ? AND v.preview_key = ? AND e.source = ? AND e.export_file = ? AND e.row_number = ?""",
            (period, preview_key, str(source_entry.get("source", "")), str(source_entry.get("export_file", "")),
             int(source_entry.get("row_number") or 0))).fetchone()
        if entry is None:
            candidates = conn.execute(
                """SELECT e.source, e.export_file, e.row_number FROM leaderboard_entries e JOIN videos v ON v.video_id = e.video_id
                   WHERE e.period_id = ? AND v.preview_key = ? ORDER BY e.row_number""", (period, preview_key)).fetchall()
            detail = "；".join(f"{c['source']}/{c['export_file']}/第{c['row_number']}行" for c in candidates) or "该标识不在此区间榜单中"
            errors.append(f"source_entry 无法定位榜单行（period={period}, preview_key={preview_key[:8]}…）。候选：{detail}")
        else:
            record["_entry"] = entry

    # 钩子
    hook = record.get("hook") or {}
    if hook.get("code") not in HOOK_TYPES:
        errors.append(f"hook.code 必须是 {tuple(HOOK_TYPES)}，实际 {hook.get('code')!r}")
    if hook.get("carrier") not in HOOK_CARRIERS:
        errors.append(f"hook.carrier 必须是 {HOOK_CARRIERS}，实际 {hook.get('carrier')!r}")
    if hook.get("opening_type") not in OPENING_TYPES:
        errors.append(f"hook.opening_type 必须是 {OPENING_TYPES}，实际 {hook.get('opening_type')!r}")
    _nonempty(hook, "reasoning", errors, "hook.")
    if hook.get("product_first_seen_seconds") is not None:
        _check_times(hook.get("product_first_seen_seconds"), errors, "hook.product_first_seen_seconds")

    # 文本段落
    _nonempty(record, "conclusion", errors)
    _nonempty(record, "data_commentary", errors)
    if record.get("duration_seconds") is not None:
        _check_times(record.get("duration_seconds"), errors, "duration_seconds")

    # 前 3 秒与主体
    frames = record.get("opening_frames") or []
    if not frames:
        errors.append("opening_frames 至少 1 行")
    for i, frame in enumerate(frames, 1):
        label = f"opening_frames[{i}]"
        _check_times(frame.get("t_start"), errors, f"{label}.t_start")
        if frame.get("t_end") is not None:
            _check_times(frame.get("t_end"), errors, f"{label}.t_end")
            if isinstance(frame.get("t_start"), (int, float)) and isinstance(frame.get("t_end"), (int, float)) and frame["t_end"] <= frame["t_start"]:
                errors.append(f"{label}.t_end 必须大于 t_start")
        _nonempty(frame, "caption", errors, f"{label}.")
        _nonempty(frame, "role", errors, f"{label}.")
        if "_asset_name" in record:
            _check_image(record, frame.get("image"), errors, label)
    segments = record.get("body_segments") or []
    if not segments:
        errors.append("body_segments 至少 1 行")
    for i, seg in enumerate(segments, 1):
        label = f"body_segments[{i}]"
        times = seg.get("times")
        if not isinstance(times, list) or not times:
            errors.append(f"{label}.times 必须是非空数值列表")
        else:
            _check_times(times, errors, f"{label}.times")
            if times != sorted(times):
                errors.append(f"{label}.times 必须升序")
        _nonempty(seg, "content", errors, f"{label}.")
        _nonempty(seg, "function", errors, f"{label}.")
        if "_asset_name" in record:
            _check_image(record, seg.get("image"), errors, label)

    # 候选钩子
    cand = record.get("hook_candidate") or {}
    if cand.get("code") not in HOOK_TYPES:
        errors.append(f"hook_candidate.code 必须是 {tuple(HOOK_TYPES)}，实际 {cand.get('code')!r}")
    for field in ("title", "text", "test_title", "test_text"):
        _nonempty(cand, field, errors, "hook_candidate.")
    lib = cand.get("library") or {}
    if lib.get("carrier") not in HOOK_CARRIERS:
        errors.append(f"hook_candidate.library.carrier 必须是 {HOOK_CARRIERS}，实际 {lib.get('carrier')!r}")
    if lib.get("spu_type") not in SPU_TYPES:
        errors.append(f"hook_candidate.library.spu_type 必须是 {SPU_TYPES}，实际 {lib.get('spu_type')!r}")
    for field in ("elements", "triggers", "replica_points"):
        _nonempty(lib, field, errors, "hook_candidate.library.")

    # 评分与状态
    scores = record.get("scores") or {}
    for field in ("replica_potential", "production_difficulty"):
        value = scores.get(field)
        if not isinstance(value, int) or isinstance(value, bool) or not 1 <= value <= 5:
            errors.append(f"scores.{field} 必须是 1–5 的整数，实际 {value!r}")
    if record.get("replica_status", "仅参考") not in REPLICA_STATUSES:
        errors.append(f"replica_status 必须是 {REPLICA_STATUSES}，实际 {record.get('replica_status')!r}")
    return errors


# ---------- 统计 ----------

def group_stats(conn, period_id, group=DEFAULT_GROUP, extra_where="", params=()):
    """组内中位数（按榜单行逐行算，跳过空值）。extra_where 用于 CID 链路、同 SPU 等子组。"""
    columns = ",".join(field for field, _ in METRICS)
    where = "period_id = ? AND category_group = ?" + (" AND " + extra_where if extra_where else "")
    rows = conn.execute(f"SELECT {columns} FROM leaderboard_entries WHERE {where}", (period_id, group, *params)).fetchall()
    result = {"n": len(rows)}
    for field, _ in METRICS:
        values = [row[field] for row in rows if row[field] is not None]
        result[field] = statistics.median(values) if values else None
    return result


def percentile_rank(conn, period_id, column, value, group=DEFAULT_GROUP):
    """严格小于本值的行数 ÷ 组行数 × 100。"""
    row = conn.execute(
        f"SELECT COUNT(*), SUM(CASE WHEN {column} < ? THEN 1 ELSE 0 END) FROM leaderboard_entries WHERE period_id = ? AND category_group = ? AND {column} IS NOT NULL",
        (value, period_id, group)).fetchone()
    return (row[1] or 0) / row[0] * 100 if row[0] else None


def stats_context(conn, entry, period):
    """渲染 data_notes 占位符用的统计上下文。entry 是 leaderboard_entries 的行（需要 ctr/cvr_shallow/spu_id）。"""
    base = group_stats(conn, period)
    ctx = {f"{field}_med": base[field] for field, _ in METRICS}
    ctx.update(group_n=base["n"], ctr_pct=percentile_rank(conn, period, "ctr", entry["ctr"]),
               cvr_pct=percentile_rank(conn, period, "cvr_shallow", entry["cvr_shallow"]))
    cid = group_stats(conn, period, extra_where="funnel = ?", params=("CID",))
    spu = group_stats(conn, period, extra_where="spu_id = ?", params=(entry["spu_id"],))
    ctx.update(cid_n=cid["n"], cid_ctr_med=cid["ctr"], cid_cvr_med=cid["cvr_shallow"],
               spu_n=spu["n"], spu_cvr_med=spu["cvr_shallow"])
    return ctx


# ---------- 写入 ----------

def next_variant(conn, hook_code):
    row = conn.execute("SELECT MAX(CAST(substr(variant_code, 5) AS INTEGER)) FROM hook_library WHERE hook_code = ?", (hook_code,)).fetchone()
    return f"{hook_code}-{(row[0] or 0) + 1:02d}"


def _write_children(conn, teardown_id, record):
    for table, rows in (("teardown_frames", record.get("opening_frames") or []),
                        ("teardown_segments", record.get("body_segments") or []),
                        ("teardown_hook_candidates", [record.get("hook_candidate")] if record.get("hook_candidate") else [])):
        conn.execute(f"DELETE FROM {table} WHERE teardown_id = ?", (teardown_id,))
        for seq, item in enumerate(rows, 1):
            if table == "teardown_frames":
                conn.execute(
                    "INSERT INTO teardown_frames (teardown_id, seq, t_start, t_end, asset_path, image_label, caption, role) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                    (teardown_id, seq, float(item["t_start"]), None if item.get("t_end") is None else float(item["t_end"]),
                     _image_path(record, item.get("image")), item.get("image_label"), item["caption"], item["role"]))
            elif table == "teardown_segments":
                conn.execute(
                    "INSERT INTO teardown_segments (teardown_id, seq, t_start, t_list, content, function, asset_path, image_label) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                    (teardown_id, seq, float(item["times"][0]), json.dumps(item["times"]), item["content"], item["function"],
                     _image_path(record, item.get("image")), item.get("image_label")))
            else:
                conn.execute(
                    """INSERT INTO teardown_hook_candidates (teardown_id, seq, candidate_code, candidate_title, candidate_text, test_title, test_text, pending_verify)
                       VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                    (teardown_id, seq, item["code"], item["title"], item["text"], item["test_title"], item["test_text"], item.get("pending_verify")))


def _image_path(record, image):
    if image in (None, ""):
        return None
    return f"reports/{record['period']}/assets/{record['_asset_name']}/{image}"


def upsert_teardown(conn, record):
    """原子写入；返回 teardown_id。重复导入同一 (period, video) 时保留原变体编号和 created_at。"""
    errors = validate(record, conn)
    if errors:
        raise ValueError("拆解记录校验失败：\n  - " + "\n  - ".join(errors))
    entry, period, hook, cand = record["_entry"], record["period"], record["hook"], record["hook_candidate"]
    video_id = entry["video_id"]
    now = datetime.now().isoformat(timespec="seconds")
    asset_name = record["_asset_name"]
    md_rel = f"reports/{period}/{asset_name}_素材拆解.md"
    try:
        json_rel = record["_path"].relative_to(ROOT).as_posix()
    except ValueError:
        json_rel = record["_path"].name  # 临时文件（不在仓库内）只留文件名作来源备注
    scores = record["scores"]
    notes = record.get("structure_notes") or []
    structure = "\n".join(f"- {n}" if not n.startswith("- ") else n for n in notes) if notes else None
    data_notes = json.dumps(record.get("data_notes") or [], ensure_ascii=False)

    conn.execute("BEGIN IMMEDIATE")
    try:
        existing = conn.execute("SELECT teardown_id, hook_variant, created_at FROM teardowns WHERE period_id = ? AND video_id = ?", (period, video_id)).fetchone()
        variant = existing["hook_variant"] if existing else next_variant(conn, cand["code"])
        conn.execute(
            """INSERT INTO teardowns (period_id, video_id, leaderboard_entry_id, asset_name, product_short_name, rank, category_rank,
                   hook_code, hook_variant, hook_carrier, hook_carrier_display, hook_reasoning, side_caption, opening_type,
                   product_first_seen_seconds, structure_notes, conclusion, entry_note, data_notes, audio_notes, data_commentary,
                   replica_potential, production_difficulty, replica_status, related_video_id, md_path, json_path, created_at, updated_at)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
               ON CONFLICT(period_id, video_id) DO UPDATE SET
                   leaderboard_entry_id = excluded.leaderboard_entry_id, asset_name = excluded.asset_name,
                   product_short_name = excluded.product_short_name, rank = excluded.rank, category_rank = excluded.category_rank,
                   hook_code = excluded.hook_code, hook_variant = excluded.hook_variant, hook_carrier = excluded.hook_carrier,
                   hook_carrier_display = excluded.hook_carrier_display, hook_reasoning = excluded.hook_reasoning,
                   side_caption = excluded.side_caption, opening_type = excluded.opening_type,
                   product_first_seen_seconds = excluded.product_first_seen_seconds, structure_notes = excluded.structure_notes,
                   conclusion = excluded.conclusion, entry_note = excluded.entry_note, data_notes = excluded.data_notes,
                   audio_notes = excluded.audio_notes, data_commentary = excluded.data_commentary,
                   replica_potential = excluded.replica_potential, production_difficulty = excluded.production_difficulty,
                   replica_status = excluded.replica_status, related_video_id = excluded.related_video_id,
                   md_path = excluded.md_path, json_path = excluded.json_path, updated_at = excluded.updated_at""",
            (period, video_id, entry["entry_id"], asset_name, record["product_short_name"], entry["rank"], entry["category_rank"],
             hook["code"], variant, hook["carrier"], hook.get("carrier_display"), hook["reasoning"], hook.get("side_caption"),
             hook["opening_type"], hook.get("product_first_seen_seconds"), structure,
             record["conclusion"], record.get("entry_note"), data_notes, record.get("audio_notes"), record["data_commentary"],
             scores["replica_potential"], scores["production_difficulty"],
             record.get("replica_status", "仅参考"), record.get("related_video_id"), md_rel, json_rel,
             existing["created_at"] if existing else now, now))
        teardown_id = conn.execute("SELECT teardown_id FROM teardowns WHERE period_id = ? AND video_id = ?", (period, video_id)).fetchone()[0]
        _write_children(conn, teardown_id, record)

        # videos 补充元数据
        conn.execute(
            """UPDATE videos SET asset_name = ?, product_short_name = ?,
               duration_seconds = COALESCE(?, duration_seconds), width = COALESCE(?, width), height = COALESCE(?, height)
               WHERE video_id = ?""",
            (asset_name, record["product_short_name"], record.get("duration_seconds"),
             record.get("video_width"), record.get("video_height"), video_id))

        # hook_library：脚本管理的行；用户的 status 不覆盖（除非新建）
        lib = cand["library"]
        note = build_hook_note(conn, record)
        row = conn.execute("SELECT managed_by, status FROM hook_library WHERE variant_code = ?", (variant,)).fetchone()
        if row is None:
            conn.execute(
                """INSERT INTO hook_library (variant_code, hook_code, type_name, elements, carrier, triggers, replica_points, spu_type,
                       status, related_video_id, source, note, teardown_id, managed_by, created_at, updated_at)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, '候选', ?, '大盘拆解', ?, ?, 'script', ?, ?)""",
                (variant, cand["code"], HOOK_TYPES[cand["code"]], lib["elements"], lib["carrier"], lib["triggers"], lib["replica_points"],
                 lib["spu_type"], record.get("related_video_id"), note, teardown_id, now, now))
        else:
            conn.execute(
                """UPDATE hook_library SET hook_code = ?, type_name = ?, elements = ?, carrier = ?, triggers = ?, replica_points = ?,
                       spu_type = ?, related_video_id = COALESCE(?, related_video_id), note = ?, teardown_id = ?, updated_at = ?
                   WHERE variant_code = ?""",
                (cand["code"], HOOK_TYPES[cand["code"]], lib["elements"], lib["carrier"], lib["triggers"], lib["replica_points"],
                 lib["spu_type"], record.get("related_video_id"), note, teardown_id, now, variant))
        conn.execute("COMMIT")
    except Exception:
        conn.execute("ROLLBACK")
        raise
    record["_teardown_id"] = teardown_id
    record["_variant"] = variant
    return teardown_id


def build_hook_note(conn, record):
    """03 表备注：榜单区间｜类目排名｜视频号｜指标｜拆解稿路径｜待验证。"""
    entry, period_row = record["_entry"], record["_period_row"]
    parts = [f"榜单 {record['period']} {entry['category_group']}第{entry['category_rank']}名｜{entry['account']}｜"
             f"CTR {entry['ctr']:.2f}% 3s完播 {entry['complete_3s']:.2f}% 浅层CVR {entry['cvr_shallow']:.2f}%｜"
             f"拆解稿 reports/{record['period']}/{record['_asset_name']}_素材拆解.md"]
    extra = record.get("hook_extra_note")
    if extra:
        parts.append(extra)
    if record["hook_candidate"].get("pending_verify"):
        parts.append(f"待验证：{record['hook_candidate']['pending_verify']}")
    return "｜".join(parts)


# ---------- 查询 ----------

def get_teardown(conn, period, preview_key):
    row = conn.execute(
        """SELECT t.*, v.preview_key, v.local_video, v.duration_seconds, v.file_md5 FROM teardowns t JOIN videos v ON v.video_id = t.video_id
           WHERE t.period_id = ? AND v.preview_key = ?""", (period, preview_key)).fetchone()
    if not row:
        return None
    return dict(row)


def list_teardowns(conn, period=None):
    sql = """SELECT t.teardown_id, t.period_id, t.asset_name, t.rank, t.category_rank, t.hook_variant, t.replica_status, t.md_path,
                    e.account, e.spu_id, e.ctr, e.cvr_shallow, e.complete_3s
             FROM teardowns t JOIN leaderboard_entries e ON e.entry_id = t.leaderboard_entry_id"""
    rows = conn.execute(sql + (" WHERE t.period_id = ? ORDER BY t.period_id, t.rank" if period else " ORDER BY t.period_id, t.rank"),
                        (period,) if period else ()).fetchall()
    return [dict(r) for r in rows]


# ---------- 一致性检查 ----------

def check(conn, excel_path=None):
    """返回 (失败数, 日志行列表)。"""
    fails, lines = [], []

    def ok(msg):
        lines.append(f"  ✅ {msg}")

    def bad(msg):
        lines.append(f"  ❌ {msg}")
        fails.append(msg)

    for t in conn.execute("SELECT * FROM teardowns ORDER BY period_id, rank").fetchall():
        md = ROOT / t["md_path"]
        (ok if md.is_file() else bad)(f"{t['asset_name']} 拆解稿存在：{t['md_path']}")
        missing = [f["asset_path"] for f in conn.execute("SELECT asset_path FROM teardown_frames WHERE teardown_id = ? AND asset_path IS NOT NULL", (t["teardown_id"],))
                   if not (ROOT / f["asset_path"]).is_file()]
        (bad if missing else ok)(f"{t['asset_name']} 前3秒关键帧 {'缺失 ' + str(missing) if missing else '全部存在'}")
        entry = conn.execute("SELECT v.preview_key FROM leaderboard_entries e JOIN videos v ON v.video_id = e.video_id WHERE e.entry_id = ?", (t["leaderboard_entry_id"],)).fetchone()
        video_key = conn.execute("SELECT preview_key FROM videos WHERE video_id = ?", (t["video_id"],)).fetchone()[0]
        (ok if entry and entry["preview_key"] == video_key else bad)(f"{t['asset_name']} 榜单行关联一致（{video_key[:8]}…）")

    for h in conn.execute("SELECT * FROM hook_library ORDER BY variant_code").fetchall():
        (ok if h["hook_code"] == h["variant_code"][:3] else bad)(f"{h['variant_code']} 代号与变体编号前缀一致")
        if h["teardown_id"] is not None:
            t = conn.execute("SELECT hook_variant FROM teardowns WHERE teardown_id = ?", (h["teardown_id"],)).fetchone()
            (ok if t and t["hook_variant"] == h["variant_code"] else bad)(f"{h['variant_code']} 与拆解记录双向关联")

    if excel_path:
        from openpyxl import load_workbook
        wb = load_workbook(excel_path, read_only=True)
        ws = wb["03_钩子库"]
        sheet_variants = {str(r[1]).strip() for r in ws.iter_rows(min_row=2, max_col=2, values_only=True) if r[1]}
        for h in conn.execute("SELECT variant_code FROM hook_library WHERE managed_by IN ('script', 'seed')").fetchall():
            (ok if h[0] in sheet_variants else bad)(f"03 表含变体 {h[0]}")
        wb.close()

    import render_teardown
    for t in conn.execute("SELECT * FROM teardowns ORDER BY period_id, rank").fetchall():
        rendered = render_teardown.render(conn, t["period_id"], t["asset_name"])
        disk = (ROOT / t["md_path"]).read_text(encoding="utf-8") if (ROOT / t["md_path"]).is_file() else None
        if disk is None:
            bad(f"{t['asset_name']} md 未生成，运行 render_teardown.py")
        elif render_teardown.normalize(rendered) == render_teardown.normalize(disk):
            ok(f"{t['asset_name']} md 与记录一致")
        else:
            bad(f"{t['asset_name']} md 已过期，运行 render_teardown.py 重新生成")
    return len(fails), lines


def import_json(path, conn=None, db=DB_PATH):
    """导入单个 JSON；传入 conn 时复用连接，否则自开自关。返回 teardown_id。"""
    record = load_record(path)
    own = conn is None
    conn = conn or connect(db)
    if own:
        init_db(conn)
    try:
        teardown_id = upsert_teardown(conn, record)
        variant = record["_variant"]
        print(f"✅ {record['_asset_name']}: teardown_id={teardown_id} 变体={variant}")
        if own:
            checkpoint(conn)
        return teardown_id
    finally:
        if own:
            conn.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = parser.add_subparsers(dest="command", required=True)
    p_import = sub.add_parser("import", help="导入拆解记录 JSON")
    p_import.add_argument("paths", nargs="+", type=Path)
    p_list = sub.add_parser("list", help="列出已入库的拆解")
    p_list.add_argument("--period")
    p_check = sub.add_parser("check", help="一致性检查")
    p_check.add_argument("--excel", type=Path, default=ROOT / "reports" / "防脱洗发水_素材制作与数据管理表_v1.0.xlsx", help="主工作簿路径")
    p_check.add_argument("--no-excel", action="store_true", help="跳过 Excel 核对")
    for p in (p_import, p_list, p_check):
        p.add_argument("--db", type=Path, default=DB_PATH)
    args = parser.parse_args()

    conn = connect(args.db)
    init_db(conn)
    try:
        if args.command == "import":
            for path in args.paths:
                try:
                    import_json(path, conn=conn)
                except ValueError as error:
                    print(error)
                    sys.exit(1)
            checkpoint(conn)
        elif args.command == "list":
            rows = list_teardowns(conn, args.period)
            if not rows:
                print("（暂无拆解记录）")
            for r in rows:
                print(f"  {r['period_id']}  #{r['rank']:>3} {r['asset_name']:<32} {r['hook_variant']}  CTR {r['ctr']:.2f}%  CVR {r['cvr_shallow']:.2f}%  {r['replica_status']}")
            print(f"共 {len(rows)} 条")
        elif args.command == "check":
            excel = None if args.no_excel else args.excel
            n, lines = check(conn, excel)
            print("\n".join(lines))
            print(f"\n{'❌ 检查失败 ' + str(n) + ' 项' if n else '✅ 一致性检查全部通过'}")
            sys.exit(1 if n else 0)
    finally:
        conn.close()


if __name__ == "__main__":
    main()
