"""Rank haircare exports and optionally download their video previews."""

import argparse
import csv
import hashlib
import os
import posixpath
import re
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, timedelta
from http.client import HTTPException
from pathlib import Path
from tempfile import NamedTemporaryFile
from time import monotonic
from urllib.error import HTTPError, URLError
from urllib.parse import parse_qs, urlsplit
from urllib.request import ProxyHandler, build_opener, urlopen
from xml.etree import ElementTree as ET
from zipfile import ZipFile


WORKSPACE_ROOT = Path(__file__).resolve().parents[2]


def read_sheets(path):
    with ZipFile(path) as book:
        def xml(name):
            return ET.fromstring(book.read(name))

        strings = []
        if "xl/sharedStrings.xml" in book.namelist():
            strings = [
                "".join(node.text or "" for node in item.findall(".//{*}t"))
                for item in xml("xl/sharedStrings.xml")
            ]
        relations = {
            item.get("Id"): item.get("Target")
            for item in xml("xl/_rels/workbook.xml.rels")
        }
        workbook = xml("xl/workbook.xml")
        formats = xml("xl/styles.xml").find("{*}cellXfs") if "xl/styles.xml" in book.namelist() else ()
        percent_styles = {
            str(i) for i, fmt in enumerate(list(formats) if formats is not None else ())
            if fmt.get("numFmtId") in {"9", "10"}
        }
        for sheet in workbook.findall(".//{*}sheet"):
            relation_id = next(value for key, value in sheet.attrib.items() if key.endswith("}id"))
            target = relations[relation_id]
            sheet_path = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
            rows = []
            for row in xml(sheet_path).findall(".//{*}row"):
                cells = {}
                for cell in row.findall("{*}c"):
                    value = cell.findtext("{*}v", "")
                    if cell.get("t") == "s":
                        value = strings[int(value)]
                    elif cell.get("t") == "inlineStr":
                        value = "".join(node.text or "" for node in cell.findall(".//{*}t"))
                    elif value and cell.get("s") in percent_styles and cell.get("t") in (None, "n"):
                        value = str(float(value) * 100)
                    column = cell.get("r").rstrip("0123456789")
                    cells[column] = value
                rows.append((row.get("r"), cells))
            yield sheet.get("name"), rows


def filename_period(path, year):
    match = re.fullmatch(r"(个护|美妆)[ _-]?(\d{4})(?:-(\d{2}|\d{4}))?", path.stem)
    if not match:
        raise ValueError(f"无法从文件名识别来源和日期：{path.name}")
    source, start, end = match.groups()
    end = end or start
    if len(end) == 2:
        end = start[:2] + end
    first = date(year, int(start[:2]), int(start[2:]))
    last = date(year, int(end[:2]), int(end[2:]))
    if last < first:
        raise ValueError(f"日期区间倒序：{path.name}")
    return source, first, last


def business_date(value):
    value = value.strip().replace("/", "-")
    if re.fullmatch(r"\d{8}", value):
        return date(int(value[:4]), int(value[4:6]), int(value[6:]))
    if re.fullmatch(r"\d{5}(?:\.0+)?", value):
        return date(1899, 12, 30) + timedelta(days=int(float(value)))
    return date.fromisoformat(value.split("T")[0].split(" ")[0])


def metric(value):
    if not value or value.strip() in {"-", "--", "—"}:
        return None
    return float(value.strip().removesuffix("%"))


def video_key(url):
    address = urlsplit(url)
    if address.scheme not in {"http", "https"} or not address.hostname:
        return ""
    query = parse_qs(address.query)
    for field in ("sha256", "m"):
        value = query.get(field, [""])[0]
        if re.fullmatch(r"[0-9a-fA-F]{32,64}", value):
            return value.lower()
    identity = f"{address.hostname}{address.path}"
    if "snscosdownload" in address.path:
        identity += "?" + query.get("ck", [""])[0]
    return hashlib.sha256(identity.encode()).hexdigest()


def load_export(path, year):
    source, first, last = filename_period(path, year)
    totals = Counter()
    records = []
    periods = set()
    found = False
    for sheet, rows in read_sheets(path):
        if not rows:
            continue
        headers = {name.strip(): col for col, name in rows[0][1].items()}
        category = next((name for name in headers if name.startswith("商品统一类目V2")), None)
        if not category or "ctr(%)" not in headers:
            continue
        found = True
        date_header = next((name for name in ("日期", "数据日期", "统计日期", "业务日期", "时间") if name in headers), None)
        if not date_header:
            periods.add((first, last))
        for row_number, cells in rows[1:]:
            def get(*names):
                return next((cells.get(headers[name], "").strip() for name in names if name in headers), "")

            label = get(category)
            if not label:
                totals["无类目"] += 1
                continue
            period = (first, last)
            if date_header:
                try:
                    day = business_date(get(date_header))
                except ValueError as error:
                    raise ValueError(f"{path.name}/{sheet} 第 {row_number} 行日期无法识别") from error
                if not first <= day <= last:
                    raise ValueError(f"{path.name}/{sheet} 第 {row_number} 行日期超出文件名范围")
                period = (day, day)
            periods.add(period)
            totals["明细"] += 1
            if not any(part in label for part in ("头发洗护", "头皮")):
                continue
            totals["洗护"] += 1
            ctr = metric(get("ctr(%)"))
            if ctr is None:
                totals["缺CTR"] += 1
                continue
            video = get("素材MD5示意(预览)(翻译后)", "视频临时链接", "视频链接")
            records.append({
                "统计开始": period[0].isoformat(), "统计结束": period[1].isoformat(),
                "来源": source, "导出文件": path.name, "工作表": sheet, "行号": row_number,
                "商品类目": label, "商品名称": get("DPA商品名称"), "内部SPU名称": get("内部SPU名称"),
                "SPU ID": get("SPUid(及名称)", "SPUid", "SPU ID").lstrip("'"),
                "视频号": get("视频号名称"), "消费链路": get("商品消费链路"), "CTR%": ctr,
                "浅层CVR%": metric(get("浅层cvr(%)")), "3s快滑率%": metric(get("3s快滑率(%)")),
                "3s完播%": metric(get("视频3秒完播率(%)")), "平均播放时长(s)": metric(get("平均播放时长")),
                "预览标识": video_key(video), "_url": video,
            })
    if not found:
        raise ValueError(f"找不到带类目和 CTR 表头的工作表：{path.name}")
    print(f"{path.name} {dict(totals)}", flush=True)
    return source, periods, records


def mp4_header(path):
    with path.open("rb") as video:
        return video.read(12)[4:8] == b"ftyp"


def download(urls, destination, temp_dir, open_url):
    status = "无预览链接"
    for url in urls:
        temporary = None
        try:
            deadline = monotonic() + 300
            with open_url(url, timeout=20) as response:
                beginning = response.read(12)
                if beginning[4:8] != b"ftyp":
                    status = f"非 MP4 ({response.headers.get_content_type()})"
                    continue
                checksum = hashlib.md5()
                with NamedTemporaryFile(dir=temp_dir, suffix=".part", delete=False) as output:
                    temporary = Path(output.name)
                    chunk = beginning
                    while chunk:
                        if monotonic() > deadline:
                            raise TimeoutError("下载超过五分钟")
                        output.write(chunk)
                        checksum.update(chunk)
                        chunk = response.read1(256 * 1024)
                expected = response.headers.get("Content-Length")
                if expected and temporary.stat().st_size != int(expected):
                    status = "下载未完成"
                    continue
                temporary.replace(destination)
                return "已下载", checksum.hexdigest()
        except HTTPError as error:
            status = f"HTTP {error.code}"
        except (URLError, OSError, HTTPException) as error:
            reason = getattr(error, "reason", error)
            status = f"{type(reason).__name__} {getattr(reason, 'winerror', None) or getattr(reason, 'errno', '')}".strip()
        finally:
            if temporary is not None:
                temporary.unlink(missing_ok=True)
    return status, ""


def write_csv(path, rows, temp_dir):
    with NamedTemporaryFile(mode="w", dir=temp_dir, encoding="utf-8-sig", newline="", delete=False) as output:
        pending = Path(output.name)
        writer = csv.DictWriter(output, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)
    try:
        pending.replace(path)
    finally:
        pending.unlink(missing_ok=True)


def previous_downloads(paths):
    latest = {}
    for path in sorted((path for path in paths if path.is_file()), key=lambda path: path.stat().st_mtime):
        with path.open(encoding="utf-8-sig", newline="") as source:
            for row in csv.DictReader(source):
                key = row.get("预览标识")
                if key:
                    if row.get("本地视频"):
                        row["本地视频"] = (path.parent / row["本地视频"]).resolve()
                    latest[key] = row
    return latest


def ranking_group(record):
    category = record["商品类目"].rsplit("-", 1)[-1]
    name = f'{record["商品名称"]} {record["内部SPU名称"]}'
    anti_hair_loss = any(term in name for term in ("防脱", "防掉发", "固发"))
    if category == "洗发水" and anti_hair_loss:
        return 0, "防脱洗发水"
    if anti_hair_loss and category in {"洗发护发套装", "头皮护理产品", "洗发皂"}:
        return 1, f"防脱相关·{category}"
    if category == "洗发水":
        return 2, "其他洗发水"
    return 3, category


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, default=WORKSPACE_ROOT / "source")
    parser.add_argument("--output", type=Path, default=WORKSPACE_ROOT / "reports")
    parser.add_argument("--video-dir", type=Path, default=WORKSPACE_ROOT / "internal" / "media")
    parser.add_argument("--tmp", type=Path, default=WORKSPACE_ROOT / "internal" / "tmp")
    parser.add_argument("--direct", action="store_true", help="直接连接平台 CDN")
    parser.add_argument("--year", type=int, default=date.today().year)
    parser.add_argument("--top", type=int, default=80)
    parser.add_argument("--download-limit", type=int, default=10, help="每次最多尝试下载的视频数")
    parser.add_argument("--batch", type=int, help="指定去重榜单批次，批次编号从 1 开始")
    parser.add_argument("--workers", type=int, default=8)
    parser.add_argument("--download", action="store_true")
    parser.add_argument("files", type=Path, nargs="*")
    args = parser.parse_args()
    if min(args.top, args.workers, args.download_limit, args.batch if args.batch is not None else 1) < 1:
        parser.error("--top、--workers、--download-limit 和 --batch 必须大于 0")
    files = args.files or sorted(p for p in args.source.glob("*.xlsx") if not p.name.startswith("~$"))
    if not files:
        parser.error("没有找到 .xlsx 导出")
    groups = defaultdict(list)
    coverage = defaultdict(set)
    alternatives = defaultdict(dict)
    try:
        for path in files:
            source, periods, records = load_export(path, args.year)
            for first, last in periods:
                coverage[first.isoformat(), last.isoformat()].add(source)
            for record in records:
                groups[record["统计开始"], record["统计结束"]].append(record)
                if record["预览标识"]:
                    alternatives[record["预览标识"]][record["_url"]] = None
    except ValueError as error:
        parser.exit(2, f"{error}\n")

    args.output.mkdir(parents=True, exist_ok=True)
    args.tmp.mkdir(parents=True, exist_ok=True)
    jobs = {}
    download_queue = {}
    reports = {}
    for period, sources in sorted(coverage.items()):
        seen = set()
        report = []
        category_counts = Counter()
        ranked = sorted(
            ((ranking_group(record), record) for record in groups[period]),
            key=lambda item: (item[0], -item[1]["CTR%"], item[1]["预览标识"], item[1]["SPU ID"]),
        )
        for (priority, category), record in ranked:
            fingerprint = tuple(value for name, value in record.items() if name not in {
                "来源", "导出文件", "工作表", "行号", "_url",
            })
            if record["预览标识"] and fingerprint in seen:
                continue
            seen.add(fingerprint)
            key = record["预览标识"]
            rank = len(report) + 1
            category_counts[category] += 1
            if key:
                jobs[key] = args.video_dir / f"素材_{key}.mp4"
                if rank <= args.top:
                    download_queue[key] = min(priority, download_queue.get(key, priority))
            report.append({
                "排名": rank, "榜单类目": category, "类目排名": category_counts[category],
                "优先队列": "是" if rank <= args.top else "",
                "覆盖来源": "+".join(sorted(sources)),
                **{name: value for name, value in record.items() if name != "_url"},
                "下载状态": "未请求" if key else "无预览链接", "本地视频": "", "文件MD5": "",
            })
        first, last = period
        first_compact, last_compact = first.replace("-", ""), last.replace("-", "")
        filename_date = first_compact if first == last else f"{first_compact}-{last_compact}"
        reports[args.output / filename_date / f"洗护榜单_{filename_date}.csv"] = report or [{
            "统计开始": first, "统计结束": last, "覆盖来源": "+".join(sorted(sources)),
            "说明": "无可排名洗护记录",
        }]
        print(f"{period[0]} ~ {period[1]} {'+'.join(sorted(sources))} 榜单 {len(report)} 行，优先队列 {min(len(report), args.top)} 行", flush=True)

    previous = previous_downloads([
        *reports,
        *(args.output / path.name for path in reports if not path.is_file()),
    ])
    attempts = {}
    results = {}
    for key, path in jobs.items():
        old = previous.get(key, {})
        status = old.get("下载状态", "未请求")
        attempts[key] = int(old.get("下载尝试次数") or (status not in {"未请求", "排队中", "无预览链接"}))
        if path.is_file() and mp4_header(path):
            same_file = old.get("本地视频") == path.resolve()
            checksum = old.get("文件MD5") if same_file else None
            if not checksum:
                with path.open("rb") as video:
                    checksum = hashlib.file_digest(video, "md5").hexdigest()
            results[key] = ("已存在", checksum)
        else:
            results[key] = (status if status not in {"已存在", "已下载"} else "待补下载", "")

    candidates = [key for key in download_queue if not results[key][1]]
    batch_results = {}
    if args.download:
        args.video_dir.mkdir(parents=True, exist_ok=True)
        if args.batch is not None:
            start = (args.batch - 1) * args.download_limit
            requested = list(download_queue)[start:start + args.download_limit]
            selected = [key for key in requested if not results[key][1]]
        else:
            selected = sorted(candidates, key=lambda key: (download_queue[key], attempts[key]))[:args.download_limit]
        print(f"队列已存在 {len(download_queue) - len(candidates)} 个视频，本批尝试 {len(selected)} 个", flush=True)
        open_url = build_opener(ProxyHandler({})).open if args.direct else urlopen
        with ThreadPoolExecutor(max_workers=args.workers) as executor:
            futures = {
                executor.submit(download, alternatives[key], jobs[key], args.tmp, open_url): key
                for key in selected
            }
            for future in as_completed(futures):
                key = futures[future]
                batch_results[key] = future.result()
                attempts[key] += 1
                print(f"本批已处理 {len(batch_results)}/{len(futures)} 个视频", flush=True)
        results.update(batch_results)
        print(f"本批结果 {dict(Counter(status for status, _ in batch_results.values()))}", flush=True)
    for output, report in reports.items():
        output.parent.mkdir(parents=True, exist_ok=True)
        for row in report:
            key = row.get("预览标识")
            if key in results:
                row["下载状态"], row["文件MD5"] = results[key]
                if row["文件MD5"]:
                    row["本地视频"] = os.path.relpath(jobs[key], output.parent)
            if "预览标识" in row:
                row["下载尝试次数"] = attempts.get(key, 0)
        write_csv(output, report, args.tmp)
    return int(any(not checksum for _, checksum in batch_results.values()))


if __name__ == "__main__":
    raise SystemExit(main())
