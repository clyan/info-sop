# Repository Guidelines

## 项目结构

- `source/` 放平台导出的原始 Excel。单日文件如 `个护1216.xlsx`，区间文件如 `个护1211-13.xlsx`。美妆文件沿用同样的日期格式。
- `reports/` 顶层放管理总表，批次产物按统计日期归档，如 `20261216/` 或 `20261211-20261213/`。每批含榜单 CSV、派生的 `<素材名>_素材拆解.md`、`拆解结果表_<区间>.xlsx`，关键帧随批次放在 `assets/` 下。拆解记录 JSON 是一次性输入，`publish.py --json` 入库后即可删除，不入 git。顶层 `reports/拆解卡片.html` 是单页卡片总览（全部区间数据内嵌，页面内动态筛选），样式在 `internal/scripts/templates/cards.html`。
- 修改选片、入库或周复盘流程前，先读 [每日 SOP](sop/00_使用说明与每日SOP.md) 和 [素材 SOP Skill](.agents/skills/haircare-creative-sop/SKILL.md)，同步检查两处的流程说明。
- `internal/` 下的 `scripts/` 放 Python 脚本，`db/` 放 SQLite 数据库 `creative.db`（入 git），`media/` 放原视频，`templates/` 放空白模板，`tmp/` 放下载和分析中间文件（后三者不入 git）。
- `.venv/` 在仓库顶层，不入 git，依赖由根目录 `requirements.txt` 记录（Python 3.13 + openpyxl + pywin32 + websocket-client）。

## 本地命令

从仓库根目录运行下列 PowerShell 命令。前两行用于首次创建环境。

```powershell
python -m venv .venv
.venv/Scripts/python.exe -m pip install -r requirements.txt
.venv/Scripts/python.exe -X utf8 internal/scripts/prepare_creatives.py --year 2026
.venv/Scripts/python.exe -X utf8 internal/scripts/import_leaderboard.py reports/20261211-20261213/洗护榜单_20261211-20261213.csv
.venv/Scripts/python.exe -X utf8 internal/scripts/extract_media.py --video internal/media/素材_xxx.mp4 --output-dir internal/tmp/analysis/20261211-20261213/防脱固发洗发水_xxxxxxxx
.venv/Scripts/python.exe -X utf8 internal/scripts/publish.py --period 20261211-20261213
```

第三行从 `source/` 重建榜单。加 `--download --download-limit 10` 可分批下载。只跑特定批次时，在命令末尾传入对应的 Excel 路径。第四行把榜单 CSV 导入数据库（幂等）。第五行用本机 Chrome headless 抽帧并提取 16 kHz 单声道 WAV，输出到素材的分析目录。第六行在拆解记录 JSON 写好后一条命令发布：入库 → md → Excel → HTML 卡片 → 检查；不传 `--json` 则只按数据库重新生成产物。

管理表结构由 `internal/scripts/init.py` 定义。生成空白模板直接运行；把现有工作簿升级到当前结构用 `--upgrade <路径>`，会先在旁边留 `.backup_日期` 备份，03 钩子库按变体编号合并、不覆盖已改过的状态。

## 编码与验证

Python 使用四空格缩进和 `snake_case`，路径用 `pathlib.Path`。保留中文导出字段及完整 SPU ID，Excel 和 CSV 中的标识按文本处理。管理表的视频ID 由 01 的素材序号生成（`序号_MMDD_钩子_版本`），不依赖 SPU，产品上架前也能建素材。

**拆解数据流是单一来源**：`internal/db/creative.db`（入 git）是唯一真相。榜单 CSV 和拆解记录 JSON 只是入库的输入格式，入库后所有产物——md / Excel 07 和 03 / HTML 卡片——都只从 SQLite 读取、由 `publish.py` 生成。要改一条拆解，重新写该条的 JSON 再 `publish.py --json` 覆盖入库；不手改派生物，也不保留 JSON。SQLite 表用 STRICT，标识列（SPU ID、预览标识、变体编号）一律 TEXT，指标存百分数原值的 REAL。写 Excel 03 时只写非公式列并按行重算 K/M 公式（`export_workbook.write_hooks`），不改用户维护的 `状态` 列。

当前以本地回归检查为主。修改榜单逻辑后，用 `--output internal/tmp/check` 重跑同一批样例，核对分类、CTR 顺序、前 80 条标记和本地视频链接。改动日期逻辑时，分别检查单日和区间；区间汇总只能用于区间榜单，逐日快照需要逐日明细。改渲染或导出后，跑 `check_workbook.py`（openpyxl 核对表结构与数据）和 `teardown_store.py check --no-excel`（JSON/md/资产/钩子库一致性），再在浏览器打开 `reports/拆解卡片.html` 肉眼确认。

修改工作簿公式时遵守两条约束。openpyxl 预置的公式只用 2007 时代函数：`MAXIFS` 加 `_xlfn.` 前缀会被 Excel 打开时修复删除，`INDEX+MATCH` 数组式在非动态数组模式下按隐式交集求值得 `#N/A`。取最新日期用 `SUMPRODUCT(MAX(…))`，取该日最后一条用 `LOOKUP(2,1/…)`。`verify_workbook.py` 通过 Excel COM 灌模拟数据重算核对，但 01 的素材序号/视频ID 列是文本格式，COM 自动打开时公式可能不重算而返回空串；公式实际结果以人工在 Excel 里打开确认（必要时按 F9）为准。

## 提交与评审

现有提交示例为 `feat: 初始SOP`。沿用简短的类型前缀和中文摘要。提交或 PR 说明应写清改动入口、验证命令以及对现有榜单或管理表的影响。
