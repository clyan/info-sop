# -*- coding: utf-8 -*-
"""
防脱洗发水信息流素材管理体系 · Excel一键生成脚本
从工作台根目录运行 .venv/Scripts/python.exe internal/scripts/init.py。
在同一虚拟环境中安装 openpyxl。生成的模板放在 internal/templates/。
加 --upgrade 时，把 reports/ 下现有工作簿迁移到当前结构，保留已填数据。
"""
import argparse
import shutil
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "internal" / "templates" / "防脱洗发水_素材制作与数据管理表_v1.0.xlsx"
LAST_ROW = 500

# ---------- 样式 ----------
HDR_FILL = PatternFill("solid", fgColor="4472C4")
HDR_FONT = Font(color="FFFFFF", bold=True, size=11)
KEY_FILL = PatternFill("solid", fgColor="FFF2CC")   # 公式/主键列标黄
TITLE_FONT = Font(bold=True, size=14, color="1F3864")
WRAP = Alignment(wrap_text=True, vertical="top")
THIN = Border(*[Side(style="thin", color="D9D9D9")] * 4)


def make_sheet(wb, name, headers, widths, tab_color=None):
    ws = wb.create_sheet(name)
    if tab_color:
        ws.sheet_properties.tabColor = tab_color
    for i, h in enumerate(headers, 1):
        c = ws.cell(1, i, h)
        c.fill, c.font, c.alignment, c.border = HDR_FILL, HDR_FONT, WRAP, THIN
        ws.column_dimensions[get_column_letter(i)].width = widths[i - 1]
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 30
    return ws


def dv(ws, col_letter, options, first_row=2, last_row=LAST_ROW):
    d = DataValidation(type="list", formula1='"' + ",".join(options) + '"',
                       allow_blank=True, showDropDown=False)
    ws.add_data_validation(d)
    d.add(f"{col_letter}{first_row}:{col_letter}{last_row}")


def fill_formula(ws, col_letter, formula, first_row=2, last_row=LAST_ROW, fill=True):
    for r in range(first_row, last_row + 1):
        c = ws[f"{col_letter}{r}"]
        c.value = formula.replace("{r}", str(r))
        if fill:
            c.fill = KEY_FILL


def text_columns(ws, letters, first_row=2, last_row=LAST_ROW):
    """标识列强制文本，防止 Excel 把长数字截成 15 位有效数字。"""
    for letter in letters:
        for r in range(first_row, last_row + 1):
            ws[f"{letter}{r}"].number_format = "@"


def date_columns(ws, letters, first_row=2, last_row=LAST_ROW):
    for letter in letters:
        for r in range(first_row, last_row + 1):
            ws[f"{letter}{r}"].number_format = "yyyy-mm-dd"


# 各表列定义。升级旧工作簿时按表头名迁移数据，所以列名要稳定。
SHEET0_NAME = "00_使用说明与规则"
SHEET1_NAME = "01_素材主表"
SHEET2_NAME = "02_每日数据快照"
SHEET3_NAME = "03_钩子库"
SHEET4_NAME = "04_分镜脚本交付表"
SHEET5_NAME = "05_淘汰决策日志"
SHEET6_NAME = "06_原始数据池"
SHEET7_NAME = "07_拆解结果表"

SHEET1_HEADERS = ["素材序号", "SPU ID", "SPU名称", "入库日期", "钩子代号", "变体编号", "版本号", "视频ID(公式)",
                  "素材来源类型", "平台视频ID", "文件MD5", "网盘路径", "原始素材ID", "首见日期", "连续上榜天数",
                  "测试假设", "变量维度", "提取元素-钩子", "提取元素-画面", "提取元素-话术",
                  "复刻潜力(1-5)", "制作难度(1-5)", "距入库天数(公式)", "最新CVR(公式)", "最新评分(公式)",
                  "素材状态", "淘汰原因", "拆解稿链接"]
SHEET1_WIDTHS = [10, 22, 20, 11, 10, 11, 8, 22, 12, 30, 34, 30, 30, 11, 11, 34, 12, 26, 26, 26, 10, 10, 12, 12, 12, 12, 14, 40]

SHEET2_HEADERS = ["日期", "视频ID", "CTR%", "浅层CVR%", "3s完播%", "平均播放时长(s)", "更正标记", "备注"]
SHEET2_WIDTHS = [11, 26, 9, 11, 10, 15, 22, 30]

SHEET3_HEADERS = ["钩子代号", "变体编号", "类型名称", "文案/要素", "钩子载体", "触发点", "复刻要点",
                  "适用SPU类型", "状态", "首次投放日期", "在投天数(公式)", "关联视频ID", "最新3s完播%(公式)", "来源", "备注"]
SHEET3_WIDTHS = [10, 11, 12, 40, 11, 18, 36, 14, 10, 12, 12, 24, 14, 18, 40]

SHEET4_HEADERS = ["关联视频ID", "镜头序号", "时间轴", "钩子载体", "画面描述", "字幕/口播文案", "音效/BGM", "版权风险提示", "备注"]
SHEET4_WIDTHS = [26, 10, 14, 11, 30, 36, 20, 16, 20]

SHEET5_HEADERS = ["日期", "视频ID", "淘汰原因", "关键数据", "教训提炼", "是否可复用部分"]
SHEET5_WIDTHS = [11, 26, 14, 24, 36, 26]

SHEET6_HEADERS = ["来源", "商品统一类目V2", "DPA商品名称", "内部SPU名称", "SPUid", "视频号名称",
                  "ctr(%)", "浅层cvr(%)", "3s快滑率(%)", "视频3秒完播率(%)", "平均播放时长", "参考链接(临时,勿存档)"]
SHEET6_WIDTHS = [10, 26, 20, 20, 22, 16, 10, 11, 12, 14, 12, 40]

# 07 是只读导出表：全部由 export_workbook.py 从数据库写入，没有公式列。改数据请改拆解记录 JSON 再重导。
SHEET7_HEADERS = ["区间", "素材名", "预览标识", "商品短名", "SPU ID", "视频号", "榜单排名", "类目排名",
                  "钩子代号", "变体编号", "钩子载体", "开场类型", "产品首现(秒)", "CTR%", "浅层CVR%", "3s完播%",
                  "组中位CTR%", "组中位CVR%", "组中位3s完播%", "复刻潜力(1-5)", "制作难度(1-5)", "复刻状态",
                  "关联视频ID", "一句话结论", "拆解稿路径", "拆解日期"]
SHEET7_WIDTHS = [18, 28, 24, 16, 22, 18, 9, 9, 9, 11, 10, 14, 12, 9, 11, 10, 11, 11, 12, 12, 12, 10, 20, 60, 46, 11]

SHEET1_COL = {name: get_column_letter(i) for i, name in enumerate(SHEET1_HEADERS, 1)}
SHEET2_COL = {name: get_column_letter(i) for i, name in enumerate(SHEET2_HEADERS, 1)}
SHEET3_COL = {name: get_column_letter(i) for i, name in enumerate(SHEET3_HEADERS, 1)}
SHEET7_COL = {name: get_column_letter(i) for i, name in enumerate(SHEET7_HEADERS, 1)}

SHEET1_TEXT_COLS = [SHEET1_COL[c] for c in ("素材序号", "SPU ID", "视频ID(公式)", "平台视频ID", "文件MD5", "原始素材ID", "变体编号")]
SHEET1_DATE_COLS = [SHEET1_COL[c] for c in ("入库日期", "首见日期")]
SHEET2_TEXT_COLS = [SHEET2_COL["视频ID"]]
SHEET2_DATE_COLS = [SHEET2_COL["日期"]]
SHEET3_TEXT_COLS = [SHEET3_COL["关联视频ID"]]
SHEET3_DATE_COLS = [SHEET3_COL["首次投放日期"]]
SHEET4_TEXT_COLS = ["A"]
SHEET5_TEXT_COLS = ["B"]
SHEET5_DATE_COLS = ["A"]
SHEET6_TEXT_COLS = ["E"]
SHEET7_TEXT_COLS = [SHEET7_COL[c] for c in ("区间", "预览标识", "SPU ID", "关联视频ID", "拆解日期")]
SHEET7_DATE_COLS = [SHEET7_COL["拆解日期"]]

# 03 的两条公式列。export_workbook.py 按行重写时复用同一字符串，避免两处定义漂移。
# 公式里 {r} 是行号占位，用 fill_formula 替换。
SHEET3_FORMULA_DAYS = f'=IF({SHEET3_COL["首次投放日期"]}{{r}}="","",TODAY()-{SHEET3_COL["首次投放日期"]}{{r}})'
SHEET3_FORMULA_3S = (
    f'=IF({SHEET3_COL["关联视频ID"]}{{r}}="","",IF(COUNTIF(\'{SHEET2_NAME}\'!$B$2:$B${LAST_ROW},{SHEET3_COL["关联视频ID"]}{{r}})=0,"",'
    f'LOOKUP(2,1/((\'{SHEET2_NAME}\'!$B$2:$B${LAST_ROW}={SHEET3_COL["关联视频ID"]}{{r}})*'
    f'(\'{SHEET2_NAME}\'!$A$2:$A${LAST_ROW}=SUMPRODUCT(MAX((\'{SHEET2_NAME}\'!$B$2:$B${LAST_ROW}={SHEET3_COL["关联视频ID"]}{{r}})*\'{SHEET2_NAME}\'!$A$2:$A${LAST_ROW})))),'
    f'\'{SHEET2_NAME}\'!$E$2:$E${LAST_ROW})))')


def hook_seed():
    """按表头名给出的钩子库种子，缺省列留空。"""
    rows = [
        ("H01", "H01-01", "痛点直击", "你是不是也天天掉头发，枕头全是发？", "文案", "好奇,与我相关", "点名具体掉发场景，越具体越好", "洗发水", "自创", ""),
        ("H02", "H02-01", "结果前置", "从大把掉发到发量翻倍，我只做了这一件事", "画面", "好奇,承诺", "第一帧放前后对比，再倒叙", "洗发水", "自创", ""),
        ("H03", "H03-01", "反常识", "洗头太勤反而加速脱发？医生说了实话", "文案", "好奇,与我相关", "权威+反直觉组合", "洗发水", "自创", ""),
        ("H04", "H04-01", "悬念留白", "千万别这样洗头，尤其是35岁以后的", "文案", "好奇,损失厌恶", "话只说一半，正片必须兑现", "洗发水", "自创", ""),
        ("H05", "H05-01", "身份圈人", "天天熬夜加班的，这条头皮救星别划走", "文案", "与我相关,承诺", "点名人群+具体场景", "头皮精华", "自创", ""),
        ("H06", "H06-01", "权威背书", "博士团队研发，持证防脱不是智商税", "文案", "社会证明", "资质必须真实可查", "洗发水", "自创", ""),
        ("H07", "H07-01", "负面警告", "3个正在毁掉你发际线的错误", "文案", "损失厌恶,好奇", "数字清单式，逐条避坑", "洗发水", "自创", ""),
        ("H08", "H08-01", "声音前置", "【音效】尖叫声+哗啦水声先入，画面后到半秒", "组合", "好奇", "声音比画面早半秒；配生活化环境音；适合浴室/厨房实拍", "染发", "自创", "参考案例: 浴室尖叫+染发梳，3s完播61.6%"),
        ("H01", "H01-02", "痛点直击", "画面：夸张造型光头人物+同框人指向他｜字幕：所有头发稀少的人，我真想扇你们｜2.5秒后转训斥式冲突", "组合", "与我相关,好奇", "用自有洗头/梳头画面带出可见掉发，字幕一句话点名人群；保留「画面停一下、字幕知道在说自己」；原片攻击性台词、明星同款、效果承诺不复用", "洗发水", "大盘拆解", "榜单 20261211-20261213 防脱洗发水第1名｜墨依百货经销部｜CTR 19.37% 3s完播 68.42% 浅层CVR 0.31%｜拆解稿 reports/20261211-20261213/防脱固发洗发水_1a1cae89_素材拆解.md｜待验证：产品首次露出 3秒 vs 10秒"),
        ("H04", "H04-02", "悬念留白", "画面：首帧三瓶产品静物半秒→浴室撞见他人在洗头｜字幕：妈妈 / 你怎么又在用我的洗发水 / 你看都快被你用完了", "组合", "好奇,与我相关,社会证明", "自有场景拍「一人洗头、另一人推门撞见」，首句字幕带「又」字让「好用」从剧情里推出；首帧产品静物半秒先告诉观众卖什么；原片明星同款、「第五次推荐」、名额/半价促销不复用", "洗发水", "大盘拆解", "榜单 20261211-20261213 防脱洗发水第2名｜星索商贸百货｜CTR 15.74% 3s完播 70.73% 浅层CVR 0.64%｜拆解稿 reports/20261211-20261213/防脱固发洗发水_cf874156_素材拆解.md｜前15秒零卖点，「防脱」首次出现在 02:00｜待验证：剧情开头 vs 卖点开头"),
    ]
    keys = ("钩子代号", "变体编号", "类型名称", "文案/要素", "钩子载体", "触发点", "复刻要点",
            "适用SPU类型", "来源", "备注")
    # 种子行的「状态」统一为候选；旧工作簿里已改过的状态在 migrate 时不覆盖
    return [dict(zip(keys, row), 状态="候选") for row in rows]
    return [dict(zip(keys, row)) for row in rows]


def write_records(ws, records, first_row=2):
    """按表头名写记录，不碰公式列。"""
    headers = {c.value: i for i, c in enumerate(ws[1], 1) if c.value}
    for r, record in enumerate(records, first_row):
        for name, value in record.items():
            if name in headers and value not in (None, "") and not name.endswith("(公式)"):
                ws.cell(r, headers[name], value)


def build_sheet0(wb):
    ws = make_sheet(wb, SHEET0_NAME, ["内容", "权重"], [120, 10], tab_color="70AD47")
    ws["A1"] = "防脱洗发水素材制作与数据管理 · 使用说明"
    ws["A1"].font = TITLE_FONT
    lines = [
        "【体系范围】只跟踪'商品统一类目V2'中【头发洗护/造型】分支（防脱/洗发/染发/头皮精华/造型）。其他品类走另一套SOP，不进本表。",
        "",
        "【Sheet结构】01素材主表=素材中央库(1视频1行)｜02每日数据快照=每天追加｜03钩子库=类型+文案变体｜04分镜脚本交付表=给剪辑｜05淘汰决策日志=负样本｜06原始数据池=每日导出暂存｜07拆解结果表=大盘拆解汇总(脚本导出，只读)",
        "",
        "【视频ID规则】素材序号_入库日期MMDD_钩子代号_版本号，如 001_1215_H01_V1。01表H列自动生成，勿手改。素材序号从001起手工递增，不依赖产品是否上架；SPU ID 上架后再填，必须以文本粘贴，否则 Excel 会把 19 位 ID 截成 15 位有效数字。",
        "",
        "【外部参考素材】大盘拆解出的外部视频只进 03 钩子库（来源=大盘拆解），不进 01 主表。拆解结果汇总在 07 表，03/07 都由脚本从拆解记录 JSON 导出，不手填；01 只登记自有或已确认要复刻的素材。",
        "",
        "【每日SOP·约10分钟】",
        "  1. 个护+美妆导出粘贴到06_原始数据池（来源列区分）——1分钟",
        "  2. 类目列筛选：包含'头发洗护'或'头皮'——10秒",
        "  3. 按CTR降序看前80行——10秒",
        "  4. 已入库素材→当天行复制进02快照；未入库但连续3天冒头→登记01主表(ID自动生成)，首见日期和连续上榜天数一起填，再进02——约7分钟",
        "  5. 跌出管理线的→01表状态改'淘汰'，原因写05日志",
        "  6. 清空06池",
        "",
        "【复盘·有数据就做】02透视看CTR连续5天下滑→衰减预警；03钩子库结算状态；05日志看负样本高频原因",
        "",
        "【排测试·用户指定即排】说「测 X」就排，不等复盘。候选变体也可排（目的是验证候选）。新素材先在01建行拿视频ID，再按镜头写04。一条素材只测一个变量。",
        "",
        "【评分权重·改B列数字全表刷新】",
    ]
    r = 3
    for t in lines:
        ws[f"A{r}"] = t
        ws[f"A{r}"].alignment = WRAP
        r += 1
    ws[f"A{r}"] = "权重项"
    ws[f"B{r}"] = "权重"
    ws[f"A{r}"].font = ws[f"B{r}"].font = Font(bold=True)
    weights = [("浅层CVR", 0.4), ("新鲜度", 0.3), ("复刻潜力", 0.2), ("制作难度(反向)", 0.1)]
    for name, w in weights:
        r += 1
        ws[f"A{r}"] = name
        ws[f"B{r}"] = w
    config_rows = {"cvr": r - 3, "fresh": r - 2, "potential": r - 1, "diff": r}
    r += 2
    ws[f"A{r}"] = "【评分口径】最新CVR 按百分数存（如 0.31 表示 0.31%）。评分 = CVR ÷ 组内参考CVR × 100 × 0.4 + 新鲜度 × 0.3 + 复刻潜力×20 × 0.2 − 制作难度×20 × 0.1。参考CVR 默认 8.95（2026-12-11~13 防脱洗发水组中位数），改 B 列下方「参考CVR」即可。"
    ws[f"A{r}"].alignment = WRAP
    r += 1
    ws[f"A{r}"] = "参考CVR(%)"
    ws[f"B{r}"] = 8.95
    config_rows["ref_cvr"] = r
    r += 2
    ws[f"A{r}"] = "【颜色约定】黄色底=公式列勿手改；红色字=评分<60待淘汰；灰色底=已淘汰归档"
    ws[f"A{r}"].alignment = WRAP
    return config_rows


def build_sheet1(wb, cfg):
    ws = make_sheet(wb, SHEET1_NAME, SHEET1_HEADERS, SHEET1_WIDTHS, tab_color="4472C4")
    C = SHEET1_COL
    dv(ws, C["钩子代号"], ["H01", "H02", "H03", "H04", "H05", "H06", "H07", "H08"])
    dv(ws, C["版本号"], ["V1", "V2", "V3"])
    dv(ws, C["素材来源类型"], ["外部视频号", "自拍产品", "自拍口播", "混剪", "直播切片"])
    dv(ws, C["变量维度"], ["钩子", "人设", "场景", "卖点顺序", "价格前置", "声音"])
    dv(ws, C["素材状态"], ["待分析", "分析中", "已交付剪辑", "已投放", "衰减", "淘汰"])
    dv(ws, C["淘汰原因"], ["钩子失效", "钩子与主体脱节", "人群错配", "成本超标", "素材疲劳", "合规风险", "制作问题"])
    text_columns(ws, SHEET1_TEXT_COLS)
    date_columns(ws, SHEET1_DATE_COLS)
    # 素材序号：该行有内容时取上方最大序号 + 1，首行为 001；被公式列引用后不要再手改
    fill_formula(ws, C["素材序号"],
                 f'=IF(COUNTA({C["SPU名称"]}{{r}}:{C["拆解稿链接"]}{{r}})=0,"",'
                 f'TEXT(MAX($A$1:A{{r}})+1,"000"))', fill=False)
    fill_formula(ws, C["视频ID(公式)"], f'=IF(OR({C["素材序号"]}{{r}}="",{C["入库日期"]}{{r}}=""),"",{C["素材序号"]}{{r}}&"_"&TEXT({C["入库日期"]}{{r}},"MMDD")&"_"&{C["钩子代号"]}{{r}}&"_"&{C["版本号"]}{{r}})')
    fill_formula(ws, C["距入库天数(公式)"], f'=IF({C["入库日期"]}{{r}}="","",TODAY()-{C["入库日期"]}{{r}})')
    # 最新CVR：按 02 中该视频ID的最大日期取值，同日多条取最下面一条（更正行）。
    # 只用 2007 时代函数：SUMPRODUCT(MAX(…)) 求最大日期，LOOKUP(2,1/…) 自带数组语义不需 CSE。
    # 不要用 MAXIFS/INDEX+MATCH 数组式：openpyxl 预置的 _xlfn.MAXIFS 会被 Excel 修复时删掉，
    # INDEX+MATCH 数组式打开时按隐式交集求值得 #N/A。
    fill_formula(ws, C["最新CVR(公式)"],
                 f'=IF({C["视频ID(公式)"]}{{r}}="","",IF(COUNTIF(\'{SHEET2_NAME}\'!$B$2:$B${LAST_ROW},{C["视频ID(公式)"]}{{r}})=0,"无数据",'
                 f'LOOKUP(2,1/((\'{SHEET2_NAME}\'!$B$2:$B${LAST_ROW}={C["视频ID(公式)"]}{{r}})*'
                 f'(\'{SHEET2_NAME}\'!$A$2:$A${LAST_ROW}=SUMPRODUCT(MAX((\'{SHEET2_NAME}\'!$B$2:$B${LAST_ROW}={C["视频ID(公式)"]}{{r}})*\'{SHEET2_NAME}\'!$A$2:$A${LAST_ROW})))),'
                 f'\'{SHEET2_NAME}\'!$D$2:$D${LAST_ROW})))')
    # 评分：CVR 项按参考CVR归一到 0-100，再乘权重；其余项不变
    fill_formula(ws, C["最新评分(公式)"],
                 f'=IF(NOT(ISNUMBER({C["最新CVR(公式)"]}{{r}})),"",'
                 f'ROUND(MIN(100,{C["最新CVR(公式)"]}{{r}}/\'{SHEET0_NAME}\'!$B${cfg["ref_cvr"]}*100)*\'{SHEET0_NAME}\'!$B${cfg["cvr"]}'
                 f'+MAX(0,7-{C["距入库天数(公式)"]}{{r}})*\'{SHEET0_NAME}\'!$B${cfg["fresh"]}'
                 f'+{C["复刻潜力(1-5)"]}{{r}}*20*\'{SHEET0_NAME}\'!$B${cfg["potential"]}'
                 f'-{C["制作难度(1-5)"]}{{r}}*20*\'{SHEET0_NAME}\'!$B${cfg["diff"]},1))')
    ws.conditional_formatting.add(f"{C['最新评分(公式)']}2:{C['最新评分(公式)']}{LAST_ROW}",
                                  CellIsRule(operator="lessThan", formula=["60"], font=Font(color="C00000", bold=True)))
    return ws


def build_sheet2(wb):
    ws = make_sheet(wb, SHEET2_NAME, SHEET2_HEADERS, SHEET2_WIDTHS, tab_color="ED7D31")
    text_columns(ws, SHEET2_TEXT_COLS)
    date_columns(ws, SHEET2_DATE_COLS)
    dv(ws, SHEET2_COL["更正标记"], ["更正"], last_row=LAST_ROW)
    ws["K1"] = "← 每天只追加行，历史行永不修改。CTR列可选中后插入迷你图看衰减"
    ws["L1"] = "更正行：复制原行，改「更正标记」为「更正」，备注写原记录日期。分析取同日最后一条有效行。"
    return ws


def build_sheet3(wb):
    ws = make_sheet(wb, SHEET3_NAME, SHEET3_HEADERS, SHEET3_WIDTHS, tab_color="FFC000")
    C = SHEET3_COL
    dv(ws, C["钩子载体"], ["文案", "画面", "声音", "组合"])
    dv(ws, C["触发点"], ["好奇", "与我相关", "社会证明", "损失厌恶", "承诺"])
    dv(ws, C["适用SPU类型"], ["洗发水", "染发", "头皮精华"])
    dv(ws, C["状态"], ["候选", "测试中", "已验证", "衰减"])
    dv(ws, C["来源"], ["大盘拆解", "自创", "竞品参考"])
    text_columns(ws, SHEET3_TEXT_COLS)
    date_columns(ws, SHEET3_DATE_COLS)
    # 最新3s完播：按关联视频ID在02中取最大日期的值，同日多条取最下面一条（写法见 01 最新CVR）
    fill_formula(ws, C["在投天数(公式)"], SHEET3_FORMULA_DAYS)
    fill_formula(ws, C["最新3s完播%(公式)"], SHEET3_FORMULA_3S)
    write_records(ws, hook_seed())
    return ws


def build_sheet7(wb):
    ws = make_sheet(wb, SHEET7_NAME, SHEET7_HEADERS, SHEET7_WIDTHS, tab_color="2E75B6")
    C = SHEET7_COL
    dv(ws, C["钩子代号"], ["H01", "H02", "H03", "H04", "H05", "H06", "H07", "H08"])
    dv(ws, C["钩子载体"], ["文案", "画面", "声音", "组合"])
    dv(ws, C["开场类型"], ["剧情冲突", "痛点直击", "结果前置", "产品静物前置", "口播自述", "对比展示", "其他"])
    dv(ws, C["复刻状态"], ["仅参考", "待复刻", "已排测试", "已复刻", "不复刻"])
    text_columns(ws, SHEET7_TEXT_COLS)
    date_columns(ws, SHEET7_DATE_COLS)
    ws.freeze_panes = "C2"
    return ws


def build_sheet4(wb):
    ws = make_sheet(wb, SHEET4_NAME, SHEET4_HEADERS, SHEET4_WIDTHS, tab_color="7030A0")
    dv(ws, "D", ["文案", "画面", "声音", "组合"])
    dv(ws, "H", ["无", "明星脸", "竞品对比", "极限词", "其他"])
    text_columns(ws, SHEET4_TEXT_COLS)
    # 视频ID 不在 01 中 → 红底
    ws.conditional_formatting.add(
        f"A2:A{LAST_ROW}",
        FormulaRule(formula=[f'AND($A2<>"",COUNTIF(\'{SHEET1_NAME}\'!${SHEET1_COL["视频ID(公式)"]}$2:${SHEET1_COL["视频ID(公式)"]}${LAST_ROW},$A2)=0)'],
                    fill=PatternFill("solid", fgColor="F8CBAD")))
    return ws


def build_sheet5(wb):
    ws = make_sheet(wb, SHEET5_NAME, SHEET5_HEADERS, SHEET5_WIDTHS, tab_color="C00000")
    dv(ws, "C", ["钩子失效", "钩子与主体脱节", "人群错配", "成本超标", "素材疲劳", "合规风险", "制作问题"])
    text_columns(ws, SHEET5_TEXT_COLS)
    date_columns(ws, SHEET5_DATE_COLS)
    return ws


def build_sheet6(wb):
    ws = make_sheet(wb, SHEET6_NAME, SHEET6_HEADERS, SHEET6_WIDTHS, tab_color="A6A6A6")
    dv(ws, "A", ["个护", "美妆"])
    text_columns(ws, SHEET6_TEXT_COLS)
    ws["N1"] = "← 每日暂存区：粘贴→筛选洗护类→CTR排序→处理→清空。此表数据永不长期保留"
    return ws


def build_workbook():
    wb = Workbook()
    wb.remove(wb.active)
    cfg = build_sheet0(wb)
    build_sheet1(wb, cfg)
    build_sheet2(wb)
    build_sheet3(wb)
    build_sheet4(wb)
    build_sheet5(wb)
    build_sheet6(wb)
    build_sheet7(wb)
    return wb


def read_rows(ws):
    """按表头把旧表读成 list[dict]。"""
    headers = [c.value for c in ws[1]]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not any(v not in (None, "") for v in row):
            continue
        rows.append({h: v for h, v in zip(headers, row) if h})
    return rows


def migrate(src, dst):
    """把旧工作簿的数据按表头名搬到新结构。公式列和旧示例行不迁。

    03 钩子库：旧表已有的变体保留在原行位（含用户改过的状态），新种子只补旧表没有的变体编号。
    其他表：清空新表数据区后整表重写。
    """
    old = load_workbook(src)
    new = build_workbook()
    for name in (SHEET1_NAME, SHEET2_NAME, SHEET4_NAME, SHEET5_NAME, SHEET6_NAME, SHEET7_NAME):
        if name in old.sheetnames:
            clear_data(new[name])
            write_records(new[name], read_rows(old[name]))
    if SHEET3_NAME in old.sheetnames:
        merge_hooks(new[SHEET3_NAME], read_rows(old[SHEET3_NAME]))
    # 00 页权重沿用旧值
    if SHEET0_NAME in old.sheetnames:
        o0, n0 = old[SHEET0_NAME], new[SHEET0_NAME]
        for r in range(1, o0.max_row + 1):
            label = o0.cell(r, 1).value
            if label in ("浅层CVR", "新鲜度", "复刻潜力", "制作难度(反向)") and o0.cell(r, 2).value is not None:
                for nr in range(1, n0.max_row + 1):
                    if n0.cell(nr, 1).value == label:
                        n0.cell(nr, 2, o0.cell(r, 2).value)
    new.save(dst)
    return new


def clear_data(ws):
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if not (isinstance(c.value, str) and c.value.startswith("=")):
                c.value = None


def merge_hooks(ws, old_records):
    """旧变体按编号覆盖种子同编号行，旧表没有的种子保留，旧表独有的追加。"""
    clear_data(ws)
    write_records(ws, hook_seed())
    headers = {c.value: i for i, c in enumerate(ws[1], 1) if c.value}
    variant_col = headers["变体编号"]
    seed_rows = {ws.cell(r, variant_col).value: r for r in range(2, ws.max_row + 1) if ws.cell(r, variant_col).value}
    next_row = max(seed_rows.values(), default=1) + 1
    for record in old_records:
        variant = record.get("变体编号")
        if variant in seed_rows:
            target = seed_rows[variant]
        else:
            target = next_row
            next_row += 1
        for name, value in record.items():
            if name in headers and value not in (None, "") and not name.endswith("(公式)"):
                ws.cell(target, headers[name], value)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--upgrade", type=Path, help="把该工作簿迁移到当前结构，原地覆盖")
    parser.add_argument("--output", type=Path, default=OUT)
    args = parser.parse_args()
    if args.upgrade:
        src = args.upgrade.resolve()
        backup = src.with_name(f"{src.stem}.backup_{date.today():%Y%m%d}{src.suffix}")
        if not backup.exists():
            shutil.copy2(src, backup)
            print(f"已备份到 {backup}")
        migrate(src, src)
        print(f"✅ 已迁移: {src}")
        return
    args.output.parent.mkdir(parents=True, exist_ok=True)
    build_workbook().save(args.output)
    print(f"✅ 已生成: {args.output}")
    print("包含8个Sheet: 00说明 / 01主表 / 02快照 / 03钩子库(预填8类种子) / 04分镜表 / 05淘汰日志 / 06数据池 / 07拆解结果表(只读导出)")
    print("已内置: 下拉枚举、文本格式标识列、视频ID公式、按最新日期取数的 CVR/完播公式、评分公式(引用00页可调权重)、条件格式")


if __name__ == "__main__":
    main()
