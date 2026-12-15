# -*- coding: utf-8 -*-
"""
防脱洗发水信息流素材管理体系 · Excel一键生成脚本
运行: pip install openpyxl && python init.py
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

OUT = "防脱洗发水_素材制作与数据管理表_v1.0.xlsx"

# ---------- 样式 ----------
HDR_FILL = PatternFill("solid", fgColor="4472C4")
HDR_FONT = Font(color="FFFFFF", bold=True, size=11)
KEY_FILL = PatternFill("solid", fgColor="FFF2CC")   # 公式/主键列标黄
TITLE_FONT = Font(bold=True, size=14, color="1F3864")
WRAP = Alignment(wrap_text=True, vertical="top")
THIN = Border(*[Side(style="thin", color="D9D9D9")]*4)

def make_sheet(wb, name, headers, widths=None, tab_color=None):
    ws = wb.create_sheet(name)
    if tab_color: ws.sheet_properties.tabColor = tab_color
    for i, h in enumerate(headers, 1):
        c = ws.cell(1, i, h)
        c.fill, c.font, c.alignment, c.border = HDR_FILL, HDR_FONT, WRAP, THIN
        ws.column_dimensions[get_column_letter(i)].width = (widths[i-1] if widths else 18)
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 30
    return ws

def dv(ws, col_letter, options, first_row=2, last_row=500):
    d = DataValidation(type="list", formula1='"' + ",".join(options) + '"',
                       allow_blank=True, showDropDown=False)
    ws.add_data_validation(d)
    d.add(f"{col_letter}{first_row}:{col_letter}{last_row}")

def fill_formula(ws, col_letter, formula, first_row=2, last_row=500, fill=True):
    for r in range(first_row, last_row+1):
        c = ws[f"{col_letter}{r}"]
        c.value = formula.replace("{r}", str(r))
        if fill: c.fill = KEY_FILL

wb = Workbook()
wb.remove(wb.active)

# ============================================================
# Sheet 00 使用说明与规则
# ============================================================
ws = make_sheet(wb, "00_使用说明与规则", ["内容"], [120], tab_color="70AD47")
ws["A1"] = "防脱洗发水素材制作与数据管理 · 使用说明"
ws["A1"].font = TITLE_FONT
lines = [
"【体系范围】只跟踪'商品统一类目V2'中【头发洗护/造型】分支（防脱/洗发/染发/头皮精华/造型）。其他品类走另一套SOP，不进本表。",
"",
"【Sheet结构】01素材主表=素材中央库(1视频1行)｜02每日数据快照=每天追加｜03钩子库=类型+文案变体｜04分镜脚本交付表=给剪辑｜05淘汰决策日志=负样本｜06原始数据池=每日导出暂存",
"",
"【视频ID规则】SPU尾号_日期MMDD_钩子代号_版本号，如 309240_1211_H01_V1。01表E列自动生成，勿手改。",
"",
"【每日SOP·约10分钟】",
"  1. 个护+美妆导出粘贴到06_原始数据池（来源列区分）——1分钟",
"  2. 类目列筛选：包含'头发洗护'或'头皮'——10秒",
"  3. 按CTR降序看前80行——10秒",
"  4. 已入库素材→当天行复制进02快照；未入库但连续3天冒头→登记01主表(填4格ID自动生成)再进02——约7分钟",
"  5. 跌出管理线的→01表状态改'淘汰'，原因写05日志",
"  6. 清空06池",
"",
"【每周SOP·周五30分钟】02透视看CTR连续5天下滑→衰减预警；03钩子库结算状态；05日志看负样本高频原因；从已验证钩子排下周计划(写04分镜表)",
"",
"【评分权重·改B列数字全表刷新】",
]
r = 3
for t in lines:
    ws[f"A{r}"] = t; ws[f"A{r}"].alignment = WRAP; r += 1
ws[f"A{r}"] = "权重项"; ws[f"B{r}"] = "权重"; ws[f"A{r}"].font = ws[f"B{r}"].font = Font(bold=True)
weights = [("浅层CVR", 0.4), ("新鲜度", 0.3), ("复刻潜力", 0.2), ("制作难度(反向)", 0.1)]
for name, w in weights:
    r += 1; ws[f"A{r}"] = name; ws[f"B{r}"] = w
w_row = {"cvr": r-3, "fresh": r-2, "potential": r-1, "diff": r}
r += 2
ws[f"A{r}"] = "【颜色约定】黄色底=今日Top3重点观察；红色字=评分<60待淘汰；灰色底=已淘汰归档"
ws[f"A{r}"].alignment = WRAP
config_rows = w_row

# ============================================================
# Sheet 01 素材主表
# ============================================================
h1 = ["SPU ID","SPU名称","入库日期","钩子代号","版本号","视频ID(公式)","素材来源类型",
      "平台视频ID","文件MD5","网盘路径","原始素材ID","测试假设","变量维度",
      "提取元素-钩子","提取元素-画面","提取元素-话术","复刻潜力(1-5)","制作难度(1-5)",
      "距入库天数(公式)","最新CVR(公式)","最新评分(公式)","素材状态","淘汰原因"]
ws1 = make_sheet(wb, "01_素材主表", h1,
      [16,20,11,10,8,22,12,22,30,30,22,34,12,26,26,26,10,10,12,12,12,12,14],
      tab_color="4472C4")
dv(ws1, "D", ["H01","H02","H03","H04","H05","H06","H07","H08"])
dv(ws1, "E", ["V1","V2","V3"])
dv(ws1, "G", ["外部视频号","自拍产品","自拍口播","混剪","直播切片"])
dv(ws1, "M", ["钩子","人设","场景","卖点顺序","价格前置","声音"])
dv(ws1, "V", ["待分析","分析中","已交付剪辑","已投放","衰减","淘汰"])
dv(ws1, "W", ["钩子失效","钩子与主体脱节","人群错配","成本超标","素材疲劳","合规风险","制作问题"])
fill_formula(ws1, "F", '=IF(A{r}="","",RIGHT(TEXT(A{r},"0"),6)&"_"&TEXT(C{r},"MMDD")&"_"&D{r}&"_"&E{r})')
fill_formula(ws1, "S", '=IF(C{r}="","",TODAY()-C{r})')
# 最新CVR: 从02快照取该视频ID最新日期的浅层cvr
fill_formula(ws1, "T", '=IF(F{r}="","",IFERROR(LOOKUP(2,1/(\'02_每日数据快照\'!$B$2:$B$500=F{r}),\'02_每日数据快照\'!$D$2:$D$500),"无数据"))')
# 最新评分: 引用00页权重
fill_formula(ws1, "U",
    '=IF(T{r}="","",ROUND(T{r}*\'00_使用说明与规则\'!$B${cvr}'
    '+MAX(0,7-S{r})*\'00_使用说明与规则\'!$B${fresh}'
    '+Q{r}*20*\'00_使用说明与规则\'!$B${potential}'
    '-R{r}*20*\'00_使用说明与规则\'!$B${diff},1))'
    .replace("${cvr}", str(config_rows["cvr"])).replace("${fresh}", str(config_rows["fresh"]))
    .replace("${potential}", str(config_rows["potential"])).replace("${diff}", str(config_rows["diff"])))
# 条件格式: 评分<60红字
ws1.conditional_formatting.add("U2:U500",
    CellIsRule(operator="lessThan", formula=["60"], font=Font(color="C00000", bold=True)))

# ============================================================
# Sheet 02 每日数据快照
# ============================================================
h2 = ["日期","视频ID","CTR%","浅层CVR%","3s完播%","平均播放时长(s)","备注"]
ws2 = make_sheet(wb, "02_每日数据快照", h2, [11,24,9,11,10,15,30], tab_color="ED7D31")
ws2["I1"] = "← 每天只追加行，历史行永不修改。CTR列可选中后插入迷你图看衰减"

# ============================================================
# Sheet 03 钩子库
# ============================================================
h3 = ["钩子代号","变体编号","类型名称","文案/要素","钩子载体","触发点","复刻要点",
      "适用SPU类型","状态","首次投放日期","在投天数(公式)","最新3s完播%(公式)","备注"]
ws3 = make_sheet(wb, "03_钩子库", h3, [10,10,12,36,11,18,36,14,10,12,12,14,24], tab_color="FFC000")
dv(ws3, "E", ["文案","画面","声音","组合"])
dv(ws3, "F", ["好奇","与我相关","社会证明","损失厌恶","承诺"])
dv(ws3, "H", ["洗发水","染发","头皮精华"])
dv(ws3, "I", ["候选","测试中","已验证","衰减"])
fill_formula(ws3, "K", '=IF(J{r}="","",TODAY()-J{r})')
fill_formula(ws3, "L", '=IF(B{r}="","",IFERROR(LOOKUP(2,1/(\'02_每日数据快照\'!$B$2:$B$500=INDEX(\'01_素材主表\'!$F:$F,MATCH(B{r}&"*",\'01_素材主表\'!$F:$F,0))),\'02_每日数据快照\'!$E$2:$E$500),""))')
seed = [
 ["H01","H01-01","痛点直击","你是不是也天天掉头发，枕头全是发？","文案","好奇,与我相关","点名具体掉发场景，越具体越好","洗发水","候选",None,None,None,""],
 ["H02","H02-01","结果前置","从大把掉发到发量翻倍，我只做了这一件事","画面","好奇,承诺","第一帧放前后对比，再倒叙","洗发水","候选",None,None,None,""],
 ["H03","H03-01","反常识","洗头太勤反而加速脱发？医生说了实话","文案","好奇,与我相关","权威+反直觉组合","洗发水","候选",None,None,None,""],
 ["H04","H04-01","悬念留白","千万别这样洗头，尤其是35岁以后的","文案","好奇,损失厌恶","话只说一半，正片必须兑现","洗发水","候选",None,None,None,""],
 ["H05","H05-01","身份圈人","天天熬夜加班的，这条头皮救星别划走","文案","与我相关,承诺","点名人群+具体场景","头皮精华","候选",None,None,None,""],
 ["H06","H06-01","权威背书","博士团队研发，持证防脱不是智商税","文案","社会证明","资质必须真实可查","洗发水","候选",None,None,None,""],
 ["H07","H07-01","负面警告","3个正在毁掉你发际线的错误","文案","损失厌恶,好奇","数字清单式，逐条避坑","洗发水","候选",None,None,None,""],
 ["H08","H08-01","声音前置","【音效】尖叫声+哗啦水声先入，画面后到半秒","组合","好奇","声音比画面早半秒；配生活化环境音；适合浴室/厨房实拍","染发","候选",None,None,None,"参考案例: 浴室尖叫+染发梳，3s完播61.6%"],
]
for i, row in enumerate(seed, 2):
    for j, v in enumerate(row, 1):
        if v is not None: ws3.cell(i, j, v)

# ============================================================
# Sheet 04 分镜脚本交付表
# ============================================================
h4 = ["关联视频ID","镜头序号","时间轴","钩子载体","画面描述","字幕/口播文案","音效/BGM","版权风险提示","备注"]
ws4 = make_sheet(wb, "04_分镜脚本交付表", h4, [24,10,14,11,30,36,20,16,20], tab_color="7030A0")
dv(ws4, "D", ["文案","画面","声音","组合"])
dv(ws4, "H", ["无","明星脸","竞品对比","极限词","其他"])
ex = ["309240_1211_H08_V1",1,"00:00-00:01","声音","黑屏渐入浴室实拍","【音效】惊叫声+哗啦水声","","无","示例行，可删"]
for j, v in enumerate(ex, 1): ws4.cell(2, j, v)

# ============================================================
# Sheet 05 淘汰决策日志
# ============================================================
h5 = ["日期","视频ID","淘汰原因","关键数据","教训提炼","是否可复用部分"]
ws5 = make_sheet(wb, "05_淘汰决策日志", h5, [11,24,14,24,36,26], tab_color="C00000")
dv(ws5, "C", ["钩子失效","钩子与主体脱节","人群错配","成本超标","素材疲劳","合规风险","制作问题"])

# ============================================================
# Sheet 06 原始数据池
# ============================================================
h6 = ["来源","商品统一类目V2","DPA商品名称","内部SPU名称","SPUid","视频号名称",
      "ctr(%)","浅层cvr(%)","3s快滑率(%)","视频3秒完播率(%)","平均播放时长","参考链接(临时,勿存档)"]
ws6 = make_sheet(wb, "06_原始数据池", h6,
      [10,26,20,20,22,16,10,11,12,14,12,40], tab_color="A6A6A6")
dv(ws6, "A", ["个护","美妆"])
ws6["N1"] = "← 每日暂存区：粘贴→筛选洗护类→CTR排序→处理→清空。此表数据永不长期保留"

# 说明页排到最前
wb.move_sheet("00_使用说明与规则", offset=-(len(wb.sheetnames)-1))
wb.save(OUT)
print(f"✅ 已生成: {OUT}")
print("包含7个Sheet: 00说明 / 01主表 / 02快照 / 03钩子库(预填8类种子) / 04分镜表 / 05淘汰日志 / 06数据池")
print("已内置: 下拉枚举、视频ID公式、评分公式(引用00页可调权重)、条件格式、8条钩子种子")
