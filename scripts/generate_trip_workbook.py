#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""行程规划工作簿生成器。

生成一套 12 工作表的通用行程规划 Excel 模板：行程明细、每日概览、交通速查、
物品清单、天气预测、行前准备、航班酒店、机场交通、市内交通、预算明细、
分类汇总、价格依据。

默认生成「空白模板」——所有行程数据均为占位符，不含任何具体地点、日期、
价格或人物信息。可用 --config 传入 JSON 配置文件，在运行时代入真实数据。

用法：
    python3 generate_trip_workbook.py --output trip.xlsx
    python3 generate_trip_workbook.py --output trip.xlsx --config trip.json

依赖：openpyxl（pip install openpyxl）
"""

import argparse
import json
import sys
from datetime import date, datetime
from pathlib import Path

try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("需要 openpyxl，请先执行：pip install openpyxl")


# ----------------------------------------------------------------------------
# 视觉样式（与常见行程表风格一致：橙色标题条 + 微软雅黑 + 网格边框）
# ----------------------------------------------------------------------------
FONT_NAME = "微软雅黑"
TITLE_FILL = PatternFill("solid", fgColor="C2521C")
SECTION_FILL = PatternFill("solid", fgColor="FCE4D6")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")   # 浅黄底：可修改的输入区
HEADER_FILL = PatternFill("solid", fgColor="F2F2F2")
CALC_FILL = PatternFill("solid", fgColor="E2EFDA")    # 浅绿底：公式计算区
WHITE_FONT = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
SECTION_FONT = Font(name=FONT_NAME, size=11, bold=True, color="C2521C")
HEADER_FONT = Font(name=FONT_NAME, size=10, bold=True, color="333333")
BODY_FONT = Font(name=FONT_NAME, size=10, color="333333")
NOTE_FONT = Font(name=FONT_NAME, size=9, color="808080", italic=True)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

PH = "【填写】"          # 通用占位符
PH_DATE = "YYYY-MM-DD"   # 日期占位符
PH_NUM = "【数值】"


def set_title(ws, text, last_col, row=1, height=32):
    """写标题行并合并。"""
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
    c = ws.cell(row=row, column=1, value=text)
    c.fill = TITLE_FILL
    c.font = WHITE_FONT
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[row].height = height
    ws.sheet_view.showGridLines = False


def set_section(ws, text, last_col, row, height=24):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
    c = ws.cell(row=row, column=1, value=text)
    c.fill = SECTION_FILL
    c.font = SECTION_FONT
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[row].height = height


def set_header(ws, headers, row, height=30):
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=col, value=h)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = CENTER
        c.border = BORDER
    ws.row_dimensions[row].height = height


def set_col_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def write_row(ws, row, values, fill=None, height=28, wrap=True):
    for col, v in enumerate(values, 1):
        c = ws.cell(row=row, column=col, value=v)
        c.font = BODY_FONT
        c.border = BORDER
        c.alignment = WRAP_TOP if wrap else CENTER
        if fill:
            c.fill = fill
    ws.row_dimensions[row].height = height


# ----------------------------------------------------------------------------
# 各工作表构建函数
# ----------------------------------------------------------------------------
def sheet_itinerary(wb, cfg):
    """1. 行程明细：逐条记录每一天的时间、交通、游览与提示。"""
    ws = wb.create_sheet("行程明细")
    set_title(ws, "行程规划 · 行程明细（目的地区域 / 日期区间）", 11)
    set_header(ws, ["日期", "星期", "时段", "顺序", "城市/区域", "景点 / 事项",
                    "出行顺序说明", "交通工具", "交通时长(分)", "建议游览(分)", "提示 / 备注"], 2)
    set_col_widths(ws, {"A": 13, "B": 7, "C": 15, "D": 6, "E": 16, "F": 30,
                        "G": 16, "H": 22, "I": 11, "J": 12, "K": 46})

    rows = cfg.get("itinerary")
    if not rows:
        rows = [
            [PH_DATE, "【周X】", "HH:MM-HH:MM", 1, "城市A / 区域", f"景点/事项 {PH}",
             "第1站", PH, 0, 60, f"核心安排；预约/开放时间{PH}"],
            [PH_DATE, "【周X】", "HH:MM-HH:MM", 2, "城市A / 区域", f"转往下一站 {PH}",
             "转乘", PH, 20, 0, f"费用与班次{PH}"],
            [PH_DATE, "【周X】", "HH:MM-HH:MM", 3, "城市B / 区域", f"景点/事项 {PH}",
             "游览", PH, 0, 90, "★核心；⚠需注意；可选 三档标注"],
        ]
    r = 3
    for item in rows:
        write_row(ws, r, item, height=34)
        r += 1
    last = r - 1
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:K{last}"
    return last


def sheet_daily(wb, cfg, detail_last):
    """2. 每日概览：用 COUNTIF/SUMIF 自动汇总行程明细。"""
    ws = wb.create_sheet("每日概览")
    set_title(ws, "每日概览 · 时长与重点（自动汇总行程明细）", 7)
    set_header(ws, ["日期", "星期", "当日安排", "事项数", "交通时长(分)", "游览时长(分)", "当日重点 / 提醒"], 2)
    set_col_widths(ws, {"A": 14, "B": 8, "C": 34, "D": 10, "E": 13, "F": 13, "G": 48})

    rows = cfg.get("daily")
    if not rows:
        rows = [
            [PH_DATE, "【周X】", f"第1天主题 {PH}", "重点与提醒"],
            [PH_DATE, "【周X】", f"第2天主题 {PH}", "重点与提醒"],
            [PH_DATE, "【周X】", f"第3天主题 {PH}", "重点与提醒"],
        ]
    r = 3
    for d, w, plan, note in rows:
        write_row(ws, r, [
            d, w, plan,
            f'=COUNTIF(行程明细!$A$3:$A${max(detail_last, 3)},A{r})',
            f'=SUMIF(行程明细!$A$3:$A${max(detail_last, 3)},A{r},行程明细!$I$3:$I${max(detail_last, 3)})',
            f'=SUMIF(行程明细!$A$3:$A${max(detail_last, 3)},A{r},行程明细!$J$3:$J${max(detail_last, 3)})',
            note,
        ], height=40)
        r += 1
    ws.freeze_panes = "A3"
    return r - 1


def sheet_transport(wb, cfg):
    """3. 交通速查与提醒：区间交通 + 预约/展期/强度提醒。"""
    ws = wb.create_sheet("交通速查与提醒")
    set_title(ws, "交通速查 · 预约与强度提醒", 3)
    set_header(ws, ["主要区间交通（单程）", "时长", "备注 / 费用 / 班次"], 2)
    set_col_widths(ws, {"A": 30, "B": 18, "C": 64})
    legs = cfg.get("transport_legs") or [
        [f"枢纽 → 市区 {PH}", "约 XX 分", f"推荐方式、费用、备选 {PH}"],
        [f"城市A → 城市B {PH}", "约 XX 分", f"推荐方式、费用、班次 {PH}"],
        [f"市区 → 景点 {PH}", "约 XX 分", f"推荐方式、费用 {PH}"],
    ]
    r = 3
    for item in legs:
        write_row(ws, r, item, height=30)
        r += 1
    set_section(ws, "② 预约 / 展期 / 强度提醒（出行前务必确认）", 3, r + 1)
    r += 2
    set_header(ws, ["事项", "类别", "提醒内容"], r)
    r += 1
    notes = cfg.get("reminders") or [
        [f"需预约景点 {PH}", "预约", "官网预约窗口、名额、票价、开放时间"],
        [f"特展 / 活动 {PH}", "展期", "核对展期是否覆盖出行日期、是否需预约"],
        ["单日跨城 / 长途", "强度", "单日车程过长会压缩游玩时间，建议二选一或中途住宿"],
        ["夜间项目返程", "时刻", "核对末班车时间，预留排队与转场缓冲"],
    ]
    for item in notes:
        write_row(ws, r, item, height=38)
        r += 1


def sheet_packing(wb, cfg):
    """4. 出行物品携带清单：分类勾选。"""
    ws = wb.create_sheet("出行物品携带清单")
    set_title(ws, "出行物品携带清单", 6)
    set_header(ws, ["类别", "物品 / 事项", "数量 / 建议", "优先级", "说明 / 提示", "已备 ✓"], 2)
    set_col_widths(ws, {"A": 14, "B": 30, "C": 16, "D": 11, "E": 60, "F": 9})
    groups = cfg.get("packing") or [
        ("① 证件与票据（随身 / 备份）", [
            ["证件", "护照 / 身份证件", "1 份", "★必带", "有效期、签注/签证；拍照存云端并打印备份"],
            ["证件", "往返机票 / 车票行程单", "1 份", "建议", "离线保存，值机与问询备用"],
            ["证件", "酒店 / 住宿预订单", "1 份", "建议", "地址当地语言版备查"],
            ["证件", "景点预约凭证", "若干", "★必带", "截图离线保存，含二维码/预约编号"],
        ]),
        ("② 电子设备与网络", [
            ["电子", "手机 + 充电器", "1 套", "★必带", ""],
            ["电子", "eSIM / 实体 SIM / WiFi", "1 份", "★必带", "出发前装好并测试"],
            ["电子", "充电宝（符合航空规定）", "1-2 个", "★必带", "随身不可托运，注意能量上限"],
            ["电子", "转换插头", "1-2 个", "★必带", "按目的地电压与插孔规格"],
            ["电子", "离线地图 / 翻译 App", "1 套", "建议", "提前下载离线包"],
        ]),
        ("③ 衣物（按温差洋葱式叠穿）", [
            ["衣物", "防风外套 / 厚外套", "1 件", "★必带", "昼夜温差大时必备"],
            ["衣物", "中层保暖（抓绒/毛衣）", "1-2 件", "建议", "可叠穿，白天可脱"],
            ["衣物", "舒适防滑步行鞋", "1 双", "★必带", "日均步行量大，穿惯用的鞋"],
            ["衣物", "雨具（折叠伞 / 雨衣）", "1 份", "建议", "按天气预测决定"],
        ]),
        ("④ 洗漱与药品", [
            ["洗漱", "个人洗漱用品", "1 套", "★必带", "部分地区酒店不提供一次性用品"],
            ["药品", "常用药（肠胃/感冒/止痛/创可贴）", "1 套", "★必带", "核对目的地对成分的管制规定"],
        ]),
        ("⑤ 支付与现金", [
            ["支付", "当地货币现金", PH, "★必带", "小店、交通、储物柜常只收现金"],
            ["支付", "信用卡（Visa/Master 等）", "1-2 张", "★必带", "大额消费；刷卡选当地货币结算"],
            ["支付", "交通卡", "1 张", "建议", "按目的地交通系统选择"],
        ]),
        ("⑥ 其他实用", [
            ["其他", "入境/海关线上申报二维码", "1 份", "★必做", "提前线上填好"],
            ["其他", "便携垃圾袋 / 纸巾", "若干", "建议", "部分地区街头垃圾桶少"],
            ["其他", "购物清单 / 退税凭证袋", "1 套", "建议", "按退税新规整理收据"],
        ]),
    ]
    r = 3
    for title, items in groups:
        set_section(ws, title, 6, r)
        r += 1
        set_header(ws, ["类别", "物品 / 事项", "数量 / 建议", "优先级", "说明 / 提示", "已备 ✓"], r, height=24)
        r += 1
        for item in items:
            write_row(ws, r, item + ["☐"], height=28)
            r += 1


def sheet_weather(wb, cfg):
    """5. 出行天气预测：按天记录天气、气温、降水与穿衣建议。"""
    ws = wb.create_sheet("出行天气预测")
    set_title(ws, "出行天气预测与穿衣建议", 8)
    set_header(ws, ["日期", "星期", "主要目的地", "天气", "气温 高/低", "降水概率", "行程提示", "穿衣建议"], 2)
    set_col_widths(ws, {"A": 14, "B": 8, "C": 18, "D": 16, "E": 13, "F": 11, "G": 46, "H": 40})
    rows = cfg.get("weather") or [
        [PH_DATE, "【周X】", "目的地 A", "【天气】", "【高/低 ℃】", "【%】", "对应当日行程的提示", "按温差给出穿衣建议"],
        [PH_DATE, "【周X】", "目的地 B", "【天气】", "【高/低 ℃】", "【%】", "对应当日行程的提示", "按温差给出穿衣建议"],
    ]
    r = 3
    for item in rows:
        write_row(ws, r, item, height=42)
        r += 1
    set_section(ws, "数据来源与时效提醒", 8, r + 1)
    set_header(ws, ["项目", "", "", "", "", "", "说明", "建议"], r + 2, height=24)
    write_row(ws, r + 3, ["数据来源", "", "", "", "", "", "注明所用公开预报来源", "多来源交叉参考取一致趋势"], height=36)
    write_row(ws, r + 4, ["时效提醒", "", "", "", "", "", "逾 7 天预报准确度明显下降", "出发前 3 天复核官方气象机构最新预报"], height=36)
    write_row(ws, r + 5, ["穿衣总原则", "", "", "", "", "", "内层+中层+外层，按温度随时增减", "雨天湿冷、防滑、随身雨具"], height=36)


def sheet_prep(wb, cfg):
    """6. 行前准备注意事项：换汇/网络/票券/入境/电源等勾选清单。"""
    ws = wb.create_sheet("行前准备注意事项")
    set_title(ws, "行前准备注意事项（换汇 / 网络 / 交通 / 入境 / 电源等）", 5)
    set_header(ws, ["类别", "事项", "具体说明 / 操作要点", "重要度", "完成 ✓"], 2)
    set_col_widths(ws, {"A": 16, "B": 22, "C": 80, "D": 11, "E": 9})
    groups = cfg.get("prep") or [
        ("① 换汇与支付", [
            ["换汇与支付", "现金准备", "按日均开销估算现金量；小店/交通/门票常只收现金", "★必做"],
            ["换汇与支付", "换汇渠道", "银行预约换汇通常优于机场柜台；机场仅换小额应急", "建议"],
            ["换汇与支付", "境外取现", "确认 ATM 网络与手续费，备低手续费卡", "建议"],
        ]),
        ("② 网络与通讯", [
            ["网络与通讯", "eSIM / SIM / WiFi", "按设备支持情况选择，出发前装好并测试", "★必做"],
            ["网络与通讯", "导航", "提前下载目的地离线地图", "★必做"],
            ["网络与通讯", "翻译", "下载离线语言包；菜单用拍照翻译", "建议"],
        ]),
        ("③ 交通卡与票券", [
            ["交通卡与票券", "交通卡", "确认开通与充值方式（手机钱包或实体卡）", "★必做"],
            ["交通卡与票券", "周游券 / 通票", "按行程覆盖范围比价；确认含哪些线路与指定席", "建议"],
            ["交通卡与票券", "指定席划位", "旺季/周末建议提前划位", "建议"],
        ]),
        ("④ 入境与海关", [
            ["入境与海关", "线上申报", "提前填写入境/海关申报，生成二维码", "★必做"],
            ["入境与海关", "退税规则", "核对退税门槛、办理时点与所需凭证", "★重要"],
            ["入境与海关", "禁带物品", "核对药品/食品等管制规定", "⚠注意"],
        ]),
        ("⑤ 电源与设备", [
            ["电源与设备", "电压与插头", "按目的地规格准备转换插头", "★必做"],
            ["电源与设备", "移动电源", "随身携带不可托运，飞行中禁用", "★必做"],
        ]),
        ("⑥ 健康与其他", [
            ["药品与健康", "常用药", "自备常用药并核对成分管制", "★必做"],
            ["其他提醒", "时差", "记录目的地与居住地时差", "提示"],
            ["其他提醒", "预约复核", "所有需预约项目出行前一周再确认一次", "★必做"],
        ]),
    ]
    r = 3
    for title, items in groups:
        set_section(ws, title, 5, r)
        r += 1
        set_header(ws, ["类别", "事项", "具体说明 / 操作要点", "重要度", "完成 ✓"], r, height=24)
        r += 1
        for item in items:
            write_row(ws, r, item + ["☐"], height=30)
            r += 1


def _table_sheet(wb, name, title, subtitle, sections, widths):
    """通用“多段式表格”构建器：sections = [(小节标题, 表头, 数据行), ...]。"""
    ws = wb.create_sheet(name)
    max_col = max(len(s[1]) for s in sections)
    set_title(ws, title, max_col)
    r = 2
    if subtitle:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        c = ws.cell(2, 1, subtitle)
        c.font = NOTE_FONT
        c.alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[2].height = 34
        r = 4
    set_col_widths(ws, widths)
    for sec_title, headers, rows in sections:
        set_section(ws, sec_title, max_col, r)
        r += 1
        set_header(ws, headers + [""] * (max_col - len(headers)), r)
        r += 1
        for item in rows:
            write_row(ws, r, list(item) + [""] * (max_col - len(item)), height=32)
            r += 1
        r += 1
    return ws


def sheet_flights_hotels(wb, cfg):
    """7. 航班与酒店。"""
    sections = cfg.get("flights_hotels") or [
        ("一、行程总览", ["日期", "城市", "行程安排", "住宿", "交通", "状态"], [
            [PH_DATE, "出发地 → 目的地 A", f"抵达 {PH}", "住宿 A", "航班/车次", "【已订/计划】"],
            [PH_DATE, "目的地 A", "当日安排", "住宿 A", "市内交通", "计划"],
        ]),
        ("二、交通票务信息", ["日期", "航段/区间", "班次 / 机型", "出发（当地）", "到达（当地）", "时长", "票价", "备注"], [
            [PH_DATE, "出发地 → 目的地 A", "【班次】", "HH:MM", "HH:MM", "XhXm", PH_NUM, "行李额 / 订单信息"],
        ]),
        ("三、酒店住宿", ["日期", "城市 / 区域", "名称", "地址", "入住", "退房", "预订信息", "备注"], [
            [f"{PH_DATE}–{PH_DATE}", "目的地 A / 区域", "【酒店/民宿】", "【地址】", "HH:MM 后", "HH:MM 前", "【平台/订单】", "房型 / 含餐 / 取消政策"],
        ]),
    ]
    _table_sheet(wb, "航班酒店", "航班与酒店信息", "时刻均为当地时间；注意跨时区时差。敏感订单号请自行保管，勿外传。",
                 sections, {"A": 16, "B": 26, "C": 30, "D": 24, "E": 22, "F": 14, "G": 20, "H": 40})


def sheet_airport(wb, cfg):
    """8. 机场/车站往返交通规划。"""
    sections = cfg.get("airport") or [
        ("一、去程", ["日期", "路段", "推荐方式", "耗时", "预算", "建议出发", "关键提示", "备选方案"], [
            [PH_DATE, "市区 → 枢纽", "【方式】", "约 XX min", PH, "HH:MM", "提前 2–3h 到达；预留拥堵缓冲", "【备选】"],
            [PH_DATE, "枢纽 → 住宿", "【方式】", "约 XX min", PH, "HH:MM", "出站/取行李耗时；夜间加成", "【备选】"],
        ]),
        ("二、回程", ["日期", "路段", "推荐方式", "耗时", "预算", "建议出发", "关键提示", "备选方案"], [
            [PH_DATE, "住宿 → 枢纽", "【方式】", "约 XX min", PH, "HH:MM", "注意退房时间与航班冲突，按航班倒推", "【备选】"],
            [PH_DATE, "枢纽 → 市区", "【方式】", "约 XX min", PH, "HH:MM", "核对末班车/夜间运营", "【备选】"],
        ]),
        ("三、预算汇总（按人估算）", ["方案", "去程", "落地交通", "返程交通", "回程", "其他", "合计/人", "说明"], [
            ["经济方案", PH, PH, PH, PH, PH, PH, "按人计或按车分摊，注明口径"],
            ["舒适方案", PH, PH, PH, PH, PH, PH, "按人计或按车分摊，注明口径"],
        ]),
        ("四、关键提醒", ["提醒", "", "", "", "", "", "", ""], [
            ["国际航班一律按提前 2–3h 到枢纽倒推出发时间；跨城预留缓冲。", "", "", "", "", "", "", ""],
            ["深夜抵达核对末班车/24h 运营线路；夜间打车可能加价。", "", "", "", "", "", "", ""],
        ]),
    ]
    _table_sheet(wb, "机场往返交通规划", "机场 / 车站往返交通规划", "预算口径按人分摊；时刻为当地时间。",
                 sections, {"A": 15, "B": 26, "C": 32, "D": 16, "E": 26, "F": 16, "G": 52, "H": 34})


def sheet_local_transport(wb, cfg):
    """9. 市内/区域交通规划。"""
    sections = cfg.get("local_transport") or [
        ("一、位置关系（一眼看懂远近）", ["地点", "位置 / 地址", "距起点", "车程", "费用", "与起点关系", "交通要点", "备注"], [
            ["起点（住宿）", "【地址】", "—", "—", "—", "出发点", "叫车用当地语言地址", "【】"],
            ["景点 A", "【地址】", "约 X km", "约 XX 分", PH, "近/远", "推荐方式与班次", "【】"],
            ["景点 B", "【地址】", "约 X km", "约 XX 分", PH, "近/远", "推荐方式与班次", "【】"],
        ]),
        ("二、逐段交通方案", ["路段", "起点 → 终点", "推荐方式", "耗时", "费用", "备选方式", "操作要点", "提醒"], [
            ["①", "起点 → 景点 A", "【方式】", "约 XX 分", PH, "【备选】", "出发时间与避峰建议", "【】"],
            ["②", "景点 A → 景点 B", "【方式】", "约 XX 分", PH, "【备选】", "转场衔接", "【】"],
        ]),
        ("三、方案对比", ["方案", "构成", "总耗时", "人均费用", "优点", "缺点", "适合", "结论"], [
            ["A 经济", "公共交通", "较久", PH, "最便宜", "班次/耗时", "预算优先", "【】"],
            ["B 推荐", "打车+公共交通", "适中", PH, "省时可控", "需用叫车 App", "多人同行", "★首选"],
            ["C 包车", "包车门到门", "最省力", PH, "不等车", "费用高", "带长辈/多人", "【】"],
        ]),
    ]
    _table_sheet(wb, "市内交通规划", "市内 / 区域交通规划", "费用除标注外均为每车；时刻为当地时间。",
                 sections, {"A": 17, "B": 30, "C": 28, "D": 15, "E": 22, "F": 26, "G": 30, "H": 28})


def sheet_budget(wb, cfg):
    """10-12. 预算明细 + 分类汇总 + 价格依据与说明。"""
    inputs = cfg.get("budget_inputs") or [
        ["人数（人）", 1, "按人计项据此翻倍；住宿按间计"],
        ["汇率 本币→币种1", PH_NUM, "按实时汇率调整"],
        ["往返大交通 / 人", PH_NUM, "出票前比价"],
        ["住宿每晚 / 间", PH_NUM, "旺季/淡季差异大"],
        ["住宿晚数", PH_NUM, "按行程天数确定"],
        ["日常餐饮 / 人·天", PH_NUM, "普通三餐"],
        ["特色餐饮 / 人", PH_NUM, "可选，不需要可调低"],
        ["购物 / 手信预留 / 人", PH_NUM, "可改为 0"],
        ["市内交通追加 / 人", PH_NUM, "通票未覆盖部分"],
        ["通讯 + 杂费 / 人", PH_NUM, "流量卡、寄存等"],
    ]
    # 输入区位于第 3 行起；计算明细紧随其后
    ws = wb.create_sheet("预算明细")
    set_title(ws, "行程预算测算", 7)
    set_section(ws, "① 输入假设区（浅黄底可自行修改；下方计算与结果自动联动）", 7, 2)
    set_col_widths(ws, {"A": 20, "B": 16, "C": 13, "D": 10, "E": 15, "F": 10, "G": 46})
    r = 3
    for label, val, note in inputs:
        write_row(ws, r, [label, val, note], fill=INPUT_FILL, height=24)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
        r += 1
    # 记录关键输入单元格地址
    name_to_cell = {row[0]: f"$B${3 + i}" for i, row in enumerate(inputs)}

    def cell_for(key, default="$B$3"):
        return name_to_cell.get(key, default)

    r += 1
    set_section(ws, "② 计算明细区（单价 × 份数；带公式，请勿手填）", 7, r)
    r += 1
    header_row = r
    set_header(ws, ["类别", "项目", "单价", "份数", "小计", "置信度", "说明 / 依据"], header_row)
    r += 1
    calc_first = r
    detail = cfg.get("budget_items") or [
        ["大交通", "往返大交通", f"={cell_for('往返大交通 / 人', '$B$5')}", f"={cell_for('人数（人）', '$B$3')}", "中", "出票前比价"],
        ["住宿", "住宿", f"={cell_for('住宿每晚 / 间', '$B$6')}", f"={cell_for('住宿晚数', '$B$7')}", "中", "旺季提前订更省"],
        ["市内交通", "市内交通追加", f"={cell_for('市内交通追加 / 人', '$B$11')}", f"={cell_for('人数（人）', '$B$3')}", "中", "通票未覆盖部分"],
        ["门票/体验", f"景点/体验 {PH}", PH_NUM, f"={cell_for('人数（人）', '$B$3')}", "中", "核对票价与预约"],
        ["餐饮", "日常餐饮", f"={cell_for('日常餐饮 / 人·天', '$B$8')}", f"=6*{cell_for('人数（人）', '$B$3')}", "中", "天数 × 人数"],
        ["餐饮", "特色餐饮", f"={cell_for('特色餐饮 / 人', '$B$9')}", f"={cell_for('人数（人）', '$B$3')}", "中", "可选"],
        ["其他", "通讯 + 杂费", f"={cell_for('通讯 + 杂费 / 人', '$B$12')}", f"={cell_for('人数（人）', '$B$3')}", "中", "流量卡、寄存"],
        ["其他", "购物 / 手信预留", f"={cell_for('购物 / 手信预留 / 人', '$B$10')}", f"={cell_for('人数（人）', '$B$3')}", "低", "可调项"],
    ]
    for cat, item, unit, qty, conf, note in detail:
        write_row(ws, r, [cat, item, unit, qty, f"=C{r}*D{r}", conf, note], fill=CALC_FILL, height=26)
        r += 1
    calc_last = r - 1
    r += 1
    set_section(ws, "③ 结果汇总（自动计算）", 7, r)
    r += 1
    sums = [
        ["总计", f"=SUM(E{calc_first}:E{calc_last})", "所有明细小计之和"],
        ["人均", f"=B{r}/{cell_for('人数（人）', '$B$3')}", "总计 ÷ 人数"],
    ]
    for label, formula, note in sums:
        write_row(ws, r, [label, formula, note], height=26)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
        r += 1
    ws.freeze_panes = f"A{calc_first}"

    # 分类汇总
    ws2 = wb.create_sheet("分类汇总")
    set_title(ws2, "分类汇总 · 各项占比", 4)
    set_header(ws2, ["类别", "金额", "占比", "备注"], 2)
    set_col_widths(ws2, {"A": 16, "B": 16, "C": 12, "D": 44})
    cats = cfg.get("budget_categories") or ["大交通", "住宿", "市内交通", "门票/体验", "餐饮", "其他"]
    r2 = 3
    for cat in cats:
        write_row(ws2, r2, [cat,
                            f'=SUMIF(预算明细!$A${calc_first}:$A${calc_last},A{r2},预算明细!$E${calc_first}:$E${calc_last})',
                            f"=B{r2}/$B${3 + len(cats)}", "备注"], height=26)
        r2 += 1
    write_row(ws2, r2, ["合计", f"=SUM(B3:B{r2-1})", f"=SUM(C3:C{r2-1})", "与预算明细总计一致"], height=26)

    # 价格依据与说明
    ws3 = wb.create_sheet("价格依据与说明")
    set_title(ws3, "价格依据 · 置信度 · 使用说明", 3)
    set_col_widths(ws3, {"A": 22, "B": 40, "C": 40})
    set_section(ws3, "【置信度说明】", 3, 2)
    conf_rows = [
        ["高", "已通过公开资料核实具体价格，仍以出行当天官方公告为准。"],
        ["中高 / 中", "公开区间取中位或常规经验值，实际随预订时间与档次浮动。"],
        ["低", "波动大或需按当期确认，仅作预留，务必出行前核实。"],
    ]
    r3 = 3
    for a, b in conf_rows:
        write_row(ws3, r3, [a, b], height=32)
        ws3.merge_cells(start_row=r3, start_column=2, end_row=r3, end_column=3)
        r3 += 1
    r3 += 1
    set_section(ws3, "【已核实价格来源】", 3, r3)
    r3 += 1
    set_header(ws3, ["项目", "来源 / 依据", "备注"], r3, height=24)
    r3 += 1
    for src in (cfg.get("price_sources") or [[f"项目 {PH}", "来源 / 链接", "核实日期"]]):
        write_row(ws3, r3, src, height=30)
        r3 += 1
    r3 += 1
    set_section(ws3, "【怎么用这张表】", 3, r3)
    r3 += 1
    for a, b in [
        ["改人数 / 汇率 / 单价", "在「预算明细」上方浅黄底假设区直接改数字，所有公式与「分类汇总」自动重算。"],
        ["大交通与住宿", "两项通常是最大变量，出票/订房后把实际金额回填假设区，预算立刻变准。"],
        ["不含项目", "签证/保险、临时改签等未计入，请按需自行加项。"],
    ]:
        write_row(ws3, r3, [a, b], height=32)
        ws3.merge_cells(start_row=r3, start_column=2, end_row=r3, end_column=3)
        r3 += 1


def build_workbook(cfg=None):
    """构建完整工作簿（12 个工作表）。cfg 为可选配置字典。"""
    cfg = cfg or {}
    wb = Workbook()
    wb.remove(wb.active)

    detail_last = sheet_itinerary(wb, cfg)
    sheet_daily(wb, cfg, detail_last)
    sheet_transport(wb, cfg)
    sheet_packing(wb, cfg)
    sheet_weather(wb, cfg)
    sheet_prep(wb, cfg)
    sheet_flights_hotels(wb, cfg)
    sheet_airport(wb, cfg)
    sheet_local_transport(wb, cfg)
    sheet_budget(wb, cfg)

    wb.active = 0
    return wb


def main():
    ap = argparse.ArgumentParser(description="生成通用行程规划 Excel 模板")
    ap.add_argument("--output", "-o", default="行程规划.xlsx", help="输出 xlsx 路径")
    ap.add_argument("--config", "-c", help="可选 JSON 配置文件（运行时代入真实数据）")
    args = ap.parse_args()

    cfg = None
    if args.config:
        p = Path(args.config)
        if not p.exists():
            sys.exit(f"配置文件不存在：{p}")
        cfg = json.loads(p.read_text(encoding="utf-8"))
        if not isinstance(cfg, dict):
            sys.exit("配置文件顶层必须是 JSON 对象")

    wb = build_workbook(cfg)
    out = Path(args.output).expanduser()
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    print(f"已生成：{out.resolve()}")
    print(f"工作表（{len(wb.sheetnames)}）：" + "、".join(wb.sheetnames))


if __name__ == "__main__":
    main()
