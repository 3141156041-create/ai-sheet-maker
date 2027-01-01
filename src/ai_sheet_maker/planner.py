# Copyright (c) 2026 离雨 / Muse (GitHub: 3141156041-create)
# SPDX-License-Identifier: MIT · Watermark: MUSE-WM-b8eecdfe-e5e27a19
"""Turn one sentence into a spreadsheet spec.

Two engines, same output shape:
1. Local large model (Ollama on this computer) when available -- the
   model returns a JSON table spec which is validated and sanitised.
2. Built-in rule engine -- understands common Chinese/English requests
   (sales, inventory, attendance, salary, budget, grades, projects,
   customers, orders, monthly series, custom columns), fills realistic
   sample data and wires real formulas.  Works fully offline.

Honest boundary: without a local model the sample numbers are
illustrative placeholders the user replaces; formulas, styles and
charts are real either way.
"""
import csv
import datetime
import hashlib
import io
import json
import random
import re
import urllib.request

from .xlsx import col_letter

NAMES = ["张伟", "王芳", "李娜", "刘强", "陈静", "杨帆", "黄磊", "周敏",
         "吴昊", "徐婷", "孙鹏", "胡雪", "朱军", "高洁", "林峰", "何雨",
         "郭涛", "罗兰", "梁超", "宋佳"]
DEPTS = ["销售部", "市场部", "技术部", "运营部", "财务部", "人事部"]
PRODUCTS = ["无线耳机", "智能手表", "蓝牙音箱", "机械键盘", "显示器",
            "笔记本支架", "移动电源", "路由器", "摄像头", "平板电脑",
            "电竞鼠标", "降噪耳机"]
CATEGORIES = ["数码", "家居", "服饰", "食品", "运动", "美妆"]
EXPENSES = [("餐饮", "工作餐"), ("交通", "打车"), ("办公", "打印纸"),
            ("餐饮", "咖啡"), ("交通", "地铁卡"), ("办公", "墨盒"),
            ("通讯", "话费"), ("餐饮", "团建聚餐"), ("办公", "会议室"),
            ("交通", "加油")]
CUSTOMERS = ["恒达科技", "明州贸易", "蓝天集团", "启明教育", "丰源食品",
             "星野传媒", "安途物流", "瑞和医药", "嘉禾地产", "云帆网络"]
PROJECTS = ["官网改版", "新品上市", "客户培训", "系统升级", "品牌活动",
            "数据迁移", "渠道拓展", "产品手册", "年度审计", "门店装修"]

THEME_WORDS = [("green", "绿"), ("orange", "橙"), ("purple", "紫"),
               ("pink", "粉"), ("teal", "青"), ("mono", "黑白"),
               ("mono", "灰"), ("blue", "蓝")]


def _rng(prompt):
    seed = int(hashlib.sha256(prompt.encode()).hexdigest()[:8], 16)
    return random.Random(seed)


def _rows_wanted(prompt, default=10):
    m = re.search(r"(\d{1,3})\s*(行|条|人|名|个员工|个产品|条记录)",
                  prompt)
    if m:
        return max(1, min(200, int(m.group(1))))
    return default


def _theme(prompt, override=None):
    if override:
        return override
    for theme, word in THEME_WORDS:
        if word in prompt:
            return theme
    return "blue"


def _chart_type(prompt, override=None, default="bar"):
    if override:
        return None if override == "none" else override
    if re.search(r"不要图表|无图表|no chart", prompt, re.I):
        return None
    if "饼图" in prompt or "占比图" in prompt:
        return "pie"
    if "折线" in prompt or "趋势" in prompt:
        return "line"
    if "柱状" in prompt or "条形" in prompt:
        return "bar"
    return default


def _col(name, type_="text", width=16):
    return {"name": name, "type": type_, "width": width}


def _f(formula, cached):
    return {"f": formula, "v": cached}


def _title_from(prompt, fallback):
    m = re.search(r"[《\"“]([^》\"”]{2,30})[》\"”]", prompt)
    if m:
        return m.group(1)
    return fallback


def _finish(spec, prompt, chart_kind, note=None):
    sheet = spec["sheets"][0]
    if chart_kind and sheet.get("_chart_values") is not None:
        sheet["chart"] = {
            "type": chart_kind,
            "title": sheet.get("title", "") + " 图表",
            "category": sheet.pop("_chart_category", 0),
            "values": sheet.pop("_chart_values"),
        }
    else:
        sheet.pop("_chart_values", None)
        sheet.pop("_chart_category", None)
    for s in spec["sheets"]:
        s.setdefault("note", note or
                     "由 AI 表格工坊生成 · 示例数据可直接替换，"
                     "公式会自动重算")
    spec.setdefault("theme", _theme(prompt))
    return spec


# ---------------------------------------------------------------- templates
def _sales(prompt, rng, n):
    rows, totals = [], [0, 0, 0]
    first, last = 4, 3 + n
    for i in range(n):
        qty = rng.randint(20, 480)
        price = rng.choice([99, 149, 199, 299, 399, 599, 899, 1299])
        cost = round(price * rng.uniform(0.45, 0.72), 2)
        amount, profit = qty * price, qty * (price - cost)
        totals[0] += qty
        totals[1] += amount
        totals[2] += profit
        r = first + i
        rows.append([PRODUCTS[i % len(PRODUCTS)],
                     CATEGORIES[i % len(CATEGORIES)], qty, price,
                     _f("=C%d*D%d" % (r, r), amount), cost,
                     _f("=E%d-C%d*F%d" % (r, r, r), round(profit, 2)),
                     _f("=IF(E%d=0,0,G%d/E%d)" % (r, r, r),
                        round(profit / amount, 4) if amount else 0)])
    sheet = {
        "name": "销售报表",
        "title": _title_from(prompt, "销售报表"),
        "subtitle": "销量 · 销售额 · 利润自动计算",
        "columns": [_col("产品", width=18), _col("品类", "center", 12),
                    _col("销量", "int", 12), _col("单价", "money", 13),
                    _col("销售额", "money", 15), _col("单位成本", "money", 13),
                    _col("利润", "money", 15), _col("利润率", "percent", 12)],
        "rows": rows, "color_scale": True,
        "summary": ["合计", "", _f("=SUM(C%d:C%d)" % (first, last),
                                  totals[0]), "",
                    _f("=SUM(E%d:E%d)" % (first, last), totals[1]), "",
                    _f("=SUM(G%d:G%d)" % (first, last),
                       round(totals[2], 2)),
                    _f("=IF(E%d=0,0,G%d/E%d)"
                       % (last + 1, last + 1, last + 1),
                       round(totals[2] / totals[1], 4)
                       if totals[1] else 0)],
        "_chart_values": [4],
    }
    return {"title": sheet["title"], "sheets": [sheet]}


def _monthly(prompt, rng, n):
    months = 12
    cols = [_col("产品", width=18)] + \
        [_col("%d月" % m, "money0", 12) for m in range(1, months + 1)] + \
        [_col("全年合计", "money0", 15), _col("月平均", "money0", 13),
         _col("占比", "percent", 11)]
    first, last = 4, 3 + n
    raw = []
    for i in range(n):
        base = rng.randint(8000, 60000)
        raw.append([round(base * rng.uniform(0.7, 1.5)) for _ in
                    range(months)])
    grand = sum(sum(r) for r in raw)
    rows = []
    for i, vals in enumerate(raw):
        r = first + i
        total = sum(vals)
        rows.append([PRODUCTS[i % len(PRODUCTS)]] + vals + [
            _f("=SUM(B%d:M%d)" % (r, r), total),
            _f("=ROUND(AVERAGE(B%d:M%d),0)" % (r, r),
               round(total / months)),
            _f("=IF(N$%d=0,0,N%d/N$%d)" % (last + 1, r, last + 1),
               round(total / grand, 4) if grand else 0)])
    summary = ["合计"] + [
        _f("=SUM(%s%d:%s%d)" % (col_letter(c), first, col_letter(c), last),
           sum(raw[i][c - 2] for i in range(n)))
        for c in range(2, 14)] + [
        _f("=SUM(N%d:N%d)" % (first, last), grand), "", ""]
    sheet = {"name": "月度销售", "title": _title_from(prompt, "月度销售趋势"),
             "subtitle": "1-12 月销售额 · 合计与占比自动计算",
             "columns": cols, "rows": rows, "summary": summary,
             "color_scale": True, "_chart_values": [13]}
    return {"title": sheet["title"], "sheets": [sheet]}


def _inventory(prompt, rng, n):
    rows, total_value = [], 0
    first, last = 4, 3 + n
    for i in range(n):
        stock = rng.randint(0, 500)
        safe = rng.choice([30, 50, 80, 100])
        price = rng.choice([19.9, 39, 59, 99, 159, 259])
        value = round(stock * price, 2)
        total_value += value
        r = first + i
        rows.append([PRODUCTS[i % len(PRODUCTS)],
                     "SKU-%04d" % (1001 + i), stock, safe, price,
                     _f("=C%d*E%d" % (r, r), value),
                     _f('=IF(C%d=0,"缺货",IF(C%d<D%d,"库存不足","正常"))'
                        % (r, r, r),
                        "缺货" if stock == 0 else
                        "库存不足" if stock < safe else "正常")])
    sheet = {"name": "库存表", "title": _title_from(prompt, "库存管理表"),
             "subtitle": "库存金额与状态自动判断",
             "columns": [_col("商品", width=18), _col("SKU", "center", 13),
                         _col("库存数量", "int", 13),
                         _col("安全库存", "int", 13),
                         _col("单价", "money", 13),
                         _col("库存金额", "money", 15),
                         _col("状态", "center", 13)],
             "rows": rows, "color_scale": True,
             "summary": ["合计", "", _f("=SUM(C%d:C%d)" % (first, last),
                                       sum(r[2] for r in rows)), "", "",
                         _f("=SUM(F%d:F%d)" % (first, last),
                            round(total_value, 2)), ""],
             "_chart_values": [2]}
    return {"title": sheet["title"], "sheets": [sheet]}


def _attendance(prompt, rng, n):
    rows = []
    first = 4
    for i in range(n):
        should = 22
        late = rng.randint(0, 3)
        leave = rng.randint(0, 2)
        actual = should - leave
        r = first + i
        rows.append([NAMES[i % len(NAMES)], DEPTS[i % len(DEPTS)],
                     should, actual, late, leave,
                     _f("=IF(C%d=0,0,D%d/C%d)" % (r, r, r),
                        round(actual / should, 4))])
    last = first + n - 1
    sheet = {"name": "考勤表", "title": _title_from(prompt, "员工考勤表"),
             "subtitle": "出勤率自动计算",
             "columns": [_col("姓名", width=14), _col("部门", "center", 14),
                         _col("应出勤(天)", "int", 14),
                         _col("实际出勤(天)", "int", 15),
                         _col("迟到(次)", "int", 12),
                         _col("请假(天)", "int", 12),
                         _col("出勤率", "percent", 12)],
             "rows": rows,
             "summary": ["平均", "", "", "", "", "",
                         _f("=AVERAGE(G%d:G%d)" % (first, last),
                            round(sum(r[6]["v"] for r in rows) / n, 4))],
             "_chart_values": [6]}
    return {"title": sheet["title"], "sheets": [sheet]}


def _salary(prompt, rng, n):
    rows, total = [], 0
    first, last = 4, 3 + n
    for i in range(n):
        base = rng.choice([6000, 8000, 10000, 12000, 15000, 18000])
        perf = rng.randint(0, 5000)
        bonus = rng.choice([0, 500, 800, 1200])
        deduct = rng.choice([0, 0, 200, 500])
        net = base + perf + bonus - deduct
        total += net
        r = first + i
        rows.append([NAMES[i % len(NAMES)], DEPTS[i % len(DEPTS)],
                     base, perf, bonus, deduct,
                     _f("=C%d+D%d+E%d-F%d" % (r, r, r, r), net)])
    sheet = {"name": "工资表", "title": _title_from(prompt, "员工工资表"),
             "subtitle": "实发工资 = 基本工资 + 绩效 + 补贴 - 扣款",
             "columns": [_col("姓名", width=14), _col("部门", "center", 14),
                         _col("基本工资", "money0", 14),
                         _col("绩效奖金", "money0", 14),
                         _col("补贴", "money0", 12),
                         _col("扣款", "money0", 12),
                         _col("实发工资", "money0", 15)],
             "rows": rows, "color_scale": True,
             "summary": ["合计", "", "", "", "", "",
                         _f("=SUM(G%d:G%d)" % (first, last), total)],
             "_chart_values": [6]}
    return {"title": sheet["title"], "sheets": [sheet]}


def _budget(prompt, rng, n):
    today = datetime.date.today()
    rows = []
    for i in range(n):
        cat, item = EXPENSES[i % len(EXPENSES)]
        amount = round(rng.uniform(15, 900), 2)
        day = today - datetime.timedelta(days=rng.randint(0, 29))
        rows.append([day, cat, item, amount,
                     rng.choice(["微信", "支付宝", "银行卡", "现金"]), ""])
    rows.sort(key=lambda r: r[0])
    first, last = 4, 3 + n
    total = round(sum(r[3] for r in rows), 2)
    sheet = {"name": "记账明细",
             "title": _title_from(prompt, "日常记账表"),
             "subtitle": "分类汇总见「分类汇总」页",
             "columns": [_col("日期", "date", 14),
                         _col("分类", "center", 12), _col("项目", width=18),
                         _col("金额", "money", 14),
                         _col("支付方式", "center", 13),
                         _col("备注", width=20)],
             "rows": rows,
             "validations": {"分类": ["餐饮", "交通", "办公", "通讯",
                                    "购物", "娱乐", "其他"],
                             "支付方式": ["微信", "支付宝", "银行卡",
                                         "现金"]},
             "summary": ["合计", "", "",
                         _f("=SUM(D%d:D%d)" % (first, last), total),
                         "", ""]}
    cats = sorted({r[1] for r in rows})
    sum_rows = []
    for i, cat in enumerate(cats):
        amount = round(sum(r[3] for r in rows if r[1] == cat), 2)
        r = 4 + i
        sum_rows.append([cat,
                         _f("=SUMIF(记账明细!B%d:B%d,A%d,记账明细!D%d:D%d)"
                            % (first, last, r, first, last), amount),
                         _f("=IF(B$%d=0,0,B%d/B$%d)"
                            % (4 + len(cats), r, 4 + len(cats)),
                            round(amount / total, 4) if total else 0)])
    summary_sheet = {
        "name": "分类汇总", "title": "分类汇总",
        "subtitle": "SUMIF 自动汇总记账明细",
        "columns": [_col("分类", width=16), _col("金额", "money", 16),
                    _col("占比", "percent", 12)],
        "rows": sum_rows,
        "summary": ["合计",
                    _f("=SUM(B4:B%d)" % (3 + len(cats)), total), ""],
        "chart": None}
    spec = {"title": sheet["title"], "sheets": [sheet, summary_sheet]}
    sheet["_chart_values"] = None
    summary_sheet["_chart_values"] = [1]
    return spec


def _grades(prompt, rng, n):
    rows = []
    first, last = 4, 3 + n
    scores = []
    for i in range(n):
        s = [rng.randint(55, 100) for _ in range(3)]
        scores.append(sum(s))
    for i in range(n):
        s_total = scores[i]
        rank = 1 + sum(1 for x in scores if x > s_total)
        r = first + i
        a, b, c = [rng.randint(55, 100) for _ in range(3)]
        # keep displayed subjects consistent with the total
        rows.append([NAMES[i % len(NAMES)], a, b, c,
                     _f("=SUM(B%d:D%d)" % (r, r), a + b + c),
                     _f("=ROUND(AVERAGE(B%d:D%d),1)" % (r, r),
                        round((a + b + c) / 3, 1)),
                     _f("=RANK(E%d,E$%d:E$%d)" % (r, first, last), rank)])
    sheet = {"name": "成绩表", "title": _title_from(prompt, "学生成绩表"),
             "subtitle": "总分 · 平均分 · 排名自动计算",
             "columns": [_col("姓名", width=14), _col("语文", "int", 11),
                         _col("数学", "int", 11), _col("英语", "int", 11),
                         _col("总分", "int", 12), _col("平均分", "number", 12),
                         _col("排名", "int", 11)],
             "rows": rows, "color_scale": True,
             "summary": ["平均",
                         _f("=ROUND(AVERAGE(B%d:B%d),1)" % (first, last),
                            round(sum(r[1] for r in rows) / n, 1)),
                         _f("=ROUND(AVERAGE(C%d:C%d),1)" % (first, last),
                            round(sum(r[2] for r in rows) / n, 1)),
                         _f("=ROUND(AVERAGE(D%d:D%d),1)" % (first, last),
                            round(sum(r[3] for r in rows) / n, 1)),
                         "", "", ""],
             "_chart_values": [4]}
    return {"title": sheet["title"], "sheets": [sheet]}


def _project(prompt, rng, n):
    today = datetime.date.today()
    rows = []
    for i in range(n):
        start = today - datetime.timedelta(days=rng.randint(0, 40))
        end = start + datetime.timedelta(days=rng.randint(10, 60))
        progress = round(rng.uniform(0, 1), 2)
        status = ("已完成" if progress >= 1 else
                  "进行中" if progress > 0 else "未开始")
        rows.append([PROJECTS[i % len(PROJECTS)],
                     NAMES[i % len(NAMES)], start, end, progress,
                     status, rng.choice(["高", "中", "低"])])
    sheet = {"name": "项目进度",
             "title": _title_from(prompt, "项目进度表"),
             "subtitle": "状态与优先级可下拉选择",
             "columns": [_col("项目", width=20), _col("负责人", width=13),
                         _col("开始日期", "date", 14),
                         _col("截止日期", "date", 14),
                         _col("进度", "percent", 11),
                         _col("状态", "center", 12),
                         _col("优先级", "center", 11)],
             "rows": rows, "color_scale": True,
             "validations": {"状态": ["未开始", "进行中", "已完成",
                                    "已延期"],
                             "优先级": ["高", "中", "低"]},
             "_chart_values": [4]}
    return {"title": sheet["title"], "sheets": [sheet]}


def _customers(prompt, rng, n):
    today = datetime.date.today()
    rows, total = [], 0
    first, last = 4, 3 + n
    for i in range(n):
        amount = rng.choice([5000, 12000, 30000, 58000, 120000])
        total += amount
        rows.append([CUSTOMERS[i % len(CUSTOMERS)], NAMES[i % len(NAMES)],
                     "138%08d" % rng.randint(0, 99999999),
                     rng.choice(["初步接触", "需求确认", "报价中",
                                 "谈判中", "已成交"]),
                     amount,
                     today + datetime.timedelta(days=rng.randint(1, 30))])
    sheet = {"name": "客户跟进",
             "title": _title_from(prompt, "客户跟进表"),
             "subtitle": "阶段可下拉选择 · 预计金额自动合计",
             "columns": [_col("客户", width=18), _col("联系人", width=13),
                         _col("电话", "center", 16),
                         _col("阶段", "center", 13),
                         _col("预计金额", "money0", 15),
                         _col("下次跟进", "date", 14)],
             "rows": rows,
             "validations": {"阶段": ["初步接触", "需求确认", "报价中",
                                    "谈判中", "已成交", "已流失"]},
             "summary": ["合计", "", "", "",
                         _f("=SUM(E%d:E%d)" % (first, last), total), ""],
             "_chart_values": [4]}
    return {"title": sheet["title"], "sheets": [sheet]}


def _orders(prompt, rng, n):
    rows, total = [], 0
    first, last = 4, 3 + n
    for i in range(n):
        qty = rng.randint(1, 50)
        price = rng.choice([49, 99, 199, 399, 799])
        total += qty * price
        r = first + i
        rows.append(["DD%06d" % (260101 + i),
                     CUSTOMERS[i % len(CUSTOMERS)],
                     PRODUCTS[i % len(PRODUCTS)], qty, price,
                     _f("=D%d*E%d" % (r, r), qty * price),
                     rng.choice(["待发货", "已发货", "已完成"])])
    sheet = {"name": "订单表", "title": _title_from(prompt, "订单管理表"),
             "subtitle": "金额自动计算 · 状态可下拉选择",
             "columns": [_col("订单号", "center", 15),
                         _col("客户", width=18), _col("商品", width=18),
                         _col("数量", "int", 11), _col("单价", "money", 13),
                         _col("金额", "money", 15),
                         _col("状态", "center", 12)],
             "rows": rows,
             "validations": {"状态": ["待发货", "已发货", "已完成",
                                    "已取消"]},
             "summary": ["合计", "", "", "", "",
                         _f("=SUM(F%d:F%d)" % (first, last), total), ""],
             "_chart_values": [5]}
    return {"title": sheet["title"], "sheets": [sheet]}


def _custom_columns(prompt):
    m = re.search(r"(?:包含|字段|列|表头)\s*[:：]?\s*([^。；;\n]{2,80})",
                  prompt)
    if not m:
        return None
    parts = re.split(r"[、,，/|\s]+", m.group(1).strip())
    parts = [p.strip("的和与") for p in parts if 1 <= len(p.strip()) <= 12]
    parts = [p for p in parts if p and not re.search(
        r"图表|公式|合计|样式|生成|表格|excel", p, re.I)]
    return parts[:14] if len(parts) >= 2 else None


def _guess_type(name):
    if re.search(r"金额|价格|工资|费用|收入|支出|成本|利润|单价|预算", name):
        return "money"
    if re.search(r"率|占比|比例|进度", name):
        return "percent"
    if re.search(r"日期|时间", name):
        return "date"
    if re.search(r"数量|人数|次数|天数|库存|销量|分数|年龄", name):
        return "int"
    if re.search(r"电话|手机", name):
        return "center"
    return "text"


def _custom(prompt, rng, n, columns):
    cols = [_col(c, _guess_type(c), 16) for c in columns]
    rows = []
    today = datetime.date.today()
    for i in range(n):
        row = []
        for c in cols:
            t = c["type"]
            if t == "money":
                row.append(round(rng.uniform(100, 10000), 2))
            elif t == "percent":
                row.append(round(rng.uniform(0, 1), 2))
            elif t == "date":
                row.append(today + datetime.timedelta(
                    days=rng.randint(-15, 30)))
            elif t == "int":
                row.append(rng.randint(1, 200))
            elif "电话" in c["name"] or "手机" in c["name"]:
                row.append("138%08d" % rng.randint(0, 99999999))
            elif "名" in c["name"]:
                row.append(NAMES[i % len(NAMES)])
            else:
                row.append("%s%d" % (c["name"], i + 1))
        rows.append(row)
    numeric = [i for i, c in enumerate(cols)
               if c["type"] in ("money", "int", "percent")]
    summary = None
    if numeric:
        first, last = 4, 3 + n
        summary = ["合计"] + [""] * (len(cols) - 1)
        for i in numeric:
            letter = col_letter(i + 1)
            summary[i] = _f("=SUM(%s%d:%s%d)" % (letter, first, letter,
                                                 last),
                            round(sum(r[i] for r in rows), 2))
    sheet = {"name": "数据表", "title": _title_from(prompt, "自定义表格"),
             "subtitle": "按你的字段生成 · 合计自动计算",
             "columns": cols, "rows": rows, "summary": summary,
             "color_scale": True,
             "_chart_values": numeric[:1] or None}
    return {"title": sheet["title"], "sheets": [sheet]}


def _generic(prompt, rng, n):
    rows, total = [], 0
    first, last = 4, 3 + n
    for i in range(n):
        value = rng.randint(100, 5000)
        total += value
        rows.append(["项目%d" % (i + 1), value, None])
    for i, row in enumerate(rows):
        r = first + i
        row[2] = _f("=IF(B$%d=0,0,B%d/B$%d)" % (last + 1, r, last + 1),
                    round(row[1] / total, 4) if total else 0)
    sheet = {"name": "数据表", "title": _title_from(prompt, "数据统计表"),
             "subtitle": "占比自动计算",
             "columns": [_col("项目", width=20), _col("数值", "int", 16),
                         _col("占比", "percent", 12)],
             "rows": rows,
             "summary": ["合计",
                         _f("=SUM(B%d:B%d)" % (first, last), total), ""],
             "_chart_values": [1]}
    return {"title": sheet["title"], "sheets": [sheet]}



# ------------------------------------------------------- more templates
def _mk(name, title, subtitle, cols, rows, summary=None,
        chart_values=None, validations=None):
    sheet = {"name": name, "title": title, "subtitle": subtitle,
             "columns": cols, "rows": rows, "color_scale": True}
    if summary:
        sheet["summary"] = summary
    if validations:
        sheet["validations"] = validations
    sheet["_chart_values"] = chart_values
    return {"title": title, "sheets": [sheet]}


def _sum_row(n, label, formulas):
    row = [label] + [""] * (n - 1)
    for idx, cell in formulas.items():
        row[idx] = cell
    return row


def _quotation(prompt, rng, n):
    items = ["网站开发", "品牌设计", "宣传视频", "系统维护", "培训服务",
             "数据迁移", "售后支持", "硬件设备", "软件授权", "咨询服务"]
    rows, total = [], 0
    first, last = 4, 3 + n
    for i in range(n):
        qty = rng.randint(1, 20)
        price = rng.choice([500, 800, 1200, 2500, 5000, 9800])
        total += qty * price
        r = first + i
        rows.append([items[i % len(items)],
                     rng.choice(["标准版", "专业版", "定制版", "按年"]),
                     qty, price, _f("=C%d*D%d" % (r, r), qty * price), ""])
    return _mk("报价单", _title_from(prompt, "服务报价单"),
               "数量 × 单价自动算金额 · 合计见最后一行",
               [_col("项目", width=20), _col("规格", "center", 13),
                _col("数量", "int", 11), _col("单价", "money", 14),
                _col("金额", "money", 16), _col("备注", width=20)],
               rows,
               _sum_row(6, "合计", {4: _f("=SUM(E%d:E%d)" % (first, last),
                                          total)}),
               [4])


def _purchase(prompt, rng, n):
    today = datetime.date.today()
    rows, total = [], 0
    first, last = 4, 3 + n
    for i in range(n):
        qty = rng.randint(2, 100)
        price = rng.choice([9.9, 25, 59, 129, 299, 899])
        total += qty * price
        r = first + i
        rows.append([PRODUCTS[i % len(PRODUCTS)],
                     CUSTOMERS[i % len(CUSTOMERS)], qty, price,
                     _f("=C%d*D%d" % (r, r), round(qty * price, 2)),
                     today + datetime.timedelta(days=rng.randint(1, 20)),
                     rng.choice(["待审批", "已下单", "已到货"])])
    return _mk("采购申请", _title_from(prompt, "采购申请表"),
               "金额自动计算 · 状态可下拉选择",
               [_col("物品", width=18), _col("供应商", width=16),
                _col("数量", "int", 11), _col("单价", "money", 13),
                _col("金额", "money", 15), _col("需求日期", "date", 14),
                _col("状态", "center", 12)],
               rows,
               _sum_row(7, "合计", {4: _f("=SUM(E%d:E%d)" % (first, last),
                                          round(total, 2))}),
               [4], {"状态": ["待审批", "已下单", "已到货", "已取消"]})


def _roster(prompt, rng, n):
    today = datetime.date.today()
    rows = []
    for i in range(n):
        rows.append([NAMES[i % len(NAMES)], DEPTS[i % len(DEPTS)],
                     rng.choice(["经理", "专员", "工程师", "设计师",
                                 "顾问", "助理"]),
                     "138%08d" % rng.randint(0, 99999999),
                     today - datetime.timedelta(days=rng.randint(30, 1500)),
                     rng.choice(["在职", "在职", "在职", "试用期"])])
    return _mk("员工花名册", _title_from(prompt, "员工花名册"),
               "部门与状态可下拉筛选",
               [_col("姓名", width=14), _col("部门", "center", 14),
                _col("职位", "center", 14), _col("电话", "center", 16),
                _col("入职日期", "date", 14), _col("状态", "center", 12)],
               rows, None, None,
               {"部门": DEPTS, "状态": ["在职", "试用期", "离职"]})


def _shift(prompt, rng, n):
    days = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
    rows = []
    for i in range(n):
        r = 4 + i
        week = [rng.choice(["早班", "晚班", "休息", "早班", "晚班"])
                for _ in days]
        rows.append([NAMES[i % len(NAMES)]] + week + [
            _f('=COUNTIF(B%d:H%d,"休息")' % (r, r), week.count("休息"))])
    cols = [_col("姓名", width=14)] +         [_col(d, "center", 11) for d in days] +         [_col("休息天数", "int", 12)]
    return _mk("排班表", _title_from(prompt, "员工排班表"),
               "班次可下拉选择 · 休息天数自动统计",
               cols, rows, None, [8],
               {d: ["早班", "晚班", "夜班", "休息"] for d in days})


def _timetable(prompt, rng, n):
    subjects = ["语文", "数学", "英语", "物理", "化学", "历史", "地理",
                "体育", "音乐", "美术"]
    times = ["08:00", "08:55", "10:00", "10:55", "14:00", "14:55",
             "16:00", "16:55"]
    rows = []
    for i in range(min(n, 8)):
        rows.append(["第%d节" % (i + 1), times[i]] +
                    [subjects[(i * 2 + d) % len(subjects)]
                     for d in range(5)])
    cols = [_col("节次", "center", 12), _col("时间", "center", 12)] +         [_col(d, "center", 14)
         for d in ["周一", "周二", "周三", "周四", "周五"]]
    return _mk("课程表", _title_from(prompt, "课程表"),
               "直接点单元格就能改课程",
               cols, rows, None, None,
               {d: subjects for d in ["周一", "周二", "周三", "周四",
                                       "周五"]})


def _asset(prompt, rng, n):
    today = datetime.date.today()
    rows, total_net = [], 0
    first, last = 4, 3 + n
    for i in range(n):
        value = rng.choice([2999, 5999, 8999, 12999, 25999])
        depr = round(value * rng.uniform(0.1, 0.7), 2)
        total_net += value - depr
        r = first + i
        rows.append(["ZC-%04d" % (2001 + i), PRODUCTS[i % len(PRODUCTS)],
                     rng.choice(["电子设备", "办公家具", "车辆", "仪器"]),
                     today - datetime.timedelta(days=rng.randint(60, 1200)),
                     value, depr,
                     _f("=E%d-F%d" % (r, r), round(value - depr, 2)),
                     NAMES[i % len(NAMES)],
                     rng.choice(["在用", "在用", "闲置", "维修中"])])
    return _mk("固定资产", _title_from(prompt, "固定资产台账"),
               "净值 = 原值 - 累计折旧，自动计算",
               [_col("资产编号", "center", 14), _col("资产名称", width=18),
                _col("类别", "center", 13), _col("购入日期", "date", 14),
                _col("原值", "money0", 14), _col("累计折旧", "money0", 14),
                _col("净值", "money0", 14), _col("保管人", width=12),
                _col("状态", "center", 11)],
               rows,
               _sum_row(9, "合计", {6: _f("=SUM(G%d:G%d)" % (first, last),
                                          round(total_net, 2))}),
               [6], {"状态": ["在用", "闲置", "维修中", "已报废"]})


def _travel(prompt, rng, n):
    items = [("机票", "交通"), ("酒店", "住宿"), ("餐饮", "吃喝"),
             ("门票", "游玩"), ("租车", "交通"), ("购物", "购物"),
             ("保险", "其他"), ("当地交通", "交通")]
    rows, tb, ta = [], 0, 0
    first, last = 4, 3 + n
    for i in range(n):
        item, cat = items[i % len(items)]
        budget = rng.choice([300, 800, 1500, 3000, 5000])
        actual = round(budget * rng.uniform(0.6, 1.15))
        tb += budget
        ta += actual
        r = first + i
        rows.append([item, cat, budget, actual,
                     _f("=C%d-D%d" % (r, r), budget - actual),
                     rng.choice(["已订", "待订", "已付"])])
    return _mk("旅行预算", _title_from(prompt, "旅行预算表"),
               "差额 = 预算 - 实际，正数表示还没花超",
               [_col("项目", width=18), _col("类别", "center", 12),
                _col("预算", "money0", 14), _col("实际花费", "money0", 14),
                _col("差额", "money0", 14), _col("状态", "center", 12)],
               rows,
               _sum_row(6, "合计", {
                   2: _f("=SUM(C%d:C%d)" % (first, last), tb),
                   3: _f("=SUM(D%d:D%d)" % (first, last), ta),
                   4: _f("=C%d-D%d" % (last + 1, last + 1), tb - ta)}),
               [2], {"状态": ["待订", "已订", "已付"]})


def _fitness(prompt, rng, n):
    today = datetime.date.today()
    acts = ["跑步", "游泳", "力量训练", "瑜伽", "骑行", "跳绳"]
    rows, kcal = [], 0
    first, last = 4, 3 + n
    for i in range(n):
        mins = rng.choice([20, 30, 45, 60, 90])
        burn = mins * rng.randint(6, 11)
        kcal += burn
        rows.append([today - datetime.timedelta(days=n - i),
                     acts[i % len(acts)], mins, burn,
                     round(rng.uniform(58, 72), 1), ""])
    return _mk("健身打卡", _title_from(prompt, "健身打卡表"),
               "总消耗与平均时长自动统计",
               [_col("日期", "date", 14), _col("项目", "center", 14),
                _col("时长(分钟)", "int", 13), _col("消耗(千卡)", "int", 13),
                _col("体重(kg)", "number", 12), _col("备注", width=18)],
               rows,
               _sum_row(6, "合计/平均", {
                   2: _f("=ROUND(AVERAGE(C%d:C%d),0)" % (first, last),
                         round(sum(r[2] for r in rows) / n)),
                   3: _f("=SUM(D%d:D%d)" % (first, last), kcal)}),
               [3], {"项目": acts})


def _okr(prompt, rng, n):
    goals = ["提升销售额", "扩大用户规模", "提高留存", "降低成本",
             "上线新产品", "提升满意度"]
    rows = []
    for i in range(n):
        target = rng.choice([100, 500, 1000, 10000])
        current = round(target * rng.uniform(0.2, 1.05))
        r = 4 + i
        rows.append([goals[i % len(goals)], "关键结果%d" % (i + 1),
                     NAMES[i % len(NAMES)], target, current,
                     _f("=IF(D%d=0,0,E%d/D%d)" % (r, r, r),
                        round(current / target, 4)),
                     rng.choice(["进行中", "已完成", "有风险"])])
    return _mk("目标管理", _title_from(prompt, "目标与关键结果"),
               "完成率 = 当前值 ÷ 目标值，自动计算",
               [_col("目标", width=20), _col("关键结果", width=18),
                _col("负责人", width=12), _col("目标值", "int", 13),
                _col("当前值", "int", 13), _col("完成率", "percent", 12),
                _col("状态", "center", 12)],
               rows, None, [5],
               {"状态": ["未开始", "进行中", "已完成", "有风险"]})


def _income(prompt, rng, n):
    rev, rev0 = rng.randint(800000, 2000000), rng.randint(700000, 1800000)
    cost, cost0 = round(rev * 0.55), round(rev0 * 0.57)
    exp, exp0 = round(rev * 0.22), round(rev0 * 0.24)
    data = [("营业收入", rev, rev0), ("营业成本", cost, cost0),
            ("毛利", None, None), ("运营费用", exp, exp0),
            ("净利润", None, None)]
    rows = []
    for i, (name, cur, prev) in enumerate(data):
        r = 4 + i
        if name == "毛利":
            cur, prev = rev - cost, rev0 - cost0
            cur_c = _f("=B4-B5", cur)
            prev_c = _f("=C4-C5", prev)
        elif name == "净利润":
            cur, prev = rev - cost - exp, rev0 - cost0 - exp0
            cur_c = _f("=B6-B7", cur)
            prev_c = _f("=C6-C7", prev)
        else:
            cur_c, prev_c = cur, prev
        rows.append([name, cur_c, prev_c,
                     _f("=B%d-C%d" % (r, r), cur - prev),
                     _f("=IF(C%d=0,0,(B%d-C%d)/C%d)" % (r, r, r, r),
                        round((cur - prev) / prev, 4) if prev else 0)])
    return _mk("利润表", _title_from(prompt, "利润表"),
               "毛利与净利润由公式自动算出 · 改收入成本即可",
               [_col("项目", width=20), _col("本月", "money0", 16),
                _col("上月", "money0", 16), _col("增减额", "money0", 16),
                _col("增减率", "percent", 12)],
               rows, None, [1])


def _utilities(prompt, rng, n):
    rows, total = [], 0
    first, last = 4, 3 + 12
    for m in range(1, 13):
        vals = [rng.randint(80, 420), rng.randint(30, 120),
                rng.randint(20, 90), rng.choice([99, 129, 199])]
        total += sum(vals)
        r = 3 + m
        rows.append(["%d月" % m] + vals + [
            _f("=SUM(B%d:E%d)" % (r, r), sum(vals))])
    return _mk("水电费", _title_from(prompt, "水电费记录表"),
               "每月合计自动计算 · 全年总计见最后一行",
               [_col("月份", "center", 12), _col("电费", "money0", 13),
                _col("水费", "money0", 13), _col("燃气费", "money0", 13),
                _col("网费", "money0", 13), _col("合计", "money0", 15)],
               rows,
               _sum_row(6, "全年合计",
                        {5: _f("=SUM(F%d:F%d)" % (first, last), total)}),
               [5])


def _shopping(prompt, rng, n):
    items = ["牛奶", "鸡蛋", "大米", "洗衣液", "纸巾", "水果", "蔬菜",
             "肉类", "面包", "咖啡豆"]
    rows, total = [], 0
    first, last = 4, 3 + n
    for i in range(n):
        qty = rng.randint(1, 6)
        price = rng.choice([5.9, 12, 25, 39, 68, 120])
        total += qty * price
        r = first + i
        rows.append([items[i % len(items)],
                     rng.choice(["食品", "日用", "生鲜", "其他"]),
                     qty, price,
                     _f("=C%d*D%d" % (r, r), round(qty * price, 2)),
                     rng.choice(["否", "否", "是"])])
    return _mk("购物清单", _title_from(prompt, "购物清单"),
               "预估金额自动计算 · 买完把「已买」改成是",
               [_col("物品", width=18), _col("分类", "center", 12),
                _col("数量", "int", 11), _col("预估单价", "money", 14),
                _col("预估金额", "money", 15), _col("已买", "center", 11)],
               rows,
               _sum_row(6, "合计", {4: _f("=SUM(E%d:E%d)" % (first, last),
                                          round(total, 2))}),
               [4], {"已买": ["是", "否"],
                     "分类": ["食品", "日用", "生鲜", "其他"]})


def _maintenance(prompt, rng, n):
    today = datetime.date.today()
    faults = ["无法启动", "异响", "漏水", "屏幕闪烁", "过热", "按键失灵"]
    rows, total = [], 0
    first, last = 4, 3 + n
    for i in range(n):
        fee = rng.choice([0, 150, 380, 800, 1500])
        total += fee
        rows.append([PRODUCTS[i % len(PRODUCTS)],
                     faults[i % len(faults)],
                     today - datetime.timedelta(days=rng.randint(0, 30)),
                     NAMES[i % len(NAMES)], fee,
                     rng.choice(["待维修", "维修中", "已完成"]),
                     today + datetime.timedelta(days=rng.randint(0, 7))])
    return _mk("设备维修", _title_from(prompt, "设备维修记录"),
               "维修费用自动合计 · 状态可下拉选择",
               [_col("设备", width=18), _col("故障", width=16),
                _col("报修日期", "date", 14), _col("维修人", width=12),
                _col("费用", "money0", 13), _col("状态", "center", 12),
                _col("完成日期", "date", 14)],
               rows,
               _sum_row(7, "合计", {4: _f("=SUM(E%d:E%d)" % (first, last),
                                          total)}),
               [4], {"状态": ["待维修", "维修中", "已完成"]})


def _reading(prompt, rng, n):
    books = ["活着", "三体", "小王子", "人类简史", "穷爸爸富爸爸",
             "刻意练习", "明朝那些事儿", "百年孤独"]
    rows = []
    for i in range(n):
        pages = rng.choice([180, 260, 320, 450, 600])
        read = rng.randint(0, pages)
        r = 4 + i
        rows.append([books[i % len(books)], "作者%d" % (i + 1),
                     rng.choice(["小说", "历史", "成长", "科幻"]),
                     pages, read,
                     _f("=IF(D%d=0,0,E%d/D%d)" % (r, r, r),
                        round(read / pages, 4)),
                     rng.randint(3, 5),
                     "已读完" if read >= pages else
                     "在读" if read else "未开始"])
    return _mk("读书清单", _title_from(prompt, "读书清单"),
               "阅读进度自动计算",
               [_col("书名", width=20), _col("作者", width=14),
                _col("分类", "center", 12), _col("总页数", "int", 12),
                _col("已读页数", "int", 12), _col("进度", "percent", 11),
                _col("评分", "int", 10), _col("状态", "center", 12)],
               rows, None, [5],
               {"状态": ["未开始", "在读", "已读完"]})


def _meeting(prompt, rng, n):
    today = datetime.date.today()
    topics = ["周会", "项目评审", "客户沟通", "产品讨论", "复盘会",
              "培训分享"]
    rows = []
    for i in range(n):
        rows.append([today + datetime.timedelta(days=rng.randint(0, 14)),
                     rng.choice(["09:30", "10:00", "14:00", "15:30"]),
                     topics[i % len(topics)], NAMES[i % len(NAMES)],
                     rng.randint(3, 20),
                     rng.choice(["会议室A", "会议室B", "线上"]),
                     rng.choice(["待召开", "已确认", "已结束"])])
    return _mk("会议安排", _title_from(prompt, "会议安排表"),
               "状态可下拉选择",
               [_col("日期", "date", 14), _col("时间", "center", 11),
                _col("主题", width=20), _col("主持人", width=12),
                _col("参会人数", "int", 12), _col("地点", "center", 13),
                _col("状态", "center", 12)],
               rows, None, [4],
               {"状态": ["待召开", "已确认", "已结束", "已取消"]})


def _supplier(prompt, rng, n):
    rows = []
    for i in range(n):
        rows.append([CUSTOMERS[i % len(CUSTOMERS)], NAMES[i % len(NAMES)],
                     "139%08d" % rng.randint(0, 99999999),
                     rng.choice(["电子元件", "包装材料", "办公用品",
                                 "物流服务"]),
                     rng.choice([15, 30, 45, 60]),
                     rng.choice(["A", "B", "C"]),
                     rng.choice(["合作中", "合作中", "待评估"])])
    return _mk("供应商", _title_from(prompt, "供应商名录"),
               "评级与状态可下拉选择",
               [_col("供应商", width=18), _col("联系人", width=12),
                _col("电话", "center", 16), _col("主营", width=16),
                _col("账期(天)", "int", 12), _col("评级", "center", 10),
                _col("状态", "center", 12)],
               rows, None, [4],
               {"评级": ["A", "B", "C"],
                "状态": ["合作中", "待评估", "已停用"]})


TEMPLATES = [
    (r"报价", _quotation),
    (r"采购申请|采购单|进货单", _purchase),
    (r"排班|班表|轮班", _shift),
    (r"课程表|课表", _timetable),
    (r"花名册|员工名单|通讯录", _roster),
    (r"固定资产|资产台账|资产管理", _asset),
    (r"旅行|旅游|出行预算", _travel),
    (r"健身|运动打卡|减肥", _fitness),
    (r"OKR|目标管理|关键结果", _okr),
    (r"利润表|损益|财务报表", _income),
    (r"水电|燃气费|网费", _utilities),
    (r"购物清单|采购清单|买菜", _shopping),
    (r"维修|报修", _maintenance),
    (r"读书|书单|阅读清单", _reading),
    (r"会议安排|会议表|日程表", _meeting),
    (r"供应商", _supplier),
    (r"12\s*个?月|月度|每月|全年.*销售|销售.*趋势", _monthly),
    (r"库存|仓库|进销存", _inventory),
    (r"考勤|出勤|打卡", _attendance),
    (r"工资|薪资|薪酬", _salary),
    (r"记账|预算|开支|支出|费用报销|账本", _budget),
    (r"成绩|分数|考试|学生", _grades),
    (r"项目进度|任务|甘特|待办|排期", _project),
    (r"客户|CRM|跟进|线索", _customers),
    (r"订单", _orders),
    (r"销售|业绩|营收|商品.*卖", _sales),
]

# Template gallery for the window: category, name, example prompt.
TEMPLATE_CATALOG = [
    ("销售财务", "销售报表", "做一个销售报表，带利润率和柱状图"),
    ("销售财务", "月度销售趋势", "12个月销售趋势表，绿色，折线图"),
    ("销售财务", "报价单", "做一个服务报价单，金额自动算"),
    ("销售财务", "订单管理", "订单管理表，金额自动算"),
    ("销售财务", "利润表", "做一个利润表，毛利净利润自动算"),
    ("销售财务", "日常记账", "日常记账表，按分类汇总，饼图"),
    ("销售财务", "水电费记录", "水电费记录表，每月合计"),
    ("人事行政", "工资表", "工资表，带实发工资公式"),
    ("人事行政", "员工考勤", "员工考勤表，20人"),
    ("人事行政", "员工排班", "员工排班表，休息天数自动统计"),
    ("人事行政", "员工花名册", "员工花名册，部门电话入职日期"),
    ("人事行政", "会议安排", "会议安排表，主题主持人地点"),
    ("运营管理", "库存管理", "库存管理表，库存不足自动提醒"),
    ("运营管理", "采购申请", "采购申请表，金额自动算"),
    ("运营管理", "客户跟进", "客户跟进表，预计金额合计"),
    ("运营管理", "供应商名录", "供应商名录，账期和评级"),
    ("运营管理", "固定资产", "固定资产台账，净值自动算"),
    ("运营管理", "项目进度", "项目进度表，带状态下拉"),
    ("运营管理", "目标管理 OKR", "目标管理表，完成率自动算"),
    ("运营管理", "设备维修", "设备维修记录表，费用合计"),
    ("生活学习", "学生成绩", "学生成绩表，自动排名"),
    ("生活学习", "课程表", "做一个课程表，周一到周五"),
    ("生活学习", "旅行预算", "旅行预算表，预算和实际差额"),
    ("生活学习", "健身打卡", "健身打卡表，总消耗自动统计"),
    ("生活学习", "购物清单", "购物清单，预估金额自动算"),
    ("生活学习", "读书清单", "读书清单，阅读进度自动算"),
    ("生活学习", "自定义字段", "表格包含姓名、电话、部门、金额"),
]

EXAMPLES = [prompt for _cat, _name, prompt in TEMPLATE_CATALOG[:11]]


def plan(prompt, rows=None, theme=None, chart=None):
    """Rule-engine plan.  Returns a spec dict for xlsx.build_xlsx."""
    prompt = (prompt or "").strip()
    if not prompt:
        prompt = "销售报表"
    rng = _rng(prompt)
    n = rows or _rows_wanted(prompt)
    columns = _custom_columns(prompt)
    spec = None
    for pattern, builder in TEMPLATES:
        if re.search(pattern, prompt, re.I):
            spec = builder(prompt, rng, n)
            break
    if spec is None:
        spec = _custom(prompt, rng, n, columns) if columns else \
            _generic(prompt, rng, n)
    kind = _chart_type(prompt, chart,
                       default="line" if spec["sheets"][0]["name"]
                       == "月度销售" else
                       "pie" if len(spec["sheets"]) > 1 else "bar")
    # budget: chart lives on the summary sheet
    if len(spec["sheets"]) > 1 and kind:
        target = spec["sheets"][1]
        target["chart"] = {"type": kind, "title": "分类占比",
                           "category": 0, "values": [1]}
        target.pop("_chart_values", None)
        kind = None
    spec = _finish(spec, prompt, kind)
    if theme:
        spec["theme"] = theme
    spec["engine"] = "rules"
    spec["prompt"] = prompt
    return spec


def plan_from_csv(text, prompt="", theme=None, chart=None):
    """Beautify pasted CSV/TSV data: types, totals, chart, styles."""
    sample = text.strip()
    dialect = "\t" if "\t" in sample.splitlines()[0] else ","
    rows = [r for r in csv.reader(io.StringIO(sample),
                                  delimiter=dialect) if any(r)]
    if len(rows) < 2:
        raise ValueError("至少需要表头和一行数据")
    header = [h.strip() or "列%d" % (i + 1)
              for i, h in enumerate(rows[0][:14])]
    body = []
    for raw in rows[1:201]:
        row = []
        for i in range(len(header)):
            cell = raw[i].strip() if i < len(raw) else ""
            try:
                num = float(cell.replace(",", "").replace("¥", ""))
                row.append(int(num) if num == int(num) else num)
            except ValueError:
                row.append(cell)
        body.append(row)
    cols = []
    for i, name in enumerate(header):
        numeric = all(isinstance(r[i], (int, float)) or r[i] == ""
                      for r in body)
        cols.append(_col(name, _guess_type(name) if numeric else "text",
                         16))
        if numeric and cols[-1]["type"] == "text":
            cols[-1]["type"] = "number"
    numeric_idx = [i for i, c in enumerate(cols)
                   if c["type"] in ("money", "number", "int", "percent")]
    first, last = 4, 3 + len(body)
    summary = None
    if numeric_idx:
        summary = ["合计"] + [""] * (len(cols) - 1)
        for i in numeric_idx:
            letter = col_letter(i + 1)
            summary[i] = _f("=SUM(%s%d:%s%d)" % (letter, first, letter,
                                                 last),
                            round(sum(r[i] for r in body
                                      if isinstance(r[i], (int, float))),
                                  2))
    title = _title_from(prompt, "数据表")
    sheet = {"name": "数据表", "title": title,
             "subtitle": "由粘贴数据生成 · 合计自动计算",
             "columns": cols, "rows": body, "summary": summary,
             "color_scale": True,
             "_chart_values": numeric_idx[:1] or None}
    spec = {"title": title, "sheets": [sheet]}
    spec = _finish(spec, prompt or title, _chart_type(prompt, chart))
    if theme:
        spec["theme"] = theme
    spec["engine"] = "csv"
    spec["prompt"] = prompt
    return spec


# ------------------------------------------------------- local model engine
def ollama_models(timeout=2):
    try:
        req = urllib.request.Request(
            "http://127.0.0.1:11434/api/tags",
            headers={"User-Agent": "ai-sheet-maker"})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        return [m.get("name", "") for m in data.get("models", [])]
    except Exception:
        return []


def _sanitize_model_spec(data, prompt):
    if not isinstance(data, dict):
        return None
    cols_in = data.get("columns") or []
    rows_in = data.get("rows") or []
    if not (1 <= len(cols_in) <= 14) or not rows_in:
        return None
    cols = []
    for c in cols_in:
        if isinstance(c, str):
            name, type_ = c, _guess_type(c)
        else:
            name = str(c.get("name", "列"))[:20]
            type_ = c.get("type") if c.get("type") in (
                "text", "money", "int", "number", "percent", "date",
                "center") else _guess_type(name)
        cols.append(_col(name, type_, 16))
    rows = []
    for raw in rows_in[:200]:
        if not isinstance(raw, list):
            continue
        row = []
        for i in range(len(cols)):
            cell = raw[i] if i < len(raw) else ""
            if isinstance(cell, str) and cell.startswith("="):
                # only simple in-sheet formulas from the model
                if re.fullmatch(r"=[A-Z0-9+\-*/(),.:$<>= ]{1,60}", cell):
                    row.append(_f(cell, None))
                else:
                    row.append("")
            elif isinstance(cell, (int, float, str)):
                row.append(cell)
            else:
                row.append(str(cell))
        rows.append(row)
    if not rows:
        return None
    title = str(data.get("title") or "AI 表格")[:40]
    numeric = [i for i, c in enumerate(cols)
               if c["type"] in ("money", "number", "int")]
    sheet = {"name": "数据表", "title": title,
             "subtitle": str(data.get("subtitle") or "")[:60],
             "columns": cols, "rows": rows, "color_scale": True,
             "_chart_values": numeric[:1] or None}
    spec = {"title": title, "sheets": [sheet]}
    spec = _finish(spec, prompt, _chart_type(prompt))
    spec["engine"] = "ollama"
    spec["prompt"] = prompt
    return spec


def plan_with_model(prompt, model=None, timeout=90):
    """Ask the local Ollama model for a table spec; None on failure."""
    models = ollama_models()
    if not models:
        return None
    model = model or next(
        (m for m in models if "qwen" in m.lower()), models[0])
    instruction = (
        "你是表格设计师。根据需求只输出 JSON，不要解释。格式："
        '{"title":"标题","subtitle":"副标题",'
        '"columns":[{"name":"列名","type":"text|money|int|number|'
        'percent|date|center"}],"rows":[[值,...]]}。'
        "rows 给 8-15 行真实感示例数据；需要计算的列用公式字符串如 "
        '"=C4*D4"（数据从第4行开始）。需求：' + prompt)
    payload = json.dumps({
        "model": model, "prompt": instruction, "stream": False,
        "format": "json",
        "options": {"temperature": 0.4}}).encode("utf-8")
    req = urllib.request.Request(
        "http://127.0.0.1:11434/api/generate", data=payload,
        headers={"Content-Type": "application/json",
                 "User-Agent": "ai-sheet-maker"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        spec_data = json.loads(data.get("response", "{}"))
    except Exception:
        return None
    spec = _sanitize_model_spec(spec_data, prompt)
    if spec:
        spec["model"] = model
    return spec


def preview(spec):
    """JSON-able preview for the window (first sheet + chart data)."""
    sheet = spec["sheets"][0]
    chart_sheet = next((s for s in spec["sheets"] if s.get("chart")),
                       sheet)
    chart = chart_sheet.get("chart") or {}
    labels, values = [], []
    if chart:
        ci = chart.get("category", 0)
        vi = (chart.get("values") or [1])[0]
        for row in chart_sheet.get("rows") or []:
            lab = row[ci] if ci < len(row) else ""
            val = row[vi] if vi < len(row) else 0
            if isinstance(lab, dict):
                lab = lab.get("v", "")
            if isinstance(val, dict):
                val = val.get("v", 0)
            labels.append(str(lab))
            try:
                values.append(float(val or 0))
            except (TypeError, ValueError):
                values.append(0.0)

    def cell(v):
        if isinstance(v, dict):
            return {"formula": v.get("f", ""), "value": v.get("v")}
        if isinstance(v, (datetime.date, datetime.datetime)):
            return v.isoformat()[:10]
        return v

    return {
        "title": spec.get("title", ""),
        "theme": spec.get("theme", "blue"),
        "engine": spec.get("engine", "rules"),
        "model": spec.get("model", ""),
        "sheets": [s["name"] for s in spec["sheets"]],
        "columns": [c["name"] for c in sheet["columns"]],
        "rows": [[cell(v) for v in row]
                 for row in (sheet.get("rows") or [])[:30]],
        "summary": [cell(v) for v in sheet["summary"]]
                   if sheet.get("summary") else None,
        "chart": {"type": chart.get("type"), "labels": labels,
                  "values": values,
                  "title": chart.get("title", "")} if chart else None,
    }


# ------------------------------------------------------- editable document
_FORMULA_OK = re.compile(
    r"^=[A-Za-z0-9_+\-*/(),.:$<>=%!&'\"\u4e00-\u9fff ]{1,200}$")
_CELL_TYPES = ("text", "money", "money0", "int", "number", "percent",
               "date", "center")


def _raw_cell(v):
    if isinstance(v, dict):
        return {"f": v.get("f", ""), "v": v.get("v")}
    if isinstance(v, (datetime.date, datetime.datetime)):
        return v.isoformat()[:10]
    return v


def editor_spec(spec):
    """JSON document the window grid edits (raw cells incl. formulas)."""
    sheets = []
    for sheet in spec["sheets"]:
        sheets.append({
            "name": sheet["name"],
            "title": sheet.get("title", ""),
            "subtitle": sheet.get("subtitle", ""),
            "note": sheet.get("note", ""),
            "columns": [dict(c) for c in sheet["columns"]],
            "rows": [[_raw_cell(v) for v in row]
                     for row in sheet.get("rows") or []],
            "summary": ([_raw_cell(v) for v in sheet["summary"]]
                        if sheet.get("summary") else None),
            "chart": sheet.get("chart"),
            "validations": sheet.get("validations") or {},
            "color_scale": bool(sheet.get("color_scale")),
            "cell_styles": sheet.get("cell_styles") or {},
        })
    return {"title": spec.get("title", "表格"),
            "theme": spec.get("theme", "blue"),
            "engine": spec.get("engine", "rules"),
            "model": spec.get("model", ""), "sheets": sheets}


def _clean_cell(v, col_type):
    if isinstance(v, dict):
        formula = str(v.get("f", ""))[:200]
        if formula.startswith("=") and _FORMULA_OK.match(formula) \
                and "[" not in formula:
            cached = v.get("v")
            if not isinstance(cached, (int, float, str)) or \
                    isinstance(cached, bool):
                cached = None
            return {"f": formula, "v": cached}
        return ""
    if isinstance(v, bool) or v is None:
        return "" if v is None else str(v)
    if isinstance(v, (int, float)):
        return v
    text = str(v)[:500]
    if text.startswith("="):
        return _clean_cell({"f": text, "v": None}, col_type)
    if col_type == "date":
        try:
            return datetime.date.fromisoformat(text[:10])
        except ValueError:
            return text
    return text


def spec_from_editor(data):
    """Validate an edited document from the window -> build spec."""
    if not isinstance(data, dict) or not data.get("sheets"):
        raise ValueError("没有可导出的表格")
    sheets = []
    for raw in data["sheets"][:10]:
        cols_in = (raw.get("columns") or [])[:26]
        if not cols_in:
            continue
        cols = []
        for c in cols_in:
            if isinstance(c, str):
                c = {"name": c}
            type_ = c.get("type") if c.get("type") in _CELL_TYPES \
                else "text"
            try:
                width = max(6, min(48, float(c.get("width") or 16)))
            except (TypeError, ValueError):
                width = 16
            cols.append(_col(str(c.get("name") or "列")[:30], type_,
                             width))

        def clean_row(row):
            row = row if isinstance(row, list) else []
            return [_clean_cell(row[i] if i < len(row) else "",
                                cols[i]["type"])
                    for i in range(len(cols))]

        rows = [clean_row(r) for r in (raw.get("rows") or [])[:500]]
        while rows and all(v == "" for v in rows[-1]):
            rows.pop()
        summary = clean_row(raw["summary"]) if raw.get("summary") \
            else None
        if summary and all(v == "" for v in summary):
            summary = None
        chart = raw.get("chart") or None
        if chart:
            values = [int(v) for v in (chart.get("values") or [])
                      if isinstance(v, (int, float))
                      and 0 <= int(v) < len(cols)]
            kind = chart.get("type")
            chart = ({"type": kind if kind in ("bar", "line", "pie")
                      else "bar",
                      "title": str(chart.get("title") or "")[:60],
                      "category": max(0, min(len(cols) - 1,
                                             int(chart.get("category")
                                                 or 0))),
                      "values": values[:4]} if values else None)
        validations = {}
        for name, options in (raw.get("validations") or {}).items():
            if name in [c["name"] for c in cols] and options:
                validations[str(name)[:30]] = [str(o)[:30]
                                               for o in options[:30]]
        styles = {}
        for key, st in (raw.get("cell_styles") or {}).items():
            if re.fullmatch(r"\d{1,4}:\d{1,2}", str(key)) \
                    and isinstance(st, dict):
                styles[str(key)] = {
                    k: st[k] for k in ("bold", "fill", "align", "color")
                    if k in st and isinstance(st[k], (bool, str))}
        sheets.append({
            "name": (str(raw.get("name") or "数据表")[:31]
                     .replace("/", " ").replace("\\", " ")),
            "title": str(raw.get("title") or "")[:80],
            "subtitle": str(raw.get("subtitle") or "")[:120],
            "note": str(raw.get("note") or
                        "由 AI 表格工坊生成 · 示例数据可直接替换，"
                        "公式会自动重算")[:160],
            "columns": cols, "rows": rows, "summary": summary,
            "chart": chart, "validations": validations,
            "color_scale": bool(raw.get("color_scale")),
            "cell_styles": styles})
    if not sheets:
        raise ValueError("没有可导出的表格")
    theme = data.get("theme")
    return {"title": str(data.get("title") or sheets[0]["title"]
                         or "表格")[:80],
            "theme": theme if theme in ("blue", "green", "orange",
                                         "purple", "pink", "teal",
                                         "mono") else "blue",
            "sheets": sheets, "engine": "editor"}
