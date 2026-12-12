# 千倍日报 ROI/LTV 分析页构建脚本
# 口径（2026-12-10 更新）：
#   付费LTVn  = dayN累计充值 ÷ 当天AF激活量（人均 USD）
#   ROIn      = (dayN累计充值 + dayN累计广告收入) ÷ 消耗
#   倍率n     = 付费LTVn ÷ 付费LTV0
#   仅保留 12/07-12/13 测试；10月数据不再展示
#   三个视角：Purchase计划 / Install计划 / 总计
#   空心圆 / 虚线边框用于表示最新有数日为“部分数据”
#   数据来源：FB广告后台数据、af留存、af充值、广告回收、af注册、af付费设备数
import pandas as pd
import json
import numpy as np
import os

FILE_PATH = os.environ.get("QIANBEI_XLSX", os.path.join(os.path.dirname(os.path.abspath(__file__)), "千倍日报.xlsx"))
OUT_HTML = os.path.join(os.path.dirname(os.path.abspath(__file__)), "roi_dashboard.html")
AF_DATA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "af_data.json")
REPORT_DATE = pd.Timestamp.now().normalize()
SHOW_DAYS = 8
RETENTION_DAYS = 19
START = "2026-12-07"
END = REPORT_DATE.strftime("%Y-%m-%d")


def safe_float(v):
    try:
        f = float(v)
        return f if not np.isnan(f) else 0.0
    except (TypeError, ValueError):
        return 0.0


def safe_int(v):
    try:
        return int(v)
    except (TypeError, ValueError):
        return 0


def ret_label(n):
    """留档命名：day1=次留，其后依次三留、四留…（无"二留"，中文数字）"""
    if n == 1:
        return "次留"
    names = ["", "", "", "三", "四", "五", "六", "七", "八", "九", "十",
             "十一", "十二", "十三", "十四", "十五", "十六", "十七", "十八", "十九", "二十"]
    return f"{names[n + 1]}留"


def classify_behavior(name):
    s = str(name).lower()
    if "purchase" in s:
        return "purchase"
    if "install" in s:
        return "install"
    return "other"


def load_raw_data():
    # 1. FB 广告后台数据：消耗、购物次数
    fb = pd.read_excel(FILE_PATH, sheet_name="FB广告后台数据")
    fb["单日_clean"] = pd.to_datetime(fb["单日"], errors="coerce")
    fb_dec = fb[(fb["单日_clean"] >= START) & (fb["单日_clean"] <= END)].copy()
    fb_dec["行为"] = fb_dec["广告系列名称"].apply(classify_behavior)

    # 2. af 留存：激活数、留存人数
    ret = pd.read_excel(FILE_PATH, sheet_name="af留存")
    ret["Cohort Day"] = pd.to_datetime(ret["Cohort Day"], errors="coerce")
    ret_dec = ret[(ret["Cohort Day"] >= START) & (ret["Cohort Day"] <= END)].copy()
    ret_dec["行为"] = ret_dec["Campaign"].apply(classify_behavior)

    # 3. af 注册：注册数
    reg = pd.read_excel(FILE_PATH, sheet_name="af注册")
    reg["Cohort Day"] = pd.to_datetime(reg["Cohort Day"], errors="coerce")
    reg_dec = reg[(reg["Cohort Day"] >= START) & (reg["Cohort Day"] <= END)].copy()
    reg_dec["行为"] = reg_dec["Campaign"].apply(classify_behavior)

    # 4. af 充值：内购充值值
    rech = pd.read_excel(FILE_PATH, sheet_name="af充值")
    rech["Cohort Day"] = pd.to_datetime(rech["Cohort Day"], errors="coerce")
    rech_dec = rech[(rech["Cohort Day"] >= START) & (rech["Cohort Day"] <= END)].copy()
    rech_dec["行为"] = rech_dec["Campaign"].apply(classify_behavior)

    # 5. af 付费设备数
    paid = pd.read_excel(FILE_PATH, sheet_name="af付费设备数")
    paid = paid[paid["Campaign"].notna() & (paid["Campaign"] != "Campaign")].copy()
    paid["Cohort Day"] = pd.to_datetime(paid["Cohort Day"], errors="coerce")
    paid["行为"] = paid["Campaign"].apply(classify_behavior)
    paid_dec = paid[(paid["Cohort Day"] >= START) & (paid["Cohort Day"] <= END)].copy()

    # 6. 广告回收：广告收入
    ad_rev = pd.read_excel(FILE_PATH, sheet_name="广告回收")
    ad_rev["日期"] = pd.to_datetime(ad_rev["日期"], errors="coerce")
    ad_rev["行为"] = ad_rev["行为"].apply(classify_behavior)
    ad_rev_dec = ad_rev[(ad_rev["日期"] >= START) & (ad_rev["日期"] <= END)].copy()

    return fb_dec, ret_dec, reg_dec, rech_dec, paid_dec, ad_rev_dec


def aggregate_by_date_and_behavior(fb_dec, ret_dec, reg_dec, rech_dec, paid_dec, ad_rev_dec):
    dates = pd.date_range(START, END)
    data = {}

    for d in dates:
        data[d] = {}
        for beh in ["install", "purchase", "other"]:
            data[d][beh] = {
                "cost": 0.0,
                "activations": 0,
                "registrations": 0,
                "purchases": 0,
                "paid_devices": 0,
                "recharge": [0.0] * SHOW_DAYS,
                "ad_revenue": [0.0] * SHOW_DAYS,
                "retention_users": {},  # day -> [retained, total]
            }

    # FB：消耗、购物
    for _, row in fb_dec.iterrows():
        d = row["单日_clean"]
        beh = row["行为"]
        if beh not in ["install", "purchase"] or d not in data:
            continue
        data[d][beh]["cost"] += safe_float(row["已花费金额 (USD)"])
        data[d][beh]["purchases"] += safe_int(row["购物次数"])

    # af留存：激活 + 留存人数
    for _, row in ret_dec.iterrows():
        d = row["Cohort Day"]
        beh = row["行为"]
        if d not in data:
            continue
        users = safe_int(row["Users"])
        data[d][beh]["activations"] += users
        for col in row.index:
            s = str(col)
            if "sessions - Unique users - day" in s:
                try:
                    day_n = int(s.split("day")[1].split()[0])
                except (ValueError, IndexError):
                    continue
                v = row[col]
                if pd.notna(v) and users > 0:
                    if day_n not in data[d][beh]["retention_users"]:
                        data[d][beh]["retention_users"][day_n] = [0, 0]
                    data[d][beh]["retention_users"][day_n][0] += safe_int(v)
                    data[d][beh]["retention_users"][day_n][1] += users

    # af注册
    for _, row in reg_dec.iterrows():
        d = row["Cohort Day"]
        beh = row["行为"]
        if d not in data:
            continue
        data[d][beh]["registrations"] += safe_int(row["af_new_registration - count - day 0 - partial"])

    # af充值
    for _, row in rech_dec.iterrows():
        d = row["Cohort Day"]
        beh = row["行为"]
        if d not in data:
            continue
        for n in range(SHOW_DAYS):
            col = f"revenue - sum - day {n}"
            data[d][beh]["recharge"][n] += safe_float(row.get(col, 0))

    # af付费设备数
    for _, row in paid_dec.iterrows():
        d = row["Cohort Day"]
        beh = row["行为"]
        if d not in data:
            continue
        data[d][beh]["paid_devices"] += safe_int(row.get("af_purchase - Unique users - day 0", 0))

    # 广告回收
    for _, row in ad_rev_dec.iterrows():
        d = row["日期"]
        beh = row["行为"]
        if beh not in ["install", "purchase"] or d not in data:
            continue
        for n in range(SHOW_DAYS):
            col = f"day {n} 充值"
            data[d][beh]["ad_revenue"][n] += safe_float(row.get(col, 0))

    return data


def zero_metrics():
    return {"cost": 0.0, "activations": 0, "registrations": 0, "purchases": 0,
            "paid_devices": 0, "recharge": [0.0] * SHOW_DAYS, "ad_revenue": [0.0] * SHOW_DAYS,
            "retention_users": {}}


def make_total(data, date):
    total = zero_metrics()
    day_data = data.get(date)
    if not day_data:
        return total
    for beh in ["install", "purchase", "other"]:
        s = day_data[beh]
        total["cost"] += s["cost"]
        total["activations"] += s["activations"]
        total["registrations"] += s["registrations"]
        total["purchases"] += s["purchases"]
        total["paid_devices"] += s["paid_devices"]
        for n in range(SHOW_DAYS):
            total["recharge"][n] += s["recharge"][n]
            total["ad_revenue"][n] += s["ad_revenue"][n]
        for day_n, vals in s["retention_users"].items():
            if day_n not in total["retention_users"]:
                total["retention_users"][day_n] = [0, 0]
            total["retention_users"][day_n][0] += vals[0]
            total["retention_users"][day_n][1] += vals[1]
    return total


def build_cohort(date, metrics):
    elapsed = (REPORT_DATE - date).days + 1
    partial_day = elapsed - 1 if elapsed <= SHOW_DAYS else SHOW_DAYS - 1

    cost = metrics["cost"]
    activations = metrics["activations"]
    registrations = metrics["registrations"]
    purchases = metrics["purchases"]

    if activations == 0:
        return None

    paid_rate = metrics["paid_devices"] / activations * 100 if activations else 0

    # 计算留存率 day1-19
    retention = [None] * (RETENTION_DAYS + 1)
    for day_n, (retained, total) in metrics["retention_users"].items():
        if 1 <= day_n <= RETENTION_DAYS and total > 0:
            retention[day_n] = round(retained / total * 100, 2)

    # 衰减率：dayN 相对 day(N-1) 的留存衰减百分比
    decay = [None] * (RETENTION_DAYS + 1)
    for n in range(2, RETENTION_DAYS + 1):
        if retention[n] is not None and retention[n - 1] is not None and retention[n - 1] > 0:
            decay[n] = round((retention[n - 1] - retention[n]) / retention[n - 1] * 100, 2)

    recharge, ad_revenue, paid_ltv, roi, multiple = [], [], [], [], []
    d0_recharge = None

    for n in range(SHOW_DAYS):
        if n < elapsed:
            r = metrics["recharge"][n]
            a = metrics["ad_revenue"][n]
            total_rev = r + a
            ltv_val = r / activations
            roi_val = total_rev / cost * 100 if cost > 0 else None

            if n == 0:
                d0_recharge = r
                mult_val = 1.0
            else:
                mult_val = r / d0_recharge if d0_recharge and d0_recharge > 0 else None

            recharge.append(round(r, 2))
            ad_revenue.append(round(a, 2))
            paid_ltv.append(round(ltv_val, 3))
            roi.append(round(roi_val, 2) if roi_val is not None else None)
            multiple.append(round(mult_val, 2) if mult_val is not None else None)
        else:
            recharge.append(None)
            ad_revenue.append(None)
            paid_ltv.append(None)
            roi.append(None)
            multiple.append(None)

    return {
        "date": date.strftime("%Y-%m-%d"),
        "cost": round(cost, 2),
        "activations": activations,
        "registrations": registrations,
        "purchases": purchases,
        "paidDevices": metrics["paid_devices"],
        "paidRate": round(paid_rate, 2),
        "retention": retention,
        "decay": decay,
        "recharge": recharge,
        "adRevenue": ad_revenue,
        "ltv": paid_ltv,
        "roi": roi,
        "multiple": multiple,
        "partialDay": partial_day,
    }


def load_api_data(fb_dec):
    """优先路径：AF Pull API 数据（激活/注册/充值/广告收入/付费设备/留存）+ Excel 叠加消耗和购物次数"""
    raw = json.load(open(AF_DATA, encoding="utf-8"))
    data = {}
    for d_str, behs in raw["data"].items():
        d = pd.Timestamp(d_str)
        data[d] = {}
        for beh in ("install", "purchase", "other"):
            s = behs.get(beh)
            if s is None:
                s = {"cost": 0.0, "activations": 0, "registrations": 0, "purchases": 0,
                     "paid_devices": 0, "recharge": [0.0] * SHOW_DAYS, "ad_revenue": [0.0] * SHOW_DAYS,
                     "retention_users": {}}
            data[d][beh] = {
                "cost": float(s.get("cost", 0)),
                "activations": int(s.get("activations", 0)),
                "registrations": int(s.get("registrations", 0)),
                "purchases": int(s.get("purchases", 0)),
                "paid_devices": int(s.get("paid_devices", 0)),
                "recharge": [float(x) for x in s.get("recharge", [0] * SHOW_DAYS)],
                "ad_revenue": [float(x) for x in s.get("ad_revenue", [0] * SHOW_DAYS)],
                "retention_users": {int(k): [int(v[0]), int(v[1])] for k, v in s.get("retention_users", {}).items()},
            }
    # 叠加 FB 消耗/购物次数（Excel，按日期+行为）
    for _, row in fb_dec.iterrows():
        d = row["单日_clean"]
        beh = row["行为"]
        if d not in data or beh not in data[d]:
            continue
        data[d][beh]["cost"] += safe_float(row["已花费金额 (USD)"])
        data[d][beh]["purchases"] += safe_int(row["购物次数"])
    return data


def compute_cohorts_raw():
    fb_dec, ret_dec, reg_dec, rech_dec, paid_dec, ad_rev_dec = load_raw_data()
    if os.path.exists(AF_DATA):
        data = load_api_data(fb_dec)
    else:
        data = aggregate_by_date_and_behavior(fb_dec, ret_dec, reg_dec, rech_dec, paid_dec, ad_rev_dec)

    total_cohorts = []
    install_cohorts = []
    purchase_cohorts = []

    for d in pd.date_range(START, END):
        c_total = build_cohort(d, make_total(data, d))
        if c_total:
            total_cohorts.append(c_total)

        day_data = data.get(d, {})
        c_install = build_cohort(d, day_data.get("install", zero_metrics()))
        if c_install:
            install_cohorts.append(c_install)

        c_purchase = build_cohort(d, day_data.get("purchase", zero_metrics()))
        if c_purchase:
            purchase_cohorts.append(c_purchase)

    return total_cohorts, install_cohorts, purchase_cohorts


def latest(values):
    return next((v for v in reversed(values) if v is not None), None)


def summary_cards(views):
    total_view = next(v for v in views if v["name"] == "总计")
    cs = total_view["cohorts"]
    cost = sum(c["cost"] for c in cs)
    activations = sum(c["activations"] for c in cs)
    registrations = sum(c["registrations"] for c in cs)
    latest_recharge = sum(latest(c["recharge"]) or 0 for c in cs)
    latest_ad = sum(latest(c["adRevenue"]) or 0 for c in cs)
    roi = (latest_recharge + latest_ad) / cost * 100 if cost else 0

    total_revenue = latest_recharge + latest_ad
    revenue_sub = f'<div class="card-sub">充值 {latest_recharge:,.2f} <span style="opacity:.6">|</span> 广告 {latest_ad:,.2f}</div>'
    cards = [
        ("总消耗", f"{cost:,.2f}", "USD"),
        ("总收入", f"{total_revenue:,.2f}", "USD", revenue_sub),
        ("总AF激活", f"{activations:,}", ""),
        ("总AF注册", f"{registrations:,}", ""),
        ("最新总ROI", f"{roi:.2f}%", ""),
    ]
    html = ""
    for item in cards:
        if len(item) == 3:
            title, value, unit = item
            sub = ""
        else:
            title, value, unit, sub = item
        u = f"<small> · {unit}</small>" if unit else ""
        html += f'<div class="card"><div class="card-label">{title}{u}</div><div class="card-value">{value}</div>{sub}</div>'
    return f'<div class="summary-cards">{html}</div>'


def table_rows(cohorts, key, fmt, color_fn=None):
    rows = []
    for c in cohorts:
        tds = ""
        for i, v in enumerate(c[key]):
            cls = "number"
            if v is not None and i == c.get("partialDay"):
                cls += " partial"
            if v is not None and color_fn:
                cls += " " + color_fn(v)
            disp = fmt(v) if v is not None else "—"
            tds += f"<td class='{cls}'>{disp}</td>"
        rows.append(f"<tr><td class='date'>{c['date']}</td>{tds}</tr>")
    # 加权行：未跑完档（最新买量日该天尚未完整过去）用虚线底，不用黄色色块
    boundary = newest_partial_day(cohorts)
    boundary = boundary if boundary is not None else 99
    tds = ""
    for n in range(SHOW_DAYS):
        total_weight_val = 0
        total_divisor = 0
        has = False
        for c in cohorts:
            if n < len(c[key]) and c[key][n] is not None:
                if key == "ltv":
                    total_weight_val += c["recharge"][n]
                    total_divisor += c["activations"]
                elif key == "roi":
                    total_weight_val += c["recharge"][n] + c["adRevenue"][n]
                    total_divisor += c["cost"]
                elif key == "multiple":
                    total_weight_val += c["recharge"][n]
                    total_divisor += c["recharge"][0]
                has = True
        if not has:
            val = None
        elif key == "ltv":
            val = total_weight_val / total_divisor if total_divisor else 0
        elif key == "roi":
            val = total_weight_val / total_divisor * 100 if total_divisor else 0
        elif key == "multiple":
            val = total_weight_val / total_divisor if total_divisor else 0
        disp = fmt(val) if val is not None else "—"
        incomplete = val is not None and n >= boundary
        cls = "number w-partial" if incomplete else "number"
        tds += f"<td class='{cls}' style='font-weight:700;background:#f8f9fa'>{disp}</td>"
    rows.append(f"<tr style='background:#f8f9fa;font-weight:700'><td>加权</td>{tds}</tr>")
    return "\n".join(rows)


def retention_rows(cohorts):
    rows = []
    labels = [ret_label(n) for n in range(1, RETENTION_DAYS + 1)]
    for c in cohorts:
        tds = ""
        for n in range(1, RETENTION_DAYS + 1):
            v = c["retention"][n]
            disp = f"{v:.2f}%" if v is not None else "—"
            tds += f"<td class='number'>{disp}</td>"
        rows.append(f"<tr><td class='date'>{c['date']}</td>{tds}</tr>")
    # 加权行：未跑完档用虚线底
    boundary = newest_partial_day(cohorts)
    boundary = boundary if boundary is not None else 99
    tds = ""
    for n in range(1, RETENTION_DAYS + 1):
        retained = 0
        total = 0
        for c in cohorts:
            if c["retention"][n] is not None:
                retained += c["retention"][n] / 100 * c["activations"]
                total += c["activations"]
        val = retained / total * 100 if total else None
        disp = f"{val:.2f}%" if val is not None else "—"
        cls = "number w-partial" if (val is not None and n >= boundary) else "number"
        tds += f"<td class='{cls}' style='font-weight:700;background:#f8f9fa'>{disp}</td>"
    rows.append(f"<tr style='background:#f8f9fa;font-weight:700'><td>加权</td>{tds}</tr>")
    return "\n".join(rows), labels


def decay_rows(cohorts):
    rows = []
    labels = [f"{ret_label(i - 1)}→{ret_label(i)}" for i in range(2, RETENTION_DAYS + 1)]
    for c in cohorts:
        tds = ""
        for n in range(2, RETENTION_DAYS + 1):
            v = c["decay"][n]
            disp = f"{v:.2f}%" if v is not None else "—"
            tds += f"<td class='number'>{disp}</td>"
        rows.append(f"<tr><td class='date'>{c['date']}</td>{tds}</tr>")
    # 加权衰减：基于加权留存计算；未跑完档用虚线底
    boundary = newest_partial_day(cohorts)
    boundary = boundary if boundary is not None else 99
    tds = ""
    for n in range(2, RETENTION_DAYS + 1):
        retained_prev = 0
        retained_curr = 0
        total = 0
        for c in cohorts:
            if c["retention"][n] is not None and c["retention"][n - 1] is not None:
                retained_prev += c["retention"][n - 1] / 100 * c["activations"]
                retained_curr += c["retention"][n] / 100 * c["activations"]
                total += c["activations"]
        val = (retained_prev - retained_curr) / retained_prev * 100 if retained_prev else None
        disp = f"{val:.2f}%" if val is not None else "—"
        cls = "number w-partial" if (val is not None and n >= boundary) else "number"
        tds += f"<td class='{cls}' style='font-weight:700;background:#f8f9fa'>{disp}</td>"
    rows.append(f"<tr style='background:#f8f9fa;font-weight:700'><td>加权</td>{tds}</tr>")
    return "\n".join(rows), labels


def weighted_line(cs, key):
    result = []
    for n in range(SHOW_DAYS):
        total_weight_val = 0
        total_divisor = 0
        count = 0
        for c in cs:
            if n < len(c[key]) and c[key][n] is not None:
                if key == "ltv":
                    total_weight_val += c["recharge"][n]
                    total_divisor += c["activations"]
                elif key == "roi":
                    total_weight_val += c["recharge"][n] + c["adRevenue"][n]
                    total_divisor += c["cost"]
                elif key == "multiple":
                    total_weight_val += c["recharge"][n]
                    total_divisor += c["recharge"][0]
                count += 1
        if count == 0:
            result.append(None)
        elif key == "ltv":
            result.append(round(total_weight_val / total_divisor, 3) if total_divisor else None)
        elif key == "roi":
            result.append(round(total_weight_val / total_divisor * 100, 2) if total_divisor else None)
        elif key == "multiple":
            result.append(round(total_weight_val / total_divisor, 2) if total_divisor else None)
    return result


def newest_partial_day(cohorts):
    """最新买量日的 partialDay（越小越新）。加权第 n 档完整与否以此为准：
    最新买量日的第 n 天尚未完整过去，则加权第 n 档为"未跑完"。"""
    pds = [c.get("partialDay") for c in cohorts if c.get("partialDay") is not None]
    return min(pds) if pds else None


def chart_cfg(canvas_id, title, cohorts, key, suffix):
    datasets = []
    colors = ["#667eea", "#10b981", "#f59e0b", "#ef4444", "#8b5cf6", "#ec4899", "#14b8a6"]
    for i, c in enumerate(cohorts):
        bg = []
        for idx, v in enumerate(c[key]):
            if v is not None and idx == c.get("partialDay"):
                bg.append("transparent")
            else:
                bg.append(colors[i % len(colors)])
        datasets.append({
            "label": c["date"],
            "data": c[key],
            "borderColor": colors[i % len(colors)],
            "backgroundColor": bg,
            "tension": 0.3, "pointRadius": 4, "spanGaps": False, "borderWidth": 2,
            "pointStyle": "circle",
            "pointBorderWidth": 2,
            "order": 2,
        })
    wdata = weighted_line(cohorts, key)
    # 加权线：整条黑色虚线连接；刻度点 实心黑方块=该档已跑完，空心黑框=未跑完
    npd = newest_partial_day(cohorts)
    pbg = ["#1f2937" if (npd is None or i < npd) else "#ffffff" for i in range(len(wdata))]
    datasets.append({
        "label": "加权",
        "data": wdata,
        "borderColor": "#1f2937",
        "backgroundColor": "#1f2937",
        "borderDash": [6, 4],
        "tension": 0.35, "pointRadius": 5, "spanGaps": False, "borderWidth": 2.5,
        "pointStyle": "rectRot",
        "pointBackgroundColor": pbg,
        "pointBorderColor": "#1f2937",
        "pointBorderWidth": 2,
        "order": 1,
    })
    decimals = 1 if key == "ltv" else (0 if key == "roi" else 1)
    return {
        "id": canvas_id, "title": title, "suffix": suffix, "decimals": decimals,
        "labels": [f"day{i}" for i in range(SHOW_DAYS)],
        "datasets": datasets,
    }


def retention_chart_cfg(canvas_id, title, cohorts):
    datasets = []
    colors = ["#667eea", "#10b981", "#f59e0b", "#ef4444", "#8b5cf6", "#ec4899", "#14b8a6"]
    labels = [ret_label(n) for n in range(1, RETENTION_DAYS + 1)]
    # 各买量日：细线弱背景（可在图例里开关）
    for i, c in enumerate(cohorts):
        data = [c["retention"][n] for n in range(1, RETENTION_DAYS + 1)]
        datasets.append({
            "label": c["date"],
            "data": data,
            "borderColor": colors[i % len(colors)],
            "backgroundColor": "transparent",
            "tension": 0.35, "pointRadius": 0, "pointHoverRadius": 4,
            "spanGaps": False, "borderWidth": 1.2,
            "fill": False,
        })
    # 加权平均线：黑色实线 + 白心黑框标记；未跑完天段由前端 partialFrom 转成虚线
    wdata = []
    for n in range(1, RETENTION_DAYS + 1):
        retained = 0
        total = 0
        for c in cohorts:
            if c["retention"][n] is not None:
                retained += c["retention"][n] / 100 * c["activations"]
                total += c["activations"]
        wdata.append(round(retained / total * 100, 2) if total else None)
    # 刻度从下标 thr 起为未跑完（留存档 n 从 1 起，完整 iff n < npd）
    npd = newest_partial_day(cohorts)
    thr = (npd - 1) if npd is not None else None
    pbg = ["#1f2937" if (thr is None or i < thr) else "#ffffff" for i in range(len(wdata))]
    datasets.append({
        "label": "加权",
        "data": wdata,
        "borderColor": "#1f2937",
        "backgroundColor": "#1f2937",
        "borderDash": [6, 4],
        "tension": 0.35, "pointRadius": 5, "spanGaps": False, "borderWidth": 3,
        "pointStyle": "rectRot",
        "pointBackgroundColor": pbg,
        "pointBorderColor": "#1f2937",
        "pointBorderWidth": 2,
        "order": 1,
    })
    return {
        "id": canvas_id, "title": title, "suffix": "%", "decimals": 1,
        "labels": labels,
        "datasets": datasets,
    }


RET_MILESTONES = [("次留", 1), ("三留", 2), ("四留", 3), ("七留", 6), ("十四留", 13), ("三十留", 29)]

def build_payer_section():
    """付费用户留存与衰减卡 + 留存走势图（行业标准里程碑，数据源 af_payer_cohort 原始事件）
    规则：衰减目标档未完整过完今天 → 不展示（不出现 100%）；留存当天未跑完用灰字。
    返回 (section_html, chart_def)"""
    import os
    from datetime import date as _d, timedelta
    pj = os.path.join(os.path.dirname(os.path.abspath(__file__)), "payer_cohort.json")
    if not os.path.exists(pj):
        return "", None
    data = json.load(open(pj, encoding="utf-8"))
    rows = data["rows"]
    today = REPORT_DATE.strftime("%Y-%m-%d")

    def target(cohort_date, off):
        yy, mm, dd = map(int, cohort_date.split("-"))
        return (_d(yy, mm, dd) + timedelta(days=off)).isoformat()

    def pct(v, partial=False):
        if v is None:
            return "<td>—</td>"
        cls = "number partial-soft" if partial else "number"
        return f"<td class='{cls}'>{v*100:.1f}%</td>"

    newest = rows[-1]["date"] if rows else None

    # ── 留存表 ──
    thead = "<tr><th>买量日</th>" + "".join(f"<th>{n}</th>" for n, _ in RET_MILESTONES) + "</tr>"
    body = ""
    for r in rows:
        tds = f"<td class='date'>{r['date']}</td>"
        for name, off in RET_MILESTONES:
            tds += pct(r["ret"].get(name), target(r["date"], off) == today)
        body += f"<tr>{tds}</tr>"
    wtd = ""
    for name, off in RET_MILESTONES:
        num = sum(r["ret"][name] * r["payers"] for r in rows if r["ret"].get(name) is not None)
        den = sum(r["payers"] for r in rows if r["ret"].get(name) is not None)
        v = num / den if den else None
        incomplete = v is not None and newest and target(newest, off) >= today
        wtd += pct(v, False).replace("class='number'", "class='number w-partial'" if incomplete else "class='number'") \
            if v is not None else "<td>—</td>"
    body += f"<tr style='background:#f8f9fa;font-weight:700'><td>加权</td>{wtd}</tr>"

    # ── 衰减表（行业阶梯：次留→三留→七留→十四留→三十留；目标档未过完 → —） ──
    LADDER = [m for m in RET_MILESTONES if m[0] != "四留"]
    pairs = list(zip(LADDER, LADDER[1:]))
    dthead = "<tr><th>买量日</th>" + "".join(f"<th>{a}→{b}</th>" for (a, _), (b, _) in pairs) + "</tr>"
    dbody = ""
    for r in rows:
        tds = f"<td class='date'>{r['date']}</td>"
        for (a, _), (b, offb) in pairs:
            if target(r["date"], offb) >= today:
                tds += "<td>—</td>"
                continue
            ra, rb = r["ret"].get(a), r["ret"].get(b)
            d = (ra - rb) / ra if (ra and rb is not None and ra > 0) else None
            tds += pct(d) if d is not None else "<td>—</td>"
        dbody += f"<tr>{tds}</tr>"
    wdtd = ""
    for (a, offa), (b, offb) in pairs:
        ra_n = sum(r["ret"][a] * r["payers"] for r in rows
                   if r["ret"].get(a) is not None and r["ret"].get(b) is not None and target(r["date"], offb) < today)
        rb_n = sum(r["ret"][b] * r["payers"] for r in rows
                   if r["ret"].get(a) is not None and r["ret"].get(b) is not None and target(r["date"], offb) < today)
        den = sum(r["payers"] for r in rows
                  if r["ret"].get(a) is not None and r["ret"].get(b) is not None and target(r["date"], offb) < today)
        d = (ra_n - rb_n) / ra_n if (den and ra_n) else None
        incomplete = d is not None and newest and target(newest, offb) >= today
        wdtd += pct(d, False).replace("class='number'", "class='number w-partial'" if incomplete else "class='number'") \
            if d is not None else "<td>—</td>"
    dbody += f"<tr style='background:#f8f9fa;font-weight:700'><td>加权</td>{wdtd}</tr>"

    section = f"""
    <div class="section">
        <h2 class="section-title">💎 付费用户留存与衰减</h2>
        <div class="ret-grid">
            <div>
                <div class="sub-title">付费用户留存（里程碑）</div>
                <table><thead>{thead}</thead><tbody>{body}</tbody></table>
            </div>
            <div>
                <div class="sub-title">留存衰减率（行业里程碑对比）</div>
                <table><thead>{dthead}</thead><tbody>{dbody}</tbody></table>
            </div>
        </div>
    </div>"""

    # ── 留存走势图（里程碑口径；加权贵黑：实心=最新买量日该档已跑完） ──
    colors = ["#667eea", "#10b981", "#f59e0b", "#ef4444", "#8b5cf6", "#ec4899", "#14b8a6"]
    datasets = []
    for i, r in enumerate(rows):
        datasets.append({
            "label": r["date"],
            "data": [r["ret"].get(n) * 100 if r["ret"].get(n) is not None else None for n, _ in RET_MILESTONES],
            "borderColor": colors[i % len(colors)],
            "backgroundColor": "transparent",
            "tension": 0.35, "pointRadius": 0, "pointHoverRadius": 4,
            "spanGaps": False, "borderWidth": 1.2, "fill": False,
        })
    wdata = []
    for n, off in RET_MILESTONES:
        num = sum(r["ret"][n] * r["payers"] for r in rows if r["ret"].get(n) is not None)
        den = sum(r["payers"] for r in rows if r["ret"].get(n) is not None)
        wdata.append(round(num / den * 100, 2) if den else None)
    pbg = ["#1f2937" if (newest and target(newest, off) < today) else "#ffffff" for _, off in RET_MILESTONES]
    datasets.append({
        "label": "加权", "data": wdata,
        "borderColor": "#1f2937", "backgroundColor": "#1f2937",
        "borderDash": [6, 4],
        "tension": 0.35, "pointRadius": 5, "spanGaps": False, "borderWidth": 3,
        "pointStyle": "rectRot",
        "pointBackgroundColor": pbg, "pointBorderColor": "#1f2937", "pointBorderWidth": 2,
        "order": 1,
    })
    chart = {"id": "retChart", "title": "付费用户留存", "suffix": "%", "decimals": 1,
             "labels": [n for n, _ in RET_MILESTONES], "datasets": datasets}
    return section, chart


def weighted_series(cs, key):
    """按计划的加权序列（与 table_rows 内加权逻辑一致）"""
    out = []
    for n in range(SHOW_DAYS):
        val = 0.0
        div = 0.0
        has = False
        for c in cs:
            if n < len(c[key]) and c[key][n] is not None:
                if key == "ltv":
                    val += c["recharge"][n]; div += c["activations"]
                elif key == "roi":
                    val += c["recharge"][n] + c["adRevenue"][n]; div += c["cost"]
                else:
                    val += c["recharge"][n]; div += c["recharge"][0]
                has = True
        if not has or not div:
            out.append(None)
        elif key == "roi":
            out.append(round(val / div * 100, 2))
        else:
            out.append(round(val / div, 3 if key == "ltv" else 2))
    return out


def metric_rows_by_plan(date_map, plans):
    """核心指标：消耗/激活/注册/激活成本/付费设备/付费率/付费收入/广告收入/总收入/ROI"""
    dates = sorted(date_map)
    rows = []
    def roi_cell(v):
        if v is None:
            return "<td>—</td>"
        cls = "positive" if v >= 100 else ("warning" if v >= 60 else "negative")
        return f"<td class='number {cls}'>{v:.2f}%</td>"
    for d in dates:
        first = True
        for pname, _ in plans:
            c = date_map[d].get(pname)
            if c is None:
                tds = "".join("<td>—</td>" for _ in range(10))
            else:
                cpa = c["cost"] / c["activations"] if c["activations"] else 0
                tds = (
                    f"<td class='number'>{c['cost']:,.2f}</td>"
                    f"<td class='number'>{c['activations']}</td>"
                    f"<td class='number'>{c['registrations']}</td>"
                    f"<td class='number'>{cpa:.2f}</td>"
                    f"<td class='number'>{c['paidDevices']}</td>"
                    f"<td class='number'>{c['paidRate']:.2f}%</td>"
                    f"<td class='number'>{latest(c['recharge']):,.2f}</td>"
                    f"<td class='number'>{latest(c['adRevenue']):,.2f}</td>"
                    f"<td class='number' style='font-weight:700'>{latest(c['recharge']) + latest(c['adRevenue']):,.2f}</td>"
                    + roi_cell(latest(c["roi"]))
                )
            date_td = f"<td class='date' rowspan='{len(plans)}' style='vertical-align:middle'>{d}</td>" if first else ""
            rows.append(f"<tr>{date_td}<td><span class='plan-tag {pname}'>{pname}</span></td>{tds}</tr>")
            first = False
    # 各计划总计
    for pname, cs in plans:
        tc = sum(c["cost"] for c in cs)
        ta = sum(c["activations"] for c in cs)
        tg = sum(c["registrations"] for c in cs)
        tp = sum(c["paidDevices"] for c in cs)
        lr = sum(latest(c["recharge"]) or 0 for c in cs)
        la = sum(latest(c["adRevenue"]) or 0 for c in cs)
        wroi = (lr + la) / tc * 100 if tc else None
        tds = (
            f"<td class='number'>{tc:,.2f}</td><td class='number'>{ta:,}</td>"
            f"<td class='number'>{tg:,}</td><td class='number'>{tc / ta:.2f}</td>"
            f"<td class='number'>{tp:,}</td><td class='number'>{tp / ta * 100:.2f}%</td>"
            f"<td class='number'>{lr:,.2f}</td><td class='number'>{la:,.2f}</td>"
            f"<td class='number' style='font-weight:700'>{lr + la:,.2f}</td>"
            + roi_cell(wroi)
        )
        rows.append(f"<tr style='background:#f8f9fa;font-weight:700'><td>总计</td><td><span class='plan-tag {pname}'>{pname}</span></td>{tds}</tr>")
    return "\n".join(rows)


def build_dashboard(total_cs, install_cs, purchase_cs):
    day_heads = "".join(f"<th>day{i}</th>" for i in range(SHOW_DAYS))
    plans = [("Purchase", purchase_cs), ("Install", install_cs), ("总计", total_cs)]
    # date_map: MM-DD -> {plan: cohort}
    date_map = {}
    all_dates = sorted({c["date"] for _, cs in plans for c in cs})
    for d in all_dates:
        date_map[d] = {}
    for pname, cs in plans:
        for c in cs:
            date_map[c["date"]][pname] = c

    # 走势图表（留存图在 build() 里由 payer_cohort 里程碑口径生成后追加）
    charts = [
        chart_cfg("ltvChart", "付费LTV（USD）", total_cs, "ltv", ""),
        chart_cfg("multChart", "付费LTV倍率", total_cs, "multiple", ""),
    ]
    # ROI 对比图：三条加权线
    roi_datasets = []
    roi_colors = {"Purchase": "#667eea", "Install": "#10b981", "总计": "#f59e0b"}
    for pname, cs in plans:
        npd = newest_partial_day(cs)
        wser = weighted_series(cs, "roi")
        pbg = ["#ffffff" if (npd is not None and i >= npd) else roi_colors[pname]
               for i in range(len(wser))]
        roi_datasets.append({
            "label": pname, "data": wser,
            "borderColor": roi_colors[pname], "backgroundColor": roi_colors[pname],
            "borderDash": [6, 4],
            "pointBackgroundColor": pbg, "pointBorderColor": roi_colors[pname],
            "pointBorderWidth": 2, "pointStyle": "rectRot",
            "tension": 0.35, "pointRadius": 4, "spanGaps": False, "borderWidth": 2.5,
        })
    charts.append({"id": "roiCmpChart", "title": "ROI 对比（Purchase / Install / 总计，加权）", "suffix": "%", "decimals": 0,
                   "labels": [f"day{i}" for i in range(SHOW_DAYS)], "datasets": roi_datasets})

    sections = f"""
        <div class="section">
            <h2 class="section-title">📈 核心走势</h2>
            <div class="charts-grid">
                <div class="chart-container"><canvas id="ltvChart"></canvas></div>
                <div class="chart-container"><canvas id="multChart"></canvas></div>
                <div class="chart-container"><canvas id="roiCmpChart"></canvas></div>
                <div class="chart-container"><canvas id="retChart"></canvas></div>
            </div>
        </div>
        <div class="section">
            <h2 class="section-title">💰 付费LTV（USD）</h2>
            <table><thead><tr><th>买量日</th>{day_heads}</tr></thead>
            <tbody>{table_rows(total_cs, "ltv", lambda v: f"{v:.3f}")}</tbody></table>
        </div>
        <div class="section">
            <h2 class="section-title">📊 付费LTV 倍率</h2>
            <table><thead><tr><th>买量日</th>{day_heads}</tr></thead>
            <tbody>{table_rows(total_cs, "multiple", lambda v: f"{v:.2f}")}</tbody></table>
        </div>
        <div class="section">
            <h2 class="section-title">🎯 ROI 进度（充值+广告收入 ÷ 消耗，总计）</h2>
            <table><thead><tr><th>买量日</th>{day_heads}</tr></thead>
            <tbody>{table_rows(total_cs, "roi", lambda v: f"{v:.2f}%",
                               lambda v: "positive" if v >= 100 else ("warning" if v >= 50 else "negative"))}</tbody></table>
        </div>
        %PAYER%
        <div class="section">
            <h2 class="section-title">📋 买量核心指标</h2>
            <table class="mkt"><thead>
                <tr>
                    <th rowspan="2">买量日</th><th rowspan="2">计划</th>
                    <th colspan="4" class="grp-g">规模与成本</th>
                    <th colspan="3" class="grp-g">付费表现</th>
                    <th colspan="3" class="grp-g">收入回收</th>
                </tr>
                <tr>
                    <th>消耗</th><th>AF激活</th><th>AF注册</th><th>激活成本</th>
                    <th>付费设备数</th><th>付费率</th><th>付费收入</th>
                    <th>广告收入</th><th>总收入</th><th>ROI</th>
                </tr>
            </thead>
            <tbody>{metric_rows_by_plan(date_map, plans)}</tbody></table>
        </div>
    """
    return sections, charts


def build():
    total_cohorts, install_cohorts, purchase_cohorts = compute_cohorts_raw()

    views = [
        {"name": "Purchase计划", "cohorts": purchase_cohorts},
        {"name": "Install计划", "cohorts": install_cohorts},
        {"name": "总计", "cohorts": total_cohorts},
    ]

    data_json = json.dumps(views, ensure_ascii=False)

    dash_sections, charts = build_dashboard(total_cohorts, install_cohorts, purchase_cohorts)
    payer_html, payer_chart = build_payer_section()
    sections = dash_sections.replace("%PAYER%", payer_html)
    if payer_chart:
        charts.append(payer_chart)

    charts_js = ",".join(json.dumps(c, ensure_ascii=False) for c in charts)

    html = TEMPLATE
    html = html.replace("%DATA%", data_json)
    html = html.replace("%SECTIONS%", sections)
    html = html.replace("%CHARTS%", charts_js)
    html = html.replace("%SUMMARY_CARDS%", summary_cards(views))
    html = html.replace("%REPORT_DATE%", REPORT_DATE.strftime("%Y-%m-%d"))

    with open(OUT_HTML, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"已生成 {OUT_HTML}")


TEMPLATE = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>千倍日报 - 付费LTV/ROI（12月测试）</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,'Helvetica Neue',Arial,sans-serif;background:linear-gradient(135deg,#667eea 0%,#764ba2 100%);min-height:100vh;padding:20px}
.container{max-width:1400px;margin:0 auto}
.header{text-align:center;color:#fff;padding:28px 0 18px}
.header h1{font-size:2.1rem;font-weight:700;text-shadow:2px 2px 4px rgba(0,0,0,.2);margin-bottom:6px}
.header p{font-size:.95rem;opacity:.9}
.tabs{display:flex;justify-content:center;gap:12px;margin:22px 0;flex-wrap:wrap}
.tab-btn{padding:11px 26px;border:none;border-radius:30px;font-size:1rem;font-weight:600;cursor:pointer;background:rgba(255,255,255,.25);color:#fff;transition:all .25s}
.tab-btn:hover{background:rgba(255,255,255,.4)}
.tab-btn.active{background:#fff;color:#667eea;box-shadow:0 4px 15px rgba(0,0,0,.2)}
.summary-cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:14px;margin-bottom:22px}
.card{background:#fff;border-radius:14px;padding:17px;box-shadow:0 8px 30px rgba(0,0,0,.1);transition:transform .3s}
.card:hover{transform:translateY(-4px)}
.card-label{font-size:.8rem;color:#666;margin-bottom:5px}
.card-label small{color:#94a3b8;font-weight:400}
.card-value{font-size:1.45rem;font-weight:700;color:#333}
.card-sub{font-size:.7rem;color:#666;margin-top:4px;font-family:'SF Mono',Monaco,'Courier New',monospace;white-space:nowrap}
.card-sub span{margin:0 5px}
.section{background:#fff;border-radius:14px;padding:20px;margin-bottom:22px;box-shadow:0 8px 30px rgba(0,0,0,.1);overflow-x:auto}
.section-title{font-size:1.1rem;font-weight:600;color:#333;margin-bottom:14px;padding-bottom:9px;border-bottom:2px solid #f0f0f0}
table{width:100%;border-collapse:collapse;min-width:680px}
th,td{padding:9px 11px;text-align:right;border-bottom:1px solid #f0f0f0;white-space:nowrap}
th:first-child,td:first-child{text-align:left}
th{background:#f8f9fa;font-weight:600;color:#555;font-size:.78rem}
tr:hover td{background:#f8f9fa}
td{color:#333}
.number{font-family:'SF Mono',Monaco,'Courier New',monospace;font-weight:500}
td.positive,td.warning,td.negative{font-weight:600}
td.positive{color:#10b981}td.warning{color:#f59e0b}td.negative{color:#ef4444}
td.partial{background:#fff7ed;border-bottom:2px dashed #fdba74}
td.w-partial{border-bottom:2px dashed #9ca3af !important}
.date{font-weight:600;color:#333}
.test-context{text-align:center;color:rgba(255,255,255,.92);margin-bottom:16px;font-size:.93rem}
.test-context b{color:#fff}
.metric-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:13px;margin-bottom:22px}
.metric-card{background:#fff;border-radius:14px;padding:17px;box-shadow:0 8px 30px rgba(0,0,0,.1);display:flex;flex-direction:column}
.metric-title{font-size:.9rem;font-weight:700;color:#333;margin-bottom:10px;padding-bottom:7px;border-bottom:2px solid #f0f0f0}
.metric-rows{flex:1}
.mrow{display:flex;justify-content:space-between;padding:5px 0;font-size:.88rem;color:#555}
.mrow b{font-family:'SF Mono',Monaco,'Courier New',monospace;color:#333;font-weight:600}
.metric-total{display:flex;justify-content:space-between;padding:7px 0;margin-top:7px;border-top:1px dashed #e2e8f0;font-size:.86rem;color:#667eea;font-weight:700}
.metric-total b{font-family:'SF Mono',Monaco,'Courier New',monospace}
.metric-unit{font-size:.72rem;color:#94a3b8;margin-top:3px}
.charts-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:18px}
@media(max-width:900px){.charts-grid{grid-template-columns:1fr}}
.chart-container{position:relative;height:300px}
.retention-chart{height:360px;margin-bottom:10px}
td.partial-soft{background:transparent;border-bottom:1px solid #f0f0f0;color:#b6bfca !important}
.spinner{display:inline-block;width:13px;height:13px;border:2px solid #c3ccd9;border-top-color:#667eea;border-radius:50%;animation:spin 1s linear infinite;vertical-align:-2px}
@keyframes spin{to{transform:rotate(360deg)}}
.checkpop{display:inline-block;color:#10b981;font-weight:700;animation:pop .45s ease-out}
@keyframes pop{0%{transform:scale(.2);opacity:0}70%{transform:scale(1.25)}100%{transform:scale(1);opacity:1}}
.plan-tag{display:inline-block;padding:2px 10px;border-radius:12px;font-size:.75rem;font-weight:700;color:#fff;background:#64748b}
.plan-tag.Purchase,.plan-tag.Purchase:hover{background:#667eea}
.plan-tag.Install,.plan-tag.Install:hover{background:#10b981}
.plan-tag.总计,.plan-tag.总计:hover{background:#f59e0b}
.ret-grid{display:grid;grid-template-columns:minmax(0,1.15fr) minmax(0,1fr);gap:20px;align-items:start}
@media(max-width:1000px){.ret-grid{grid-template-columns:1fr}}
.mkt th.grp-g{background:#eef1f6;color:#667eea;text-align:center;font-size:.74rem;letter-spacing:.5px;padding:6px 4px;border-bottom:1px solid #dfe5ee}
.sub-title{font-size:.92rem;font-weight:600;color:#555;margin:4px 0 8px}
.note{background:#fffbeb;border-left:4px solid #f59e0b;border-radius:8px;padding:12px 14px;margin-bottom:22px;font-size:.88rem;color:#666;line-height:1.6}
.explain{background:#f8f9fa;border-radius:10px;padding:14px 18px;font-size:.88rem;color:#666;line-height:1.7}
.explain ul{margin-left:18px}
.update-time{text-align:center;color:rgba(255,255,255,.8);padding:14px;font-size:.83rem}
.nav-link{display:inline-block;margin-top:10px;padding:8px 18px;background:#fff;color:#667eea;border-radius:20px;text-decoration:none;font-weight:600;box-shadow:0 4px 15px rgba(0,0,0,.2);transition:transform .2s}
.nav-link:hover{transform:translateY(-2px)}
@media(max-width:768px){.header h1{font-size:1.5rem}.charts-grid{grid-template-columns:1fr}}
</style>
</head>
<body>
<div class="container">
    <div class="header">
        <h1>📊 千倍日报 · 付费LTV / ROI</h1>
        <p>12月测试（12/07-12/13）· 空心点 = 该天数据尚未跑完</p>
        <a class="nav-link" href="materials.html">📁 素材分析报表 →</a>
        <button class="nav-link" id="refreshBtn" style="border:none;cursor:pointer;margin-left:10px;font-size:.9rem" title="从 AF 拉取最新数据并重新部署">🔄 刷新数据</button>
    </div>

    %SUMMARY_CARDS%

    %SECTIONS%

    <div class="note">
        💡 <b>空心圆点/黄色底格</b> = 该买量日最新有数的一天，数据尚未跑完；<b>加权线为虚线连接：●实心黑块=该档已跑完，□空心黑框=该档未跑完，加权行虚线底格同理</b>（以最新买量日为准）。<br>
        <b>数据来源</b>：FB广告后台数据（消耗、购物）、af留存（激活/留存）、af注册（注册）、af充值（内购充值）、广告回收（广告收入）、af付费设备数。<br>
        <b>总计</b> = Install + Purchase + 其他来源（含自然量）；因此总激活/注册会大于 Install + Purchase 之和。<br>
        <b>付费LTV</b> = 累计充值 ÷ AF激活量；<b>ROI</b> =（充值+广告收入）÷ 消耗；<b>付费率</b> = 付费设备数 ÷ AF激活量。
    </div>

    <div class="section">
        <h2 class="section-title">📖 口径</h2>
        <div class="explain">
            <ul>
                <li><b>付费LTVn</b> = dayN累计充值 ÷ AF激活量（USD/人）。</li>
                <li><b>ROIn</b> = (dayN累计充值 + dayN累计广告收入) ÷ 消耗。</li>
                <li><b>倍率n</b> = 付费LTVn ÷ 付费LTV0，day0 恒为 1.00。</li>
                <li><b>加权</b>：付费LTV/倍率 以 AF激活量 加权；ROI 以 消耗 加权。</li>
                <li><b>付费率</b> = 付费设备数 ÷ AF激活量。</li>
                <li><b>广告激活成本</b> = 消耗 ÷ AF激活量。</li>
                <li><b>付费用户留存与衰减</b>：不分 Install/Purchase 计划。付费用户 = 该买量日 cohort 中累计内购 ≥1 次的设备；次留 = 买量次日仍有任意应用内事件的付费用户占比；折损率 = 相邻两档留存之差 ÷ 前一档。数据来源：AF Pull API 原始事件（UTC）。</li>

            </ul>
        </div>
    </div>
    <div class="update-time">数据截止：%REPORT_DATE% · 来源：千倍日报.xlsx · 更新后 Ctrl+F5 强刷</div>
</div>
<script>
const VIEWS = %DATA%;
const CHART_DEFS = [%CHARTS%];
const chartInstances = [];

// ── 刷新数据：公网隧道入口（本站同步）优先，本机服务兜底 ──
const LOCAL_EP = "http://127.0.0.1:8851";
let ACTIVE_EP = null;
async function detectEP(){
    // 1) 本站同步的公网入口（任意电脑可点）
    try{
        const j = await (await fetch('refresh_endpoint.json', {cache:"no-store"})).json();
        if (j && j.endpoint){
            const r = await fetch(j.endpoint + "/status", {cache:"no-store"});
            if (r.ok) return j.endpoint;
        }
    }catch(e){}
    // 2) 本机服务兜底
    try{
        const r = await fetch(LOCAL_EP + "/status", {cache:"no-store"});
        if (r.ok) return LOCAL_EP;
    }catch(e){}
    return null;
}
function refreshDone(s){
    const btn = document.getElementById('refreshBtn');
    if (s === 'done'){
        btn.innerHTML = '<span class="checkpop">✔</span> 刷新完成';
        setTimeout(()=>location.reload(), 90000);   // 等 GitHub CDN 刷新后自动重载
    } else {
        btn.innerHTML = '⚠️ 刷新出错';
    }
    setTimeout(()=>{btn.innerHTML='🔄 刷新数据'; btn.disabled=false;}, 6000);
}
async function doRefresh(){
    const btn = document.getElementById('refreshBtn');
    btn.disabled = true;
    btn.innerHTML = '<span class="spinner"></span> 刷新中…';
    if (!ACTIVE_EP) ACTIVE_EP = await detectEP();
    if (!ACTIVE_EP){
        btn.innerHTML = '🔄 刷新服务未启动';
        btn.title = '云端入口未配置，且本机服务未运行';
        btn.disabled = false;
        setTimeout(()=>{btn.innerHTML='🔄 刷新数据'; btn.title='从 AF 拉取最新数据并重新部署';}, 4000);
        return;
    }
    // 触发刷新：网络抖动重试一次；409=别人正在刷，转为跟跑等待
    let started = false, busy = false;
    for (let attempt = 0; attempt < 2 && !started && !busy; attempt++){
        try{
            const r = await fetch(ACTIVE_EP + "/refresh", {method:"POST"});
            if (r.status === 409) busy = true;
            else if (r.ok) started = true;
            else await new Promise(res=>setTimeout(res,1500));
        }catch(e){ await new Promise(res=>setTimeout(res,1500)); }
    }
    if (!started && !busy){
        btn.innerHTML = '🔄 刷新失败（网络不通）';
        btn.disabled = false;
        setTimeout(()=>{btn.innerHTML='🔄 刷新数据';}, 3000);
        return;
    }
    const t0 = Date.now();
    let netFails = 0;
    const poll = setInterval(async ()=>{
        try{
            const s = await (await fetch(ACTIVE_EP + "/status", {cache:"no-store"})).json();
            netFails = 0;
            if (s.state === 'running') return;                    // 继续等
            if (s.state === 'error'){ clearInterval(poll); refreshDone('error'); return; }
            if (s.state === 'done'){
                // 只认本趟的 done（别人点的旧结果不弹完成）
                const fresh = !s.started_ts || (s.started_ts * 1000 >= t0 - 15000) || busy;
                if (fresh){ clearInterval(poll); refreshDone('done'); }
                return;
            }
        }catch(e){
            netFails++;
            if (netFails >= 8){ clearInterval(poll);
                btn.innerHTML = '🔄 刷新中断（连接丢失）'; btn.disabled = false;
                setTimeout(()=>{btn.innerHTML='🔄 刷新数据';}, 4000);
            }
        }
        if (Date.now() - t0 > 15*60*1000){ clearInterval(poll); refreshDone('done'); }
    }, 4000);
}
document.getElementById('refreshBtn').addEventListener('click', doRefresh);
// 打开页面时若已有刷新在跑，直接显示转圈
detectEP().then(ep=>{ACTIVE_EP=ep;
    if (ep) fetch(ep + "/status", {cache:"no-store"}).then(r=>r.json()).then(s=>{
        const btn = document.getElementById('refreshBtn');
        if (s.state === 'running'){ btn.disabled = true; btn.innerHTML = '<span class="spinner"></span> 刷新中…'; }
    }).catch(()=>{});
});

CHART_DEFS.forEach(def=>{
    chartInstances.push(new Chart(document.getElementById(def.id), {
        type:'line',
        data:{labels:def.labels, datasets:def.datasets},
        options:{
            responsive:true, maintainAspectRatio:false,
            plugins:{
                title:{display:true, text:def.title, font:{size:15}},
                tooltip:{callbacks:{label:(ctx)=>ctx.dataset.label+': '+(ctx.parsed.y===null?'—':ctx.parsed.y+def.suffix)}}
            },
            scales:{
                y:{beginAtZero:true, grid:{color:'rgba(0,0,0,.05)'}, ticks:{callback:v=>Number(v).toFixed(def.decimals)+def.suffix}},
                x:{grid:{display:false}}
            }
        }
    }));
});
</script>
</body>
</html>"""

if __name__ == "__main__":
    build()
