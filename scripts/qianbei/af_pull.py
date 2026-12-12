# 从 AF 拉取主报表数据 —— 走 MCP 看板口径（analytics_fetch_aggregated_data），与 Excel 看板导出口径一致
# 输出 af_data.json，结构对齐 build.py：
#   {date: {beh: {cost:0(Excel叠加), activations, registrations, purchases:0, paid_devices,
#                 recharge:[day0..day7累计], ad_revenue:[day0..day7累计], retention_users:{n:[retained,payers]}}}}
# cohort 时区 UTC（与看板/Excel 一致）；仅 Facebook Ads（与消耗同源）；beh 按 Campaign 名分类。
# retention_users（付费用户口径）由 af_payer_cohort.py 提供；本脚本优先从 payer_cohort.json 取，否则 carry-over 旧文件。
import urllib.request, json, os, re, time, threading
from datetime import date

BASE = os.path.dirname(os.path.abspath(__file__))

def _secret_file(name):
    return os.path.join(BASE, name)

TOKEN = os.environ.get("AF_MCP_TOKEN") or open(_secret_file("af_mcp_token.txt"), encoding="utf-8").read().strip()
APP = "com.prismacloud.momo.tc"
START = "2026-12-07"
END = date.today().isoformat()
SHOW_DAYS = 8
OUT = os.path.join(BASE, "af_data.json")
URL = "https://mcp.appsflyer.com/auth/mcp"


def rpc(method, params=None):
    payload = {"jsonrpc": "2.0", "method": method, "id": "afpull"}
    if params is not None:
        payload["params"] = params
    req = urllib.request.Request(URL, data=json.dumps(payload).encode(), method="POST",
        headers={"Authorization": f"Bearer {TOKEN}", "Content-Type": "application/json",
                 "Accept": "application/json, text/event-stream"})
    with urllib.request.urlopen(req, timeout=180) as r:
        ct = r.headers.get("Content-Type", "")
        body = r.read().decode()
    if "text/event-stream" in ct:
        body = [l[5:] for l in body.splitlines() if l.startswith("data:")][-1]
    return json.loads(body)


def fetch(query):
    r = rpc("tools/call", {"name": "analytics_fetch_aggregated_data", "arguments": {"query": query}})
    txt = "\n".join(c.get("text", "") for c in r.get("result", {}).get("content", []))
    if "## Data:" not in txt:
        raise RuntimeError("MCP 返回异常: " + txt[:300])
    block = txt.split("## Data:")[1].split(";")[0].strip()
    lines = [l for l in block.splitlines() if l.strip()]
    header = [h.strip() for h in lines[0].split(",")]
    out = []
    for ln in lines[1:]:
        cells = ln.split(",")
        if len(cells) == len(header):
            out.append(dict(zip(header, cells)))
    return header, out


def classify(campaign):
    s = str(campaign or "").lower()
    if "purchase" in s:
        return "purchase"
    if "install" in s:
        return "install"
    return "other"


def num(v, default=0.0):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def try_raw_ad_revenue():
    """按 af_ad_impression 事件逐笔汇总广告收入：**按天分布的累计曲线**
    返回 {cohort: [day0..day7 累计收入]}（event_day - install_day = n，累计到 n）。
    优先读 af_cache/ 的按天缓存 CSV（避开原始 API 限流），缺天再回退 carryover/None。"""
    import csv, io
    from datetime import date as _d
    per = {}   # coh -> [8]
    cache_dir = os.path.join(BASE, "af_cache")
    have_days = set()
    if os.path.isdir(cache_dir):
        for fn in os.listdir(cache_dir):
            m = re.match(r"in_app_events_report_(\d{4}-\d{2}-\d{2})\.csv$", fn)
            if not m:
                continue
            ev_day = m.group(1)
            if not (START <= ev_day <= END):
                continue
            have_days.add(ev_day)
            yy, mm, dd = map(int, ev_day.split("-"))
            ev_date = _d(yy, mm, dd)
            with open(os.path.join(cache_dir, fn), encoding="utf-8-sig", newline="") as f:
                for r in csv.DictReader(f):
                    if r.get("Event Name") != "af_ad_impression":
                        continue
                    coh = (r.get("Install Time") or "")[:10]
                    if not coh or not (START <= coh <= END):
                        continue
                    try:
                        val = json.loads(r.get("Event Value") or "{}")
                        rev = float(val.get("eventRevenue") or 0)
                    except (ValueError, json.JSONDecodeError):
                        rev = 0.0
                    cy, cm, cd = map(int, coh.split("-"))
                    n = (ev_date - _d(cy, cm, cd)).days
                    if 0 <= n < SHOW_DAYS and rev:
                        per.setdefault(coh, [0.0] * SHOW_DAYS)[n] += rev
    if not have_days:
        return None
    # 单日累计 → 累计曲线
    out = {}
    for coh, days in per.items():
        acc, cum = 0.0, []
        for v in days:
            acc += v
            cum.append(round(acc, 4))
        out[coh] = cum
    return out


def main():
    base_q = {"app_ids": [APP], "start_date": START, "end_date": END,
              "timezone": "UTC", "currency": "USD",
              "groupings": ["Date", "Campaign"],
              "filters": {"Media source": ["Facebook Ads"]}}

    print("MCP 并发拉取 充值/广告收入/注册 ...")
    rev_metrics = [{"metric_name": "Revenue", "period": str(n)} for n in range(SHOW_DAYS)]
    queries = {
        "p": {**base_q, "in_app_event": ["af_purchase"],
              "metrics": rev_metrics + [{"metric_name": "Unique users"}, {"metric_name": "Installs"}]},
        "a": {**base_q, "in_app_event": ["af_ad_impression"], "metrics": rev_metrics},
        "r": {**base_q, "in_app_event": ["af_complete_registration"],
              "metrics": [{"metric_name": "Unique users"}]},
    }
    res, errs = {}, {}
    def job(k, q):
        try:
            res[k] = fetch(q)[1]
        except Exception as e:
            errs[k] = e
    threads = [threading.Thread(target=job, args=(k, q)) for k, q in queries.items()]
    [t.start() for t in threads]
    [t.join() for t in threads]
    if errs:
        raise RuntimeError("MCP 拉取失败: " + "; ".join(f"{k}: {v}" for k, v in errs.items()))
    rows_p, rows_a, rows_r = res["p"], res["a"], res["r"]

    # 广告收入：MCP 看板对该 app 的 af_ad_impression Revenue 恒为 0，改用原始事件逐笔；
    # 原始 API 当日限流时回退 af_ad_carryover.json（次日自动恢复实时）
    ad_from_raw = None
    if not any(num(r.get(f"Revenue days {SHOW_DAYS-1} cumulative appsflyer")) > 0 for r in rows_a):
        print("MCP 广告收入为 0，按原始事件逐笔汇总（af_cache 缓存优先）...")
        ad_from_raw = try_raw_ad_revenue()
        cj = os.path.join(BASE, "af_ad_carryover.json")
        if ad_from_raw is not None:
            # 成功则刷新快照（新格式：{date: [day0..day7 累计]}）
            json.dump({**ad_from_raw, "_note": "af_ad_impression 按天累计曲线，由 af_pull 自动维护"},
                      open(cj, "w", encoding="utf-8"), ensure_ascii=False)
        elif os.path.exists(cj):
            print("无缓存事件，使用 af_ad_carryover.json 快照")
            snap = {k: v for k, v in json.load(open(cj, encoding="utf-8")).items() if not k.startswith("_")}
            ad_from_raw = {k: (v if isinstance(v, list) else [v] * SHOW_DAYS) for k, v in snap.items()}
        else:
            ad_from_raw = {}

    data = {}
    def ensure(d, beh):
        data.setdefault(d, {}).setdefault(beh, {
            "cost": 0.0, "purchases": 0, "activations": 0, "registrations": 0,
            "paid_devices": 0, "recharge": [0.0] * SHOW_DAYS, "ad_revenue": [0.0] * SHOW_DAYS,
            "retention_users": {}})
        return data[d][beh]

    def find(rows, d, camp):
        for r in rows:
            if r.get("Date") == d and r.get("Campaign") == camp:
                return r
        return None

    dates = sorted({r["Date"] for r in rows_p} | {r["Date"] for r in rows_a} | (set(ad_from_raw) if ad_from_raw else set()))
    for d in dates:
        camps = {r["Campaign"] for r in rows_p if r["Date"] == d} | {r["Campaign"] for r in rows_a if r["Date"] == d}
        if not camps and ad_from_raw and d in ad_from_raw:
            camps = {"(广告收入)"}
        for camp in camps:
            beh = classify(camp)
            s = ensure(d, beh)
            rp, ra, rr = find(rows_p, d, camp), find(rows_a, d, camp), find(rows_r, d, camp)
            for n in range(SHOW_DAYS):
                if rp:
                    s["recharge"][n] = round(s["recharge"][n] + num(rp.get(f"Revenue days {n} cumulative appsflyer")), 4)
                if ra:
                    s["ad_revenue"][n] = round(s["ad_revenue"][n] + num(ra.get(f"Revenue days {n} cumulative appsflyer")), 4)
            if rp:
                s["paid_devices"] += int(num(rp.get("Unique users days ltv cumulative appsflyer")))
                s["activations"] += int(num(rp.get("Installs appsflyer")))
            if rr:
                s["registrations"] += int(num(rr.get("Unique users days ltv cumulative appsflyer")))

    # 广告收入兜底：按天累计曲线覆盖（MCP 侧为 0）
    if ad_from_raw:
        for d, curve in ad_from_raw.items():
            if d in data:
                s = ensure(d, "purchase")
                for n in range(SHOW_DAYS):
                    s["ad_revenue"][n] = round(curve[n] if n < len(curve) else curve[-1], 4)

    # 注：付费用户留存不再走 af_data（旧链路有脏数据），留存/衰减统一由 build.py 直接读 payer_cohort.json
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump({"start": START, "end": END, "tz": "UTC", "source": "af_mcp",
                   "note": "看板口径(Facebook Ads, UTC cohort)；retention_users=付费用户口径(af_payer_cohort)",
                   "data": data}, f, ensure_ascii=False)
    print(f"已写 {OUT}")
    tot_r = sum(b["recharge"][-1] for d in data.values() for b in d.values())
    tot_a = sum(b["ad_revenue"][-1] for d in data.values() for b in d.values())
    print(f"合计: 充值 ${tot_r:,.2f}  广告 ${tot_a:,.2f}  总收入 ${tot_r+tot_a:,.2f}")
    for d in dates:
        r = sum(b["recharge"][-1] for b in data[d].values())
        a = sum(b["ad_revenue"][-1] for b in data[d].values())
        act = sum(b["activations"] for b in data[d].values())
        print(f"  {d}: 激活{act} 充值 ${r:,.2f} 广告 ${a:,.2f}")


if __name__ == "__main__":
    main()
