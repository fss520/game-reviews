# 付费用户深度指标：付费用户留存 / 付费用户LTV / LTV倍率 / 留存折损率
# 口径（按需求方定义，2026-12-11）：
#   cohort      = 买量日（UTC，Facebook Ads 非自然安装，Install Time 日期；不分 install/purchase 计划）
#   付费用户     = 该 cohort 内发生过 >=1 次 af_purchase 的设备（截至数据末日）
#   N留         = 买量日后第 N-1 天有任意应用内事件(=上线)的付费用户 ÷ 付费用户
#                 例：12-07 cohort，次留看 12-08，三留看 12-09（与需求方示例一致）
#   付费用户LTVn = 买量日起 n 天内(含) cohort 累计内购收入(USD) ÷ 付费用户；n=0 为买量日当天
#   LTV倍率n     = 付费用户LTVn ÷ 付费用户LTV0
#   留存折损率   = 相邻两档留存之差 ÷ 前一档留存（次留→三留、三留→七留）
# 数据来源：AF Pull API V2（installs_report + in_app_events_report）
import urllib.request, csv, io, json, os, sys
from collections import defaultdict
from datetime import date, timedelta

BASE = os.path.dirname(os.path.abspath(__file__))
TOKEN = os.environ.get("AF_API_TOKEN") or open(os.path.join(BASE, "af_api_token.txt"), encoding="utf-8").read().strip()
APP = "com.prismacloud.momo.tc"
START = "2026-12-07"
END = date.today().isoformat()  # 本机时区（上海）
RET_POINTS = [("1", 1), ("2", 2), ("3", 3), ("7", 6)]  # (标签, 偏移天数)：次留+1 / 三留+2 / 四留+3 / 七留+6（需求方口径：12-07 cohort 次留看 12-08）
CACHE = os.path.join(BASE, "af_cache")
OUT = os.path.join(BASE, "payer_cohort.json")


class _NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *a, **k):
        return None

_OPENER = urllib.request.build_opener(_NoRedirect)


def fetch_csv(url, tries=6):
    """原始 API 经常 302 到 rawdata.appsflyer.com 导出任务，需拦截重定向自己轮询"""
    import time
    last_exc = None
    for _ in range(tries):
        req = urllib.request.Request(url, headers={"Authorization": f"Bearer {TOKEN}", "Accept": "text/csv"})
        try:
            with _OPENER.open(req, timeout=300) as r:
                return r.read().decode("utf-8-sig")
        except urllib.error.HTTPError as e:
            last_exc = e
            if e.code in (301, 302, 303, 307, 308) and e.headers.get("Location"):
                url = e.headers["Location"]
                time.sleep(2)
            else:
                time.sleep(3)
    raise last_exc


def pull(report, frm, to):
    url = (f"https://hq1.appsflyer.com/api/raw-data/export/app/{APP}/{report}/v5"
           f"?from={frm}&to={to}&timezone=UTC")
    return list(csv.DictReader(io.StringIO(fetch_csv(url))))


def load_cached(report, days):
    rows, missing = [], []
    for d in days:
        fp = os.path.join(CACHE, f"{report}_{d}.csv")
        if os.path.exists(fp):
            with open(fp, encoding="utf-8-sig", newline="") as f:
                rows.extend(csv.DictReader(f))
        else:
            missing.append(d)
    return rows, missing


def save_cache(report, rows, date_field):
    os.makedirs(CACHE, exist_ok=True)
    if not rows:
        return
    fieldnames = list(rows[0].keys())
    by_day = defaultdict(list)
    for r in rows:
        by_day[(r.get(date_field) or "")[:10]].append(r)
    for d, rs in by_day.items():
        if not d:
            continue
        fp = os.path.join(CACHE, f"{report}_{d}.csv")
        with open(fp, "w", encoding="utf-8", newline="") as f:
            w = csv.DictWriter(f, fieldnames=fieldnames)
            w.writeheader()
            w.writerows(rs)


def gather(report, date_field):
    """按天缓存 + 增量拉取：只请求缺失的日期，当天(END)每次都强制重拉以补全数据"""
    d0 = date.fromisoformat(START)
    days = [(d0 + timedelta(i)).isoformat() for i in range((date.fromisoformat(END) - d0).days + 1)]
    rows, missing = load_cached(report, days)
    need = sorted(set(missing) | {END})  # END 强制重拉
    if need:
        new = pull(report, need[0], need[-1])
        save_cache(report, new, date_field)
        rows, _ = load_cached(report, days)
    return rows


def main():
    print("装载/拉取 installs（按天缓存，增量）...")
    try:
        installs = gather("installs_report", "Install Time")
        print("装载/拉取 in-app events ...")
        events = gather("in_app_events_report", "Event Time")
    except Exception as e:
        if os.path.exists(OUT):
            print(f"⚠️ 原始 API 暂不可用（{str(e)[:80]}），保留现有 payer_cohort.json，跳过本次更新")
            return
        raise
    print(f"安装 {len(installs)} 行，事件 {len(events)} 行")

    # cohort：FB 买量设备的安装日（UTC）
    cohort_devices = defaultdict(set)          # date -> set(af_id)
    for r in installs:
        if r.get("Media Source") != "Facebook Ads":
            continue
        d = (r.get("Install Time") or "")[:10]
        aid = r.get("AppsFlyer ID", "")
        if d and aid:
            cohort_devices[d].add(aid)

    # 事件索引：按设备归集 事件日集合 / 内购收入（仅统计 cohort 内设备）
    all_devices = set().union(*cohort_devices.values()) if cohort_devices else set()
    active_days = defaultdict(set)             # af_id -> set(date)
    iap_by_dev = defaultdict(lambda: defaultdict(float))  # af_id -> date -> usd
    n_parse_err = 0
    for r in events:
        aid = r.get("AppsFlyer ID", "")
        if aid not in all_devices:
            continue
        d = (r.get("Event Time") or "")[:10]
        if not d:
            continue
        active_days[aid].add(d)
        if r.get("Event Name") == "af_purchase":
            rev = r.get("Event Revenue USD") or ""
            try:
                iap_by_dev[aid][d] += float(rev) if rev else 0.0
            except ValueError:
                n_parse_err += 1
    if n_parse_err:
        print(f"警告: {n_parse_err} 条收入解析失败(按0计)")

    dates = sorted(cohort_devices)
    result = []
    for d in dates:
        devs = cohort_devices[d]
        payers = {a for a in devs if a in iap_by_dev}
        row = {"date": d, "installs": len(devs), "payers": len(payers),
               "payer_rate": (len(payers) / len(devs)) if devs else 0.0}
        # 留存 + LTV（按需求方 N留=+N-1 天）
        ret, ltv = {}, {}
        for label, off in RET_POINTS:
            from datetime import date as _d, timedelta
            yy, mm, dd = map(int, d.split("-"))
            target = (_d(yy, mm, dd) + timedelta(days=off)).isoformat()
            if target > END:
                ret[label] = None
                ltv[label] = None
                continue
            act = sum(1 for a in payers if target in active_days[a])
            ret[label] = (act / len(payers)) if payers else None
            rev = sum(sum(v for dd2, v in iap_by_dev[a].items() if dd2 <= target) for a in payers)
            ltv[label] = (rev / len(payers)) if payers else None
        # LTV0（买量日当天，倍率基准）
        rev0 = sum(iap_by_dev[a].get(d, 0.0) for a in payers)
        ltv0 = (rev0 / len(payers)) if payers else None
        mult = {}
        for label, _ in RET_POINTS:
            if ltv.get(label) is not None and ltv0:
                mult[label] = ltv[label] / ltv0
            else:
                mult[label] = None
        # 留存折损率（相邻档：次留→三留→四留→七留）
        decay = {}
        labels = [l for l, _ in RET_POINTS]
        for a, b in zip(labels, labels[1:]):
            ra, rb = ret.get(a), ret.get(b)
            decay[f"{a}->{b}"] = ((ra - rb) / ra) if (ra and rb is not None) else None
        row.update({"ltv0": ltv0, "ret": ret, "ltv": ltv, "mult": mult, "decay": decay})
        result.append(row)

    payload = {"start": START, "end": END, "generated": "api",
               "note": "cohort=UTC买量日(Facebook Ads)；付费=累计af_purchase；上线=任意应用内事件；N留=买量日后第N-1天",
               "rows": result}
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=1)
    print(f"已写 {OUT}")
    for r in result:
        print(r["date"], "激活", r["installs"], "付费", r["payers"],
              "次留", None if r["ret"]["1"] is None else f"{r['ret']['1']*100:.1f}%",
              "三留", None if r["ret"]["2"] is None else f"{r['ret']['2']*100:.1f}%",
              "LTV0", None if r["ltv0"] is None else f"${r['ltv0']:.2f}",
              "倍率3", None if r["mult"]["3"] is None else f"{r['mult']['3']:.2f}")


if __name__ == "__main__":
    main()
