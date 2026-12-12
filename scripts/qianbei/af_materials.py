# 从 AF（MCP）按广告素材（Ad）拉取窗口期数据：安装 / 购物数 / 购物金额
# 输出 af_materials.json：{generated, tz, window, ads:[{ad, campaign, beh, installs, purchases, revenue}]}
# 说明：花费/展示/点击 AF 拉不到（Meta cost/展示数据未回传），由 build_materials.py 从 千倍素材表.xlsx 保留。
import urllib.request, json, os, re
from datetime import date

BASE = os.path.dirname(os.path.abspath(__file__))
TOKEN = os.environ.get("AF_MCP_TOKEN") or open(os.path.join(BASE, "af_mcp_token.txt"), encoding="utf-8").read().strip()
APP = "com.prismacloud.momo.tc"
START = "2026-12-07"
END = date.today().isoformat()
URL = "https://mcp.appsflyer.com/auth/mcp"
OUT = os.path.join(BASE, "af_materials.json")


def rpc(method, params=None, _id="afmat"):
    payload = {"jsonrpc": "2.0", "method": method, "id": _id}
    if params is not None:
        payload["params"] = params
    req = urllib.request.Request(URL, data=json.dumps(payload).encode(), method="POST",
        headers={"Authorization": f"Bearer {TOKEN}", "Content-Type": "application/json",
                 "Accept": "application/json, text/event-stream"})
    with urllib.request.urlopen(req, timeout=180) as r:
        body = r.read().decode()
    if "data: " in body or "text/event-stream" in r.headers.get("Content-Type", ""):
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
    return out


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


def strip_keyword(ad):
    """AF 广告名（= FB 素材文件名）→ 页面关键词（与素材页历史映射规则一致，逐条对过 media_map）"""
    s = ad
    s = re.sub(r"\.(mp4|mov|jpg|jpeg|png|webp)$", "", s, flags=re.I)   # 1) 扩展名
    s = re.sub(r"-[a-z]{2,4}-\d{8}$", "", s)                          # 2) -jzh-20260812 作者-日期尾
    s = re.sub(r"^千倍(返还|返還)β?-?", "", s)                        # 3) 千倍返还β-
    s = re.sub(r"^弟子冒险-vid\d+-", "", s)                           # 4) 弟子冒险-vidN-
    s = re.sub(r"^(方pic|方IMG|pic|img|vid)\d*-?", "", s, flags=re.I)  # 5) 方pic22- / vid5-
    s = re.sub(r"^(fb|ad|logo)_?(hk_|tw_)?", "", s)                   # 6) fb_hk_ / fb / ad_ / logo_
    s = re.sub(r"^\d+_", "", s)                                       # 7) 01_ / 05_
    s = re.sub(r"_v\d+$", "", s)                                      # 8) _v24
    s = re.sub(r"_\d+$", "", s)                                       # 9) atk_heal_10
    s = s.replace("+", "加").replace("_", " ")
    return s.strip("-_ ") or ad


def main():
    rpc("initialize", {"protocolVersion": "2025-06-18", "capabilities": {},
                        "clientInfo": {"name": "afmat", "version": "1.0"}}, 1)
    rpc("notifications/initialized", None, "n1")
    rows = fetch({
        "app_ids": [APP], "start_date": START, "end_date": END,
        "timezone": "UTC", "currency": "USD",
        "groupings": ["Ad", "Campaign"],
        "filters": {"Media source": ["Facebook Ads"]},
        "in_app_event": ["af_purchase"],
        "metrics": [{"metric_name": "Revenue"}, {"metric_name": "Count"}, {"metric_name": "Installs"}],
    })
    ads = []
    for r in rows:
        ad = r.get("Ad", "")
        if not ad:
            continue
        inst = int(num(r.get("Installs appsflyer")))
        # 「在跑」判定：窗口内有任何安装（消耗以 Excel 为准，AF 不回传 spend）
        ads.append({
            "ad": ad,
            "keyword": strip_keyword(ad),
            "campaign": r.get("Campaign", ""),
            "beh": classify(r.get("Campaign", "")),
            "installs": inst,
            "purchases": int(num(r.get("Count days ltv cumulative appsflyer"))),
            "revenue": round(num(r.get("Revenue days ltv cumulative appsflyer")), 4),
        })
    ads.sort(key=lambda x: -(x["installs"] * 100000 + x["revenue"]))
    payload = {"generated": date.today().isoformat(), "tz": "UTC", "window": [START, END],
               "note": "AF per-Ad: 安装/购物数/购物金额（AF 归因）；花费等 FB 列走 Excel",
               "ads": ads}
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False)
    print(f"已写 {OUT}: {len(ads)} 条素材（AF 在跑）")
    print(f"合计: 安装 {sum(a['installs'] for a in ads)}  购物 {sum(a['purchases'] for a in ads)}  购物金额 ${sum(a['revenue'] for a in ads):,.2f}")


if __name__ == "__main__":
    main()
