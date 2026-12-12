# 素材分析报表生成器 —— 以「现有页面为模板」重建 素材分析报表.html
# 数据：安装/购物数/购物金额 = AF（af_materials.json，实时）；花费/展示/点击/3秒 = Excel 千倍素材表.xlsx（FB）
# 模板策略：以当前 素材分析报表.html 为壳，只重建数据区，CSS/JS/modal/footer 逐字节保留
import json
import os
import re
from datetime import date

BASE = os.path.dirname(os.path.abspath(__file__))
MASTER = os.path.join(BASE, "素材分析报表_模板.html")   # 壳模板（含刷新按钮增量，CSS/JS 逐字节取自原页）
OUT = os.path.join(BASE, "素材分析报表.html")
AF_JSON = os.path.join(BASE, "af_materials.json")
EXCEL = os.path.join(BASE, "千倍素材表.xlsx")
MEDIA_MAP = os.path.join(BASE, "素材媒体", "media_map.json")

COLS = ["花费金额", "购物金额", "购物ROI", "购物数", "购物成本", "展示次数", "点击量", "安装", "转化率",
        "激活成本", "视频达3秒次数", "点击率", "CPM", "APM"]

REFRESH_CSS = """
.refresh-btn{display:inline-block;margin-top:12px;margin-left:10px;padding:8px 18px;background:#fff;color:var(--bg1);border:none;border-radius:20px;font-weight:600;font-size:.9rem;box-shadow:0 4px 12px rgba(0,0,0,.15);cursor:pointer}
.refresh-btn:disabled{opacity:.75;cursor:wait}
.refresh-btn .spinner{display:inline-block;width:13px;height:13px;border:2px solid rgba(102,126,234,.3);border-top-color:#667eea;border-radius:50%;animation:spin .8s linear infinite;vertical-align:-2px;margin-right:6px}
@keyframes spin{to{transform:rotate(360deg)}}
.checkpop{display:inline-block;color:#10b981;font-weight:700;animation:pop .45s ease-out}
@keyframes pop{0%{transform:scale(.2);opacity:0}70%{transform:scale(1.25)}100%{transform:scale(1);opacity:1}}
"""

REFRESH_BTN = '<button class="refresh-btn" id="refreshBtn" title="从 AF 拉取最新素材数据并重新部署">🔄 刷新数据</button>'

REFRESH_JS = """
<script>
// ── 刷新数据：公网隧道入口（本站同步）优先，本机服务兜底 ──
const LOCAL_EP = "http://127.0.0.1:8851";
let ACTIVE_EP = null;
async function detectEP(){
    try{
        const j = await (await fetch('refresh_endpoint.json', {cache:"no-store"})).json();
        if (j && j.endpoint){
            const r = await fetch(j.endpoint + "/status", {cache:"no-store"});
            if (r.ok) return j.endpoint;
        }
    }catch(e){}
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
        setTimeout(()=>location.reload(), 90000);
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
        btn.disabled = false;
        setTimeout(()=>{btn.innerHTML='🔄 刷新数据';}, 4000);
        return;
    }
    let started = false, busy = false;
    for (let attempt = 0; attempt < 2 && !started && !busy; attempt++){
        try{
            const r = await fetch(ACTIVE_EP + "/refresh-materials", {method:"POST"});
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
            if (s.state === 'running') return;
            if (s.state === 'error'){ clearInterval(poll); refreshDone('error'); return; }
            if (s.state === 'done'){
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
        if (Date.now() - t0 > 10*60*1000){ clearInterval(poll); refreshDone('done'); }
    }, 4000);
}
document.getElementById('refreshBtn').addEventListener('click', doRefresh);
detectEP().then(ep=>{ACTIVE_EP=ep;});
</script>
"""


def num(v, default=0.0):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def money(v):
    return f"{v:,.2f}"


def cls_roi(v):
    return "good" if v >= 1 else ("warn" if v >= 0.5 else "bad")


def cls_ctr(v):
    return "good" if v >= 0.03 else ("warn" if v >= 0.015 else "bad")


def cls_conv(v):
    return "good" if v > 0 else "bad"


def cell(display, sort_v=None, cls=""):
    sv = sort_v if sort_v is not None else -1e18
    return f'<td class="{cls}" data-sort="{sv}">{display}</td>'


def load_excel():
    """FB 列：花费/展示/点击/视频3秒，按 (素材名称, 行为)；Ad Set 按素材名。"""
    import pandas as pd
    import warnings
    warnings.filterwarnings("ignore")
    xl = pd.ExcelFile(EXCEL)
    fb = {}
    for sheet in ["视频（正常）", "图片（正常）"]:
        df = xl.parse(sheet)
        for _, r in df.iterrows():
            name = str(r.get("素材名称") or "")
            if not name or name == "nan":
                continue
            beh = str(r.get("行为") or "").strip()
            fb[(name, beh)] = {
                "spend": num(r.get("花费金额")),
                "impr": int(num(r.get("展示次数"))),
                "clicks": int(num(r.get("点击量"))),
                "v3s": int(num(r.get("视频达 3 秒的次数"))),
            }
    adsets = {}
    try:
        s2 = xl.parse("Sheet2")
        cols = list(s2.columns)
        ad_col = next((c for c in cols if str(c).strip().lower() == "ad"), None)
        adset_col = next((c for c in cols if str(c).strip().lower() == "adset"), None)
        if ad_col and adset_col:
            for _, r in s2.iterrows():
                a = str(r.get(ad_col) or "")
                aset = str(r.get(adset_col) or "")
                if a and aset and aset != "nan":
                    adsets.setdefault(a, aset)
    except Exception as e:
        print("Sheet2 adset 读取失败:", e)
    return fb, adsets


def row_html(ad, fb_row, adset, preview_html):
    kw = ad["keyword"]
    beh = ad["beh"]
    inst, pur, rev = ad["installs"], ad["purchases"], ad["revenue"]
    spend = fb_row["spend"] if fb_row else None
    impr = fb_row["impr"] if fb_row else 0
    clicks = fb_row["clicks"] if fb_row else 0
    v3s = fb_row["v3s"] if fb_row else 0

    roi = rev / spend if (spend and spend > 0) else None
    pur_cost = spend / pur if (spend and pur > 0) else None
    conv = inst / clicks if clicks > 0 else (None if inst == 0 else 0.0)
    act_cost = spend / inst if (spend and inst > 0) else None
    ctr = clicks / impr if impr > 0 else None
    cpm = spend / impr * 1000 if (spend and impr > 0) else None
    apm = inst / impr * 1000 if impr > 0 else None

    tds = []
    if spend is None:
        tds.append(cell("—"))
    else:
        tds.append(cell(money(spend), spend))
    tds.append(cell(money(rev), rev))
    if roi is None:
        tds.append(cell("—"))
    else:
        tds.append(cell(f"{roi*100:.2f}%", roi, cls_roi(roi)))
    tds.append(cell(f"{pur:,}", pur))
    tds.append(cell("—") if pur_cost is None else cell(money(pur_cost), pur_cost))
    tds.append(cell(f"{impr:,}", impr))
    tds.append(cell(f"{clicks:,}", clicks))
    tds.append(cell(f"{inst:,}", inst))
    if conv is None:
        tds.append(cell("0.00%", 0.0, "bad"))
    else:
        tds.append(cell(f"{conv*100:.2f}%", conv, cls_conv(conv)))
    tds.append(cell("—") if act_cost is None else cell(f"{act_cost:.2f}", act_cost))
    tds.append(cell(f"{v3s:,}", v3s))
    if ctr is None:
        tds.append(cell("—"))
    else:
        tds.append(cell(f"{ctr*100:.2f}%", ctr, cls_ctr(ctr)))
    tds.append(cell("—") if cpm is None else cell(f"{cpm:.2f}", cpm))
    tds.append(cell("—") if apm is None else cell(f"{apm:.2f}", apm))
    return ("<tr>"
            f'<td class="preview">{preview_html}</td>'
            f'<td class="name"><div class="mat-name">{kw}</div></td>'
            f'<td class="adset">{adset}</td>'
            + "".join(tds) + "</tr>"), (spend, rev, inst, pur, roi)


def preview_for(kw, mm):
    files = mm.get(kw)
    if not files:
        return '<span class="no-preview">无预览</span>'
    f = files[0]
    if f["t"] == "v":
        vid = f["u"].split("/")[-1]
        stem = vid.rsplit(".", 1)[0]
        return (f'<a href="javascript:void(0)" class="preview-link" onclick="openVideo(this)" '
                f'data-src="media/{f["u"]}"><img src="media/posters/{stem}.jpg" loading="lazy">'
                f'<span class="play">▶</span></a>')
    return (f'<a href="javascript:void(0)" class="preview-link" onclick="openImage(this)" '
            f'data-src="media/{f["u"]}"><img src="media/{f["u"]}" loading="lazy"></a>')


def sec_cards(rows):
    sp = sum(r[0] or 0 for r in rows)
    rev = sum(r[1] for r in rows)
    inst = sum(r[2] for r in rows)
    pur = sum(r[3] for r in rows)
    rois = [r[4] for r in rows if r[4] is not None]
    avg = sum(rois) / len(rois) if rois else None
    total_roi = rev / sp if sp > 0 else None

    def roi_b(v):
        if v is None:
            return "<b>—</b>"
        return f'<b class="{cls_roi(v)}">{v*100:.2f}%</b>'

    return f"""
      <div class="sec-cards">
        <div class="sec-card"><span>花费</span><b>${money(sp)}</b></div>
        <div class="sec-card"><span>购物金额</span><b>${money(rev)}</b></div>
        <div class="sec-card"><span>安装</span><b>{inst:,}</b></div>
        <div class="sec-card"><span>购物数</span><b>{pur:,}</b></div>
        <div class="sec-card"><span>总ROI</span>{roi_b(total_roi)}</div>
        <div class="sec-card"><span>平均ROI</span>{roi_b(avg)}</div>
      </div>"""


def section_html(beh, media, rows_html_list, rows_data):
    badge = "视频" if media == "视频" else "图片"
    thead = ('<thead><tr><th class="preview">预览</th><th class="name" onclick="sort(this)">素材关键词</th>'
             '<th class="adset" onclick="sort(this)">Ad Set</th>'
             + "".join(f'<th onclick="sort(this)">{c}</th>' for c in COLS) + "</tr></thead>")
    return f"""
    <section id="{beh}_{media}">
      <div class="sec-head">
        <div class="sec-title"><span class="badge media-{media}">{media}</span><span class="count">{len(rows_html_list)} 条素材</span></div>
        <input type="text" class="search" placeholder="筛选素材 / adset..." oninput="filterRows('{beh}_{media}',this.value)">
      </div>
      {sec_cards(rows_data)}
      <div class="table-wrap">
        <table>
          {thead}
          <tbody>{"".join(rows_html_list)}</tbody>
        </table>
      </div>
    </section>
    """


def ensure_master():
    """首次运行：把当前页面复制为壳模板，并一次性注入刷新按钮（之后构建只读模板）"""
    if os.path.exists(MASTER):
        return
    src = open(OUT, encoding="utf-8").read()
    assert "千倍素材分析报表" in src and "switchMain" in src, "现有文件不像素材页，拒绝覆盖模板"
    src = src.replace("</style>", REFRESH_CSS + "</style>", 1)
    src = src.replace('<a class="back" href="index.html">← 返回 千倍日报 ROI/LTV</a>',
                      '<a class="back" href="index.html">← 返回 千倍日报 ROI/LTV</a>' + REFRESH_BTN, 1)
    with open(MASTER, "w", encoding="utf-8", newline="") as f:
        f.write(src)
    print(f"已生成壳模板 {MASTER}")


def main():
    ensure_master()
    tpl = open(MASTER, encoding="utf-8").read()
    head = tpl.split('<div class="cards">')[0]
    # 尾部必须含 footer + 容器闭合 + 灯箱 modal + 全量 JS（之前从 <script> 切会丢 modal！）
    tail = tpl[tpl.index("<footer>"):]
    tail = REFRESH_JS + tail

    af = json.load(open(AF_JSON, encoding="utf-8"))["ads"]
    fb, adsets = load_excel()
    mm = json.load(open(MEDIA_MAP, encoding="utf-8"))

    def media_of(name):
        return "视频" if re.search(r"\.(mp4|mov)$", name, re.I) else "图片"

    buckets = {}
    for beh in ["purchase", "install"]:
        for media in ["视频", "图片"]:
            buckets[(beh, media)] = ([], [])
    for ad in af:
        beh = ad["beh"] if ad["beh"] in ("purchase", "install") else "other"
        if beh == "other":
            continue
        media = media_of(ad["ad"])
        fb_row = fb.get((ad["ad"], beh))
        adset = adsets.get(ad["ad"])
        if not adset:
            adset = "千倍返还β" if ad["ad"].startswith("千倍返还β") else "-"
        rh, rd = row_html(ad, fb_row, adset, preview_for(ad["keyword"], mm))
        buckets[(beh, media)][0].append(rh)
        buckets[(beh, media)][1].append(rd)

    # 行排序：花费降序（与原页一致）
    for k in buckets:
        order = sorted(range(len(buckets[k][1])),
                       key=lambda i: -(buckets[k][1][i][0] or 0))
        buckets[k] = ([buckets[k][0][i] for i in order], [buckets[k][1][i] for i in order])

    all_rows = [rd for k in buckets for rd in buckets[k][1]]
    tot_sp = sum(r[0] or 0 for r in all_rows)
    tot_rev = sum(r[1] for r in all_rows)
    tot_inst = sum(r[2] for r in all_rows)
    tot_pur = sum(r[3] for r in all_rows)
    cards = f"""<div class="cards">
  <div class="card"><div class="card-label">总花费金额</div><div class="card-value">${money(tot_sp)}</div></div>
  <div class="card"><div class="card-label">总购物金额</div><div class="card-value">${money(tot_rev)}</div></div>
  <div class="card"><div class="card-label">总安装</div><div class="card-value">{tot_inst:,}</div></div>
  <div class="card"><div class="card-label">总购物数</div><div class="card-value">{tot_pur:,}</div></div>
</div>"""

    tabs = ('<div class="main-tabs"><button class="main-tab active" data-beh="purchase" onclick="switchMain(\'purchase\')">Purchase</button>'
            '<button class="main-tab " data-beh="install" onclick="switchMain(\'install\')">Install</button></div>')
    body_parts = [cards, tabs]
    for beh in ["purchase", "install"]:
        disp = "block" if beh == "purchase" else "none"
        secs = "".join(section_html(beh, m, *buckets[(beh, m)]) for m in ["视频", "图片"])
        body_parts.append(f'<div class="main-content" id="main-{beh}" style="display:{disp}">{secs}    </div>')

    out = head + "\n".join(body_parts) + tail
    # 结构断言（防再丢件）：任一缺失直接失败，不产出页面
    must = ['id="modal"', 'id="refreshBtn"', "function openImage", "function openVideo",
            "function switchMain", "<footer>", "千倍素材分析报表"]
    missing = [m for m in must if m not in out]
    if missing:
        raise SystemExit(f"构建自检失败，缺少结构件: {missing}")
    if out.count('id="refreshBtn"') != 1:
        raise SystemExit("构建自检失败：refreshBtn 数量 != 1")
    with open(OUT, "w", encoding="utf-8", newline="\r\n") as f:
        f.write(out)
    print(f"已重建 {OUT}")
    print(f"行数: 视频P{len(buckets[('purchase','视频')][0])} 图片P{len(buckets[('purchase','图片')][0])} "
          f"视频I{len(buckets[('install','视频')][0])} 图片I{len(buckets[('install','图片')][0])}")
    print(f"总计: 花费 ${tot_sp:,.2f}  购物金额 ${tot_rev:,.2f}  安装 {tot_inst:,}  购物 {tot_pur:,}")


if __name__ == "__main__":
    main()
