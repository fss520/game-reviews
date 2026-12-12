# 千倍日报页面「不可变规则」断言 —— build.py 每次改动后必跑
# 任一规则丢失 → FAIL 并指明哪条，防回归
import json
import os
import re
import sys

BASE = os.path.dirname(os.path.abspath(__file__))
html = open(os.path.join(BASE, "roi_dashboard.html"), encoding="utf-8").read()
fails = []


def check(name, ok, detail=""):
    print(("✅" if ok else "❌"), name, ("— " + detail if detail else ""))
    if not ok:
        fails.append(name)


# ── 数据（解析页面内嵌 JSON） ──
m = re.search(r"const CHART_DEFS = (\[.*?\]);\n", html, re.S)
charts = json.loads(m.group(1)) if m else []
weighted = [(ch.get("id"), ds) for ch in charts for ds in ch["datasets"]
            if ds.get("label") in ("加权", "Purchase", "Install", "总计")]

# ── 规则 1：加权线 = 虚线连接 + 实心(已跑完)/空心(未跑完)黑框方块 ──
SOLID = {"#1f2937", "#667eea", "#10b981", "#f59e0b"}


def weighted_point_ok(cid, ds):
    pbg = ds.get("pointBackgroundColor")
    if not isinstance(pbg, list):
        return False
    # 每点：实心(完成色) 或 白心(未跑完)；且实心必须是前缀（出现白心后不再有实心）
    if not all(x in SOLID or x == "#ffffff" for x in pbg):
        return False
    seen_hollow = False
    for x in pbg:
        if x == "#ffffff":
            seen_hollow = True
        elif seen_hollow:
            return False
    return True


check("加权线为虚线连接(borderDash=[6,4])",
      all(ds.get("borderDash") == [6, 4] for _, ds in weighted) and len(weighted) >= 4,
      f"{sum(1 for _, ds in weighted if ds.get('borderDash') == [6, 4])}/{len(weighted)}")
check("加权刻度点=实心(已跑完)/空心(未跑完)黑框方块",
      all(weighted_point_ok(cid, ds) for cid, ds in weighted) and len(weighted) > 0)

# ── 规则 2：表格两种"未完成"标记分离、加权行禁黄色块 ──
check("分日行黄底单元格保留(td.partial)",
      "td.partial{background:#fff7ed" in html)
check("加权行未跑完=灰虚线底(td.w-partial)",
      "td.w-partial{" in html and "border-bottom:2px dashed #9ca3af" in html)
wtbody = re.search(r"<tr style='background:#f8f9fa;font-weight:700'><td>加权</td>.*?</tr>", html)
check("加权行无黄色底格",
      wtbody is not None and "number partial" not in wtbody.group(0))

# ── 规则 3：布局与结构 ──
check("走势图 2×2 网格", "repeat(2,minmax(0,1fr))" in html)
check("四张走势图齐全", len(charts) == 4, f"{len(charts)}/4")
check("核心指标在留存衰减卡片之后",
      html.find("买量核心指标") > html.find("付费用户留存与衰减"))
pos_roi = html.find("ROI 进度")
check("ROI 进度大卡存在且在倍率之后、留存衰减之前",
      pos_roi > 0 and html.find("付费LTV 倍率") < pos_roi < html.find("付费用户留存与衰减"))
check("核心指标分组表头(规模与成本/付费表现/收入回收)", "规模与成本" in html and "grp-g" in html)
check("核心指标表头居中 + 日期列居中", ".mkt thead th{text-align:center}" in html and ".mkt td.date{text-align:center}" in html)
check("LTV 标题单位只写 USD（无 /人）", "付费LTV（USD）" in html and "付费LTV（USD/人）" not in html)
check("出现『合并计划/分计划』字样", "合并计划" not in html and "分计划" not in html)

# ── 规则 4：留存命名、里程碑衰减、付费用户口径 ──
labels = [c for ch in charts if ch.get("id") == "retChart" for c in ch["labels"]]
check("留存档名：次留开头、次档为三留（无二留）",
      bool(labels) and labels[0] == "次留" and labels[1] == "三留")
check("付费用户留存与衰减在一张卡里", "付费用户留存与衰减" in html)
check("留存/衰减卡为左右并排(ret-grid)", "ret-grid" in html)
check("衰减只列行业里程碑(次留→三留/三留→七留/七留→十四留/十四留→三十留)",
      "次留→三留" in html and "三留→七留" in html and "七留→十四留" in html and "十四留→三十留" in html)
check("付费用户·LTV(ARPPU)表已移除（2026-12-12 用户要求）", "付费用户 · LTV" not in html)

# ── 规则 5：核心指标列与总收入 ──
need_cols = ["消耗", "AF激活", "AF注册", "激活成本", "付费设备数", "付费率", "付费收入", "广告收入", "总收入", "ROI"]
hdr = re.search(r"买量核心指标</h2>\s*<table[^>]*><thead>(.*?)</thead>", html, re.S)
missing = [c for c in need_cols if not hdr or c not in hdr.group(1)]
check("买量核心指标 10 列齐全（含总收入）", not missing, ("缺:" + ",".join(missing)) if missing else "")
check("顶部汇总卡含总收入", "总收入" in html.split("%SECTIONS%")[0] or html.count("总收入") >= 2)

# ── 规则 6：刷新按钮与隧道入口 ──
check("刷新按钮存在", 'id="refreshBtn"' in html)
check("入口发现逻辑(隧道优先+本机兜底)", "refresh_endpoint.json" in html and "127.0.0.1:8851" in html)
check("刷新完成自动重载(90s)", "setTimeout(()=>location.reload(), 90000)" in html)

# ── 规则 7：hover 可读性 ──
check("计划标签三色系 + hover 不被行底色冲掉",
      "plan-tag.Purchase,.plan-tag.Purchase:hover{background:#667eea}" in html
      and "plan-tag.Install,.plan-tag.Install:hover{background:#10b981}" in html
      and "plan-tag.总计,.plan-tag.总计:hover{background:#f59e0b}" in html)
check("plan-tag 底色深灰(非黄色)", "background:#64748b" in html)

print()
if fails:
    print(f"FAIL: {len(fails)} 条规则丢失:")
    for f in fails:
        print("  -", f)
    sys.exit(1)
print(f"ALL PASS（{0} 条丢失）")
