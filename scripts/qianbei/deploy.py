# 推送千倍日报分析页到 GitHub Pages (fss520/game-reviews)
# 走 Git Data API，一次提交推完，无需 git 凭据
import subprocess
import json
import base64
import hashlib
import urllib.request
import sys
import os

REPO = "fss520/game-reviews"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
BASE_FILES = [
    (os.path.join(BASE_DIR, "roi_dashboard.html"), "qianbei/index.html"),
    (os.path.join(BASE_DIR, "素材分析报表.html"), "qianbei/materials.html"),
    # 数据快照回写脚本目录（本地/Actions 共用，数据不可替代重建时用）
    (os.path.join(BASE_DIR, "af_data.json"), "scripts/qianbei/af_data.json"),
    (os.path.join(BASE_DIR, "payer_cohort.json"), "scripts/qianbei/payer_cohort.json"),
    (os.path.join(BASE_DIR, "af_materials.json"), "scripts/qianbei/af_materials.json"),
]
ONLINE_MEDIA_DIR = os.path.join(BASE_DIR, "qianbei_online_media")
BRANCH_CANDIDATES = ["gh-pages", "main", "master"]


def collect_files():
    files = list(BASE_FILES)
    if os.path.isdir(ONLINE_MEDIA_DIR):
        for root, _, names in os.walk(ONLINE_MEDIA_DIR):
            for name in names:
                local = os.path.join(root, name)
                rel = os.path.relpath(local, ONLINE_MEDIA_DIR).replace("\\", "/")
                files.append((local, f"qianbei/media/{rel}"))
    return files


def gh_token():
    env = os.environ.get("GITHUB_TOKEN") or os.environ.get("GH_TOKEN")
    if env:
        return env.strip()
    out = subprocess.run(["gh", "auth", "token"], capture_output=True, text=True)
    if out.returncode != 0:
        sys.exit("gh auth token 失败: " + out.stderr)
    return out.stdout.strip()


def api(token, method, path, payload=None):
    req = urllib.request.Request(
        f"https://api.github.com{path}",
        method=method,
        data=json.dumps(payload).encode() if payload is not None else None,
        headers={
            "Authorization": f"Bearer {token}",
            "Accept": "application/vnd.github+json",
            "Content-Type": "application/json",
        },
    )
    try:
        with urllib.request.urlopen(req) as resp:
            return json.loads(resp.read().decode())
    except urllib.error.HTTPError as e:
        body = e.read().decode()
        sys.exit(f"API {method} {path} 失败 {e.code}: {body}")


def main():
    token = gh_token()

    # 1. 找到默认分支
    head_sha = None
    branch = None
    for b in BRANCH_CANDIDATES:
        try:
            ref = api(token, "GET", f"/repos/{REPO}/git/refs/heads/{b}")
            head_sha = ref["object"]["sha"]
            branch = b
            break
        except SystemExit:
            continue
    if not head_sha:
        sys.exit("找不到 main/master 分支")

    files = collect_files()

    # 2. 读远端树（recursive），本地算 git blob sha 对比——只上传有变化的文件
    head_commit = api(token, "GET", f"/repos/{REPO}/git/commits/{head_sha}")
    remote = api(token, "GET", f"/repos/{REPO}/git/trees/{head_commit['tree']['sha']}?recursive=1")
    remote_sha = {e["path"]: e["sha"] for e in remote.get("tree", []) if e.get("type") == "blob"}

    tree_items = []
    skipped = 0
    for local_path, remote_path in files:
        with open(local_path, "rb") as f:
            content = f.read()
        local_sha = hashlib.sha1(b"blob %d\0" % len(content) + content).hexdigest()
        if remote_sha.get(remote_path) == local_sha:
            skipped += 1
            continue
        print(f"上传: {remote_path} ({len(content)} 字节)")
        blob = api(token, "POST", f"/repos/{REPO}/git/blobs", {
            "content": base64.b64encode(content).decode(),
            "encoding": "base64",
        })
        tree_items.append({"path": remote_path, "mode": "100644", "type": "blob", "sha": blob["sha"]})
    print(f"共 {len(files)} 个文件，{skipped} 个无变化跳过，{len(tree_items)} 个上传")

    if not tree_items:
        print("内容无变化，跳过提交")
        return

    # 3. 创建 tree（保留原有内容，只新增/更新文件）
    #    注意：base_tree 必须是 tree 的 sha（GitHub 不接受 commit sha，会 404）
    tree = api(token, "POST", f"/repos/{REPO}/git/trees", {
        "base_tree": head_commit["tree"]["sha"],
        "tree": tree_items,
    })

    # 4. 创建 commit
    commit = api(token, "POST", f"/repos/{REPO}/git/commits", {
        "message": "千倍日报 ROI/LTV 分析页 + 素材分析报表 + 素材预览图",
        "tree": tree["sha"],
        "parents": [head_sha],
    })

    # 6. 更新分支引用
    api(token, "PATCH", f"/repos/{REPO}/git/refs/heads/{branch}", {
        "sha": commit["sha"],
    })

    print("推送成功")
    print(f"提交: {commit['sha'][:10]}")
    print(f"ROI/LTV 在线地址: https://fss520.github.io/game-reviews/qianbei/")
    print(f"素材报表在线地址: https://fss520.github.io/game-reviews/qianbei/materials.html")
    print("注意: CDN 缓存 1-2 分钟，如看不到内容请 Ctrl+F5 强刷")


if __name__ == "__main__":
    main()
