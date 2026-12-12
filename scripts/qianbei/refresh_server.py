# 千倍日报 · 本机刷新服务
# 作用：网页报表的「刷新数据」按钮跳到这里，一键执行 拉取AF数据→重建→部署 全链路
# 用法：python refresh_server.py  （或双击 start_refresh_server.bat，保持窗口开着）
# 监听 127.0.0.1:8851，仅本机可访问
import http.server, socketserver, subprocess, sys, os, threading, time, json
from urllib.parse import urlparse, parse_qs

BASE = os.path.dirname(os.path.abspath(__file__))
PY314 = r"C:\Users\admin\AppData\Local\hermes\tools\python-3.14.9+20261021-win32-x64\python.exe"
PORT = 8851

STATE = {"state": "idle", "started": None, "started_ts": 0, "finished": None, "log": [], "step": ""}
LOCK = threading.Lock()


def run_step(cmd, name):
    STATE["step"] = name
    STATE["log"].append(f"\n===== {name} =====")
    try:
        p = subprocess.Popen(cmd, cwd=BASE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                             text=True, encoding="utf-8", errors="replace")
        for line in p.stdout:
            STATE["log"].append(line.rstrip())
        code = p.wait()
        if code != 0:
            raise RuntimeError(f"{name} 退出码 {code}")
    except Exception as e:
        STATE["log"].append(f"[错误] {e}")
        raise


def do_refresh():
    with LOCK:
        if STATE["state"] == "running":
            return
        STATE["state"] = "running"
        STATE["started"] = time.strftime("%H:%M:%S")
        STATE["started_ts"] = time.time()
        STATE["finished"] = None
        STATE["log"] = [f"刷新开始 {STATE['started']}"]
    try:
        py = sys.executable
        run_step([py, "af_pull.py"], "1/4 从 AF 拉取最新数据")
        run_step([py, "af_payer_cohort.py"], "2/4 付费用户深度指标")
        run_step([PY314, "build.py"], "3/4 重建报表页面")
        run_step([py, "check_rules.py"], "3.5/4 规则断言（防回归护栏）")
        run_step([py, "deploy.py"], "4/4 部署到 GitHub Pages")
        STATE["log"].append("\n✅ 全部完成！回到报表页按 Ctrl+F5 强刷即可看最新数据。")
        STATE["state"] = "done"
    except Exception:
        STATE["state"] = "error"
    finally:
        STATE["finished"] = time.strftime("%H:%M:%S")
        STATE["step"] = ""


def do_refresh_materials():
    with LOCK:
        if STATE["state"] == "running":
            return
        STATE["state"] = "running"
        STATE["started"] = time.strftime("%H:%M:%S")
        STATE["started_ts"] = time.time()
        STATE["finished"] = None
        STATE["log"] = [f"素材刷新开始 {STATE['started']}"]
    try:
        py = sys.executable
        run_step([py, "af_materials.py"], "1/3 从 AF 拉取素材数据")
        run_step([PY314, "build_materials.py"], "2/3 重建素材报表")
        run_step([py, "deploy.py"], "3/3 部署到 GitHub Pages")
        STATE["log"].append("\n✅ 素材报表已更新！回到页面按 Ctrl+F5 强刷即可看最新数据。")
        STATE["state"] = "done"
    except Exception:
        STATE["state"] = "error"
    finally:
        STATE["finished"] = time.strftime("%H:%M:%S")
        STATE["step"] = ""


CONSOLE = """<!DOCTYPE html><html lang="zh-CN"><head><meta charset="UTF-8">
<title>千倍日报 · 刷新服务</title>
<style>
body{font-family:-apple-system,'Segoe UI','Microsoft YaHei',sans-serif;background:linear-gradient(135deg,#667eea,#764ba2);margin:0;min-height:100vh;padding:30px;color:#333}
.box{max-width:820px;margin:0 auto}
.card{background:#fff;border-radius:14px;padding:22px;box-shadow:0 8px 30px rgba(0,0,0,.15);margin-bottom:18px}
h1{color:#fff;font-size:1.4rem;margin:0 0 16px;text-align:center}
.btn{display:inline-block;padding:11px 26px;border:none;border-radius:30px;font-size:1rem;font-weight:600;cursor:pointer;background:#667eea;color:#fff;transition:all .2s}
.btn:hover{background:#5568d3;transform:translateY(-2px)}
.btn:disabled{background:#a5b4fc;cursor:wait}
.status{display:inline-block;margin-left:14px;font-weight:700}
.status.running{color:#f59e0b}.status.done{color:#10b981}.status.error{color:#ef4444}.status.idle{color:#64748b}
pre{background:#1e293b;color:#e2e8f0;border-radius:10px;padding:16px;font-size:.8rem;line-height:1.5;max-height:420px;overflow:auto;white-space:pre-wrap;word-break:break-all}
.tip{color:rgba(255,255,255,.85);font-size:.85rem;text-align:center;margin-top:14px}
a{color:#fff}
</style></head><body><div class="box">
<h1>🔄 千倍日报 · 数据刷新控制台</h1>
<div class="card">
  <button class="btn" id="go" onclick="refresh()">立即从 AF 刷新数据</button>
  <span class="status idle" id="st">待机</span>
  <span style="float:right;color:#94a3b8;font-size:.85rem" id="time"></span>
</div>
<div class="card"><pre id="log">点击上方按钮开始。流程：拉取 AF 数据 → 付费用户指标 → 重建页面 → 部署（约 1-2 分钟）</pre></div>
<div class="tip">本窗口/服务需保持运行 · <a href="https://fss520.github.io/game-reviews/qianbei/" target="_blank">打开报表页 →</a></div>
</div>
<script>
async function tick(){
  try{
    const r = await fetch('/status'); const s = await r.json();
    const el = document.getElementById('st');
    el.className = 'status ' + s.state;
    el.textContent = {idle:'待机', running:'正在刷新… ' + (s.step||''), done:'✅ 刷新完成', error:'❌ 出错'}[s.state] || s.state;
    document.getElementById('go').disabled = (s.state === 'running');
    document.getElementById('log').textContent = s.log.join('\\n') || '（暂无日志）';
    document.getElementById('time').textContent = s.started ? ('开始 ' + s.started + (s.finished ? ' · 结束 ' + s.finished : '')) : '';
  }catch(e){ document.getElementById('st').textContent = '服务未响应'; }
}
async function refresh(){ await fetch('/refresh', {method:'POST'}); tick(); }
setInterval(tick, 1500); tick();
</script></body></html>"""


class Handler(http.server.BaseHTTPRequestHandler):
    def log_message(self, *a):  # 静音
        pass

    def _send(self, body, ctype="text/html; charset=utf-8", code=200, cors=False):
        b = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(b)))
        self.send_header("Cache-Control", "no-store")
        if cors:
            self.send_header("Access-Control-Allow-Origin", "*")
            self.send_header("Access-Control-Allow-Private-Network", "true")
        self.end_headers()
        self.wfile.write(b)

    def do_OPTIONS(self):
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET,POST,OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "*")
        # Chrome Private Network Access：公网页面访问 127.0.0.1 必须回这个头
        self.send_header("Access-Control-Allow-Private-Network", "true")
        self.send_header("Access-Control-Max-Age", "86400")
        self.end_headers()

    def do_GET(self):
        path = urlparse(self.path).path
        if path in ("/", "/index.html"):
            self._send(CONSOLE)
        elif path == "/status":
            self._send(json.dumps(STATE, ensure_ascii=False), "application/json", cors=True)
        else:
            self._send("not found", code=404)

    def do_POST(self):
        path = urlparse(self.path).path
        if path in ("/refresh", "/refresh-materials"):
            if STATE["state"] == "running":
                self._send('{"ok":false,"msg":"已在刷新中"}', "application/json", 409, cors=True)
                return
            target = do_refresh if path == "/refresh" else do_refresh_materials
            threading.Thread(target=target, daemon=True).start()
            self._send('{"ok":true}', "application/json", cors=True)
        else:
            self._send("not found", code=404)


def main():
    with socketserver.ThreadingTCPServer(("127.0.0.1", PORT), Handler) as httpd:
        httpd.allow_reuse_address = True
        print(f"刷新服务已启动: http://127.0.0.1:{PORT}  （本机访问，保持此窗口运行）")
        httpd.serve_forever()


if __name__ == "__main__":
    main()
