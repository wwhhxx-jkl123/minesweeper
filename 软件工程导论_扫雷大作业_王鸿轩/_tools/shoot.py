# -*- coding: utf-8 -*-
"""生成扫雷页面截图。

桌面端：Edge headless 打开注入了操作脚本的页面副本。
移动端：把页面放进 390x844 的 iframe，用手机外框页面截图，保证媒体查询按 390 px 生效。
操作优先使用页面自带的 window.minesweeper 调试接口，保证状态可复现。
"""
import os
import subprocess
import sys

BASE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(BASE)
SITE = os.path.join(ROOT, "扫雷游戏")
SHOTS = os.path.join(ROOT, "截图")
EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
PROFILE = os.path.join(os.environ.get("TEMP", "."), "edge-shot-profile")

ACTIONS = """
(function () {
  window.addEventListener('load', function () {
    setTimeout(function () {
%s
    }, 60);
  });
})();
"""

FRAME = """<!doctype html>
<html lang="zh-CN"><meta charset="utf-8">
<style>
  html, body { margin: 0; height: 100%%; }
  body {
    display: grid; place-items: center;
    background:
      radial-gradient(760px 520px at 18%% 8%%, #dbeafe 0%%, rgba(219,234,254,0) 60%%),
      radial-gradient(680px 480px at 84%% 92%%, #fce7f3 0%%, rgba(252,231,243,0) 60%%),
      linear-gradient(155deg, #f8fafc 0%%, #eef2f9 55%%, #e8eef7 100%%);
  }
  .phone {
    position: relative;
    padding: 14px;
    border-radius: 46px;
    background: linear-gradient(160deg, #1f2937, #0b1220 60%%);
    box-shadow: 0 40px 80px -30px rgba(15, 23, 42, 0.55), 0 4px 12px rgba(15, 23, 42, 0.18),
                inset 0 1px 0 rgba(255,255,255,0.22);
  }
  .screen {
    width: 390px; height: 844px;
    border-radius: 34px;
    overflow: hidden;
    background: #eef3f9;
  }
  iframe { width: 390px; height: 844px; border: 0; display: block; }
  .notch {
    position: absolute; top: 26px; left: 50%%; transform: translateX(-50%%);
    width: 118px; height: 26px; border-radius: 999px; background: #0b1220; z-index: 3;
  }
</style>
<div class="phone"><div class="notch"></div><div class="screen">
  <iframe src="%s" scrolling="no" title="移动端预览"></iframe>
</div></div>
</html>
"""


def inject(actions):
    with open(os.path.join(SITE, "index.html"), encoding="utf-8") as f:
        html = f.read()
    html = html.replace("<head>", "<script>try{localStorage.clear();}catch(e){}</script><head>", 1)
    body = "\n".join("      " + a for a in actions)
    html = html.replace("</body>", "<script>" + (ACTIONS % body) + "</script></body>")
    path = os.path.join(BASE, "_shot_game.html")
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)
    return path


def run_edge(url, out, w, h, wait):
    cmd = [
        EDGE, "--headless=new", "--disable-gpu", "--hide-scrollbars",
        "--no-first-run", "--disable-extensions",
        "--user-data-dir=" + PROFILE,
        "--window-size=%d,%d" % (w, h),
        "--force-device-scale-factor=2",
        "--virtual-time-budget=%d" % wait,
        "--screenshot=" + out,
        url,
    ]
    subprocess.run(cmd, capture_output=True, text=True, errors="ignore", timeout=180)
    ok = os.path.exists(out)
    print("%-28s %s %s" % (os.path.basename(out), "OK" if ok else "FAIL",
                           os.path.getsize(out) if ok else ""))
    return ok


def desktop(name, w, h, actions, wait=5000):
    html = inject(actions)
    return run_edge("file:///" + html.replace("\\", "/"), os.path.join(SHOTS, name), w, h, wait)


def mobile(name, actions, wait=5000):
    game = inject(actions)
    frame = FRAME % os.path.basename(game)
    path = os.path.join(BASE, "_shot_frame.html")
    with open(path, "w", encoding="utf-8") as f:
        f.write(frame)
    return run_edge("file:///" + path.replace("\\", "/"), os.path.join(SHOTS, name), 1200, 1100, wait)


FLAG_TWO = """
        var g = minesweeper.state(), picked = [];
        for (var i = 0; i < g.cells.length && picked.length < 2; i++) {
          if (g.cells[i].state === 0 && g.cells[i].adj > 0) { minesweeper.flag(i); picked.push(i); }
        }
"""

ALL = {
    "home": ["level('easy');"],
    "playing": ["minesweeper.reveal(40);", "setTimeout(function () {" + FLAG_TWO + "}, 2600);"],
    "lose": ["""minesweeper.reveal(40);
        setTimeout(function () {
          var g = minesweeper.state(), mi = -1;
          for (var i = 0; i < g.cells.length; i++) { if (g.cells[i].mine) { mi = i; break; } }
          minesweeper.reveal(mi);
        }, 2400);"""],
    "win": ["""minesweeper.reveal(40);
        setTimeout(function () {
          var g = minesweeper.state();
          for (var i = 0; i < g.cells.length; i++) { if (!g.cells[i].mine) minesweeper.reveal(i); }
        }, 31000);"""],
    "hard": ["level('hard');", "setTimeout(function () { var g = minesweeper.state(); minesweeper.reveal(Math.floor(g.rows / 2) * g.cols + Math.floor(g.cols / 2)); }, 150);"],
}

if __name__ == "__main__":
    which = sys.argv[1:] or ["desktop", "mobile"]
    if "desktop" in which:
        desktop("desktop-01-home.png", 1440, 900, ALL["home"], 3500)
        desktop("desktop-02-playing.png", 1440, 900, ALL["playing"], 6500)
        desktop("desktop-03-lose.png", 1440, 1000, ALL["lose"], 8000)
        desktop("desktop-04-hard.png", 1440, 900, ALL["hard"], 6000)
        desktop("desktop-05-win.png", 1440, 1000, ALL["win"], 40000)
    if "mobile" in which:
        mobile("mobile-01-home.png", ALL["home"], 3500)
        mobile("mobile-02-playing.png", ALL["playing"], 6500)
