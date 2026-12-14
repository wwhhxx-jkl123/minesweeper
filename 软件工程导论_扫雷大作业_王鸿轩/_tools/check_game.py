# -*- coding: utf-8 -*-
"""用 Edge headless + --dump-dom 跑扫雷交互自检，输出 JSON 与文本报告。"""
import html as htmlmod
import json
import os
import re
import subprocess
import sys

BASE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(BASE)
SITE = os.path.join(ROOT, "扫雷游戏")
EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
PROFILE = os.path.join(os.environ.get("TEMP", "."), "edge-test-profile")

COLLECT = r"""
  function cellsEl() { return Array.prototype.slice.call(document.querySelectorAll('.cell')); }
  function collect() {
    var g = window.minesweeper.state();
    var act = document.querySelector('.level.active');
    var out = {
      level: act ? act.dataset.level : null,
      rows: g.rows, cols: g.cols, mines: g.mines,
      cellCount: g.cells.length,
      started: g.started, over: g.over, won: g.won,
      revealed: g.revealed, flags: g.flags,
      exploded: g.exploded,
      mineCountText: document.getElementById('mineCount').textContent,
      timerText: document.getElementById('timer').textContent,
      resultHidden: document.getElementById('result').hidden,
      resultText: document.getElementById('resultText').textContent,
      bestText: document.getElementById('best').textContent,
      flaggedRendered: document.querySelectorAll('.cell.flagged').length,
      mineRendered: document.querySelectorAll('.cell.mine').length,
      wrongRendered: document.querySelectorAll('.cell.wrong').length,
      aria0: cellsEl()[0].getAttribute('aria-label'),
      flagMode: document.getElementById('flagBtn').getAttribute('aria-pressed'),
      localBest: null
    };
    try { out.localBest = localStorage.getItem('minesweeper.best.' + out.level); } catch (e) {}
    return out;
  }
"""

TEMPLATE = """<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><title>test</title></head><body>
<script>
function finish() {
  var d = document.createElement('div');
  d.id = 'dsh-out';
  d.textContent = JSON.stringify(window.__dshOut);
  document.body.appendChild(d);
}
window.addEventListener('load', function () {
  setTimeout(function () {
    var out = window.__dshOut = {};
    try {
%s
      out.final = collect();
    } catch (err) {
      out.error = String(err && err.stack || err);
    }
    if (!window.__dshDefer) { finish(); }
  }, 80);
});
</script>
</body></html>
"""


def build(actions):
    with open(os.path.join(SITE, "index.html"), encoding="utf-8") as f:
        page = f.read()
    # 每个用例都在干净的 localStorage 下开始，避免上一条用例的难度/最佳成绩干扰
    reset = "<script>try{localStorage.clear();}catch(e){}</script>"
    page = page.replace("<head>", "<head>" + reset, 1)
    page = page.replace("</body>", TEMPLATE % (COLLECT + "\n" + actions) + "</body>")
    path = os.path.join(BASE, "_test_game.html")
    with open(path, "w", encoding="utf-8") as f:
        f.write(page)
    return path


def run(path, budget=3000, width=1280):
    cmd = [
        EDGE, "--headless=new", "--disable-gpu", "--hide-scrollbars",
        "--no-first-run", "--disable-extensions",
        "--user-data-dir=" + PROFILE,
        "--window-size=%d,900" % width,
        "--virtual-time-budget=%d" % budget,
        "--dump-dom",
        "file:///" + path.replace("\\", "/"),
    ]
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                       errors="ignore", timeout=180)
    m = re.search(r'<div id="dsh-out">(.*?)</div>', r.stdout, re.S)
    if not m:
        raise RuntimeError("no result div; stderr=" + r.stderr[-300:])
    return json.loads(htmlmod.unescape(m.group(1)))


CASES = []


def case(name, actions, check, budget=3500):
    CASES.append((name, actions, check, budget))


case("初始状态", "", lambda o: [
    ("棋盘 9×9 共 81 格", o["final"]["cellCount"] == 81),
    ("雷数显示 010", o["final"]["mineCountText"] == "010"),
    ("计时器 000 且结果条隐藏", o["final"]["timerText"] == "000" and o["final"]["resultHidden"]),
    ("初级按钮为激活态", o["final"]["level"] == "easy"),
])

case("首击安全（第一格不是雷）",
     "minesweeper.reveal(40); out.after = collect();",
     lambda o: [
         ("第一下点击自动布雷并开始计时", o["after"]["started"] is True),
         ("点击格没有踩雷", o["after"]["exploded"] == -1),
         ("翻开格数大于 1（泛洪展开生效）", o["after"]["revealed"] > 1),
     ])

case("插旗 / 取消插旗",
     "minesweeper.flag(0); out.flagged = collect(); minesweeper.flag(0); out.unflagged = collect();",
     lambda o: [
         ("插旗后剩余雷数 009", o["flagged"]["mineCountText"] == "009"),
         ("插旗格渲染 🚩", o["flagged"]["flaggedRendered"] == 1),
         ("无障碍标签含“已插旗”", "已插旗" in o["flagged"]["aria0"]),
         ("再次插旗恢复 010", o["unflagged"]["mineCountText"] == "010" and o["unflagged"]["flaggedRendered"] == 0),
     ])

case("难度切换（高级 16×30 / 99 雷）",
     "document.querySelector('.level[data-level=hard]').click(); out.hard = collect();",
     lambda o: [
         ("高级棋盘 480 格", o["hard"]["cellCount"] == 480),
         ("高级雷数 99", o["hard"]["mines"] == 99),
         ("剩余雷数 099", o["hard"]["mineCountText"] == "099"),
         ("按钮激活态切换为高级", o["hard"]["level"] == "hard"),
     ])

case("踩雷判定",
     """minesweeper.reveal(40);
        var g = minesweeper.state();
        var mi = -1;
        for (var i = 0; i < g.cells.length; i++) { if (g.cells[i].mine) { mi = i; break; } }
        minesweeper.reveal(mi);
        out.lose = collect();""",
     lambda o: [
         ("状态变为结束且未胜利", o["lose"]["over"] is True and o["lose"]["won"] is False),
         ("爆炸格被记录", o["lose"]["exploded"] >= 0),
         ("结果条提示踩雷", "踩到雷" in o["lose"]["resultText"]),
         ("所有地雷被展示", o["lose"]["mineRendered"] == 10),
     ])

case("翻开所有安全格判定通关",
     """minesweeper.reveal(40);
        setTimeout(function () {
          var g = minesweeper.state();
          for (var i = 0; i < g.cells.length; i++) { if (!g.cells[i].mine) minesweeper.reveal(i); }
          out.win = collect();
          finish();
        }, 2200);
        window.__dshDefer = true;""",
     lambda o: [
         ("状态为胜利", o["win"]["won"] is True and o["win"]["over"] is True),
         ("结果条提示通关", "通关" in o["win"]["resultText"]),
         ("最佳成绩已记录", o["win"]["bestText"].startswith("最佳 ") and "秒" in o["win"]["bestText"]),
     ], budget=7000)

case("双击快速展开（旗数匹配时）",
     """minesweeper.reveal(40);
        var g = minesweeper.state(), target = -1, before = 0;
        for (var i = 0; i < g.cells.length && target < 0; i++) {
          var c = g.cells[i];
          if (c.state !== 1 || c.adj === 0 || c.adj > 4) continue;
          var r = Math.floor(i / g.cols), col = i % g.cols, nb = [];
          for (var dr = -1; dr <= 1; dr++) for (var dc = -1; dc <= 1; dc++) {
            if (!dr && !dc) continue;
            var nr = r + dr, nc = col + dc;
            if (nr < 0 || nr >= g.rows || nc < 0 || nc >= g.cols) continue;
            nb.push(nr * g.cols + nc);
          }
          var mines = nb.filter(function (n) { return g.cells[n].mine; });
          var hiddenSafe = nb.filter(function (n) { return !g.cells[n].mine && g.cells[n].state === 0; });
          if (mines.length !== c.adj || hiddenSafe.length === 0) continue;
          mines.forEach(function (n) { minesweeper.flag(n); });
          target = i;
        }
        out.target = target;
        before = collect().revealed;
        if (target >= 0) minesweeper.chord(target);
        out.after = collect(); out.beforeRevealed = before;""",
     lambda o: [
         ("找到可快开的数字格", o["target"] >= 0),
         ("快开后翻开更多格子", o["after"]["revealed"] > o["beforeRevealed"]),
         ("快开未导致失败", o["after"]["over"] is False),
     ])

case("标记模式开关与点击插旗",
     """document.getElementById('flagBtn').click();
        out.mode = collect();
        minesweeper.reveal(40);
        var g = minesweeper.state(), idx = -1;
        for (var i = 0; i < g.cells.length; i++) { if (g.cells[i].state === 0) { idx = i; break; } }
        out.flagIndex = idx;
        document.querySelectorAll('.cell')[idx].click();
        out.after = collect();""",
     lambda o: [
         ("按钮 aria-pressed=true", o["mode"]["flagMode"] == "true"),
         ("标记模式点击即插旗", o["after"]["flaggedRendered"] == 1),
         ("插旗后剩余雷数 009", o["after"]["mineCountText"] == "009"),
     ])

case("移动端长按插旗",
     """var el = document.querySelectorAll('.cell')[80];
        window.__dshDefer = true;
        el.dispatchEvent(new PointerEvent('pointerdown', {bubbles: true, pointerType: 'touch', clientX: 10, clientY: 10, button: 0}));
        setTimeout(function () {
          el.dispatchEvent(new PointerEvent('pointerup', {bubbles: true, pointerType: 'touch'}));
          out.longPress = collect();
          finish();
        }, 900);""",
     lambda o: [
         ("长按 420ms 后插旗", o["longPress"]["flaggedRendered"] == 1),
         ("剩余雷数变为 009", o["longPress"]["mineCountText"] == "009"),
     ], budget=6000)


def main():
    results = []
    total = passed = 0
    for name, actions, check, budget in CASES:
        path = build(actions)
        try:
            out = run(path, budget=budget)
            checks = check(out)
            ok = all(c[1] for c in checks)
            err = out.get("error")
        except Exception as exc:  # noqa: BLE001
            checks, ok, err, out = [], False, str(exc), {}
        total += len(checks)
        passed += sum(1 for c in checks if c[1])
        results.append({"case": name, "ok": ok, "error": err,
                        "checks": [{"item": c[0], "pass": bool(c[1])} for c in checks]})
        print(("PASS " if ok else "FAIL ") + name)
        for item, good in checks:
            print("   ", "✓" if good else "✗", item)
        if err:
            print("    ERROR:", err)
        if not ok:
            print("    STATE:", json.dumps(out, ensure_ascii=False)[:1200])
    print("\n合计 %d/%d 项通过，%d 个用例" % (passed, total, len(results)))
    with open(os.path.join(ROOT, "自检结果.json"), "w", encoding="utf-8") as f:
        json.dump({"passed": passed, "total": total, "cases": results}, f, ensure_ascii=False, indent=2)


if __name__ == "__main__":
    main()
