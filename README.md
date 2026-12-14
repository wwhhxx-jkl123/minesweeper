# 扫雷 Minesweeper

软件工程专业导论课程大作业 · 前端网页作品。

**作者**：王鸿轩　**班级**：软件2601B2　**学号**：2026250361048

一个用原生 HTML + CSS + JavaScript 写的经典扫雷游戏，单文件、零依赖、零构建，
桌面端和手机端都能直接玩。

## 功能

| 功能 | 说明 |
| --- | --- |
| 三档难度 | 初级 9×9/10 雷、中级 16×16/40 雷、高级 16×30/99 雷 |
| 首击安全 | 第一次点击的格子及其 8 邻域不埋雷，避免“开局即死” |
| 泛洪展开 | 翻开空白格时自动展开相连的空白区域 |
| 插旗 | 右键插旗；移动端长按 420 ms 插旗；另有“标记模式”单击即插旗 |
| 快速展开 | 双击（或中键）已翻开的数字，周围旗数匹配时自动翻开其余邻格 |
| 计时与最佳成绩 | 首次翻开开始计时，按难度用 localStorage 记录最佳成绩 |
| 状态反馈 | 剩余雷数、emoji 表情、胜利/失败结果条、踩雷震屏 |
| 响应式 | 390 px 手机 / 1440 px 桌面自适应，棋盘按可用宽度自动计算格子尺寸 |
| 可访问性 | 每格带 aria-label，结果区 aria-live，按钮 aria-pressed，支持键盘焦点 |
| 细节 | 深浅色主题无关的中性配色、`prefers-reduced-motion` 降低动画 |

## 运行

不需要安装任何依赖，三种方式任选：

```bash
# 1. 直接双击 index.html

# 2. 本地起一个静态服务器（推荐，避免个别浏览器的 file:// 限制）
python -m http.server 8770
# 浏览器打开 http://127.0.0.1:8770

# 3. 任何静态服务器 / 对象存储 / CDN 直接托管本目录
```

## 部署

本目录就是一个完整的静态站点，入口是 `index.html`，**不需要构建**。

- **GitHub Pages**：新建仓库 → 上传本目录全部文件 → Settings → Pages →
  Source 选 `Deploy from a branch`，分支 `main`、目录 `/ (root)` → 等 1 分钟，
  得到 `https://<用户名>.github.io/<仓库名>/`。
- **Vercel**：`vercel.com` → Add New → Project → 导入仓库（或 `vercel` CLI 执行
  `vercel --prod`）→ Framework 选 `Other`，Build Command 留空，Output Directory 填 `.`。
- **Netlify**：`app.netlify.com/drop` 把本目录拖进去即可，几秒后得到
  `https://<随机名>.netlify.app`；也可以在 Sites 里绑定 Git 仓库自动部署。
- **任意静态托管**：阿里云 OSS、腾讯云 COS、Cloudflare Pages 等，把本目录作为
  网站根目录上传即可。

`vercel.json` 和 `netlify.toml` 已经写好缓存与安全响应头配置，直接使用即可。

## 目录

```
扫雷游戏/
├─ index.html        # 全部页面、样式与逻辑（单文件，约 1200 行）
├─ README.md         # 本文件
├─ vercel.json       # Vercel 部署配置
├─ netlify.toml      # Netlify 部署配置
└─ .nojekyll         # GitHub Pages 跳过 Jekyll 处理
```

## 代码结构

`index.html` 内部按职责分成三块：

1. `<style>`：设计令牌（CSS 变量）、顶部品牌与难度、状态栏、棋盘、结果条、
   底部操作区、小屏媒体查询；
2. `<script id="core">`：**纯逻辑层**，只负责棋盘数据（`createGame`）、布雷
   （`plantMines`）、翻开（`reveal`）、泛洪（`floodReveal`）、插旗
   （`toggleFlag`）、快开（`chord`）和胜利判定（`hasWon`），不碰 DOM，
   通过 `window.MinesweeperCore` 暴露，方便单独测试；
3. `<script id="ui">`：**界面层**，负责渲染、计时、事件（click / contextmenu /
   dblclick / pointerdown 长按）、localStorage 最佳成绩、响应式尺寸计算。

逻辑与界面分离，所以“游戏规则”可以脱离页面单独验证；页面另暴露
`window.minesweeper` 调试接口，供自动化测试脚本驱动。
