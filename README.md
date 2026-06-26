# 雨课堂课件 PPT 下载工具

> 纯 Python 实现，基于 Playwright 自动控制浏览器，一键下载雨课堂课件并合成为 PPTX。

![Python version](https://img.shields.io/badge/python-3.8%2B-blue)
![License](https://img.shields.io/badge/license-MIT-green)

## 📦 功能特性

- ✅ **自动下载** — 打开雨课堂课程页面，自动扫描并下载所有课件幻灯片（JPG）
- ✅ **PPTX 合成** — 下载完成后自动将 JPG 合成为标准 PPTX 文件（16:9 宽屏）
- ✅ **智能去重** — 连续相同的幻灯片自动去重，避免 PPTX 里出现重复页
- ✅ **断点续传** — 已下载的图片不会重复下载，节省时间
- ✅ **交互选课** — `--pick` 模式：打开课程列表，点击课程即可下载，无需复制 URL
- ✅ **多账号支持** — `--profile` 参数为不同账号提供独立的浏览器配置文件
- ✅ **连接已有浏览器** — `--connect` 复用已登录的 Edge 或 Chrome，无需重复扫码
- ✅ **浏览器选择** — `--browser chrome` 使用 Chrome，`--browser msedge` 使用 Edge
- ✅ **进度条显示** — 下载图片时实时显示进度
- ✅ **跨平台** — 支持 Windows / macOS / Linux
- ✅ **批量操作** — 支持全部下载、按编号下载、按关键词匹配下载
- ✅ **重试机制** — 下载失败自动重试（指数退避），网络波动不影响
- ✅ **日志记录** — 自动保存运行日志到 `_logs/` 目录，方便排查问题
- ✅ **URL 校验** — 自动检测课程 URL 格式是否正确

## 📥 安装

### 1. 克隆仓库

```bash
git clone https://github.com/ccus369/yuketang-ppt-download.git
cd yuketang-ppt-download
```

### 2. 安装 Python 依赖

```bash
# 核心依赖（必装）
pip install playwright

# 可选依赖，按需安装
pip install python-pptx     # 需要合成 PPTX 时安装
pip install tqdm            # 需要下载进度条时安装
```

### 3. 安装浏览器引擎

Playwright 需要一套浏览器内核来运行，执行以下命令下载：

```bash
playwright install chromium
```

> **提示**：安装一次就行，所有项目通用。

> **Windows 用户**：如果系统已安装 Edge，脚本会优先使用系统 Edge，无需额外安装 chromium。

## 🚀 快速开始

### 方式一：指定课程 URL（推荐）

```bash
python 雨课堂ppt下载脚本.py --url "https://www.yuketang.cn/v2/web/studentLog/123456?classroom_id=123456"
```

脚本会自动打开浏览器 → 扫码登录 → 扫描课件列表 → 让你选择下载哪些。

### 方式二：交互选课（无需 URL）

```bash
python 雨课堂ppt下载脚本.py --pick
```

脚本打开课程列表页 → 你在浏览器中点击想下载的课程 → 脚本自动捕获课程 URL 并开始扫描课件。

### 方式三：下载全部 + 自动合成 PPTX

```bash
python 雨课堂ppt下载脚本.py --url "..." --all --auto-pptx
```

下载该课程所有课件，每下载完一个自动合成 PPTX。

## 📋 命令行参数

| 参数 | 说明 |
|------|------|
| `--url <URL>` | 指定课程页面 URL（与 `--pick` 二选一） |
| `--pick` | 交互选课模式：在浏览器中点选课程 |
| `--list` | 仅列出课件名称，不下载 |
| `--all` | 下载全部课件 |
| `--indices 0 2 5` | 按编号下载指定课件 |
| `--name 关键词` | 按名称关键词匹配下载 |
| `--auto-pptx` | 下载完成后自动将 JPG 合成为 PPTX |
| `--connect` | 连接到已开启调试端口的浏览器 |
| `--port 9222` | 浏览器调试端口号（与 `--connect` 配合） |
| `--browser [msedge/chrome]` | 指定浏览器引擎（默认自动检测） |
| `--profile 名称` | 浏览器配置文件名称（多账号隔离） |
| `--to-pptx [关键词]` | 将已下载的 JPG 合成为 PPTX（离线操作） |
| `--check-pptx` | 检查哪些课件已有 PPTX |
| `--force` | 强制重新合成 PPTX（与 `--to-pptx` 配合） |
| `--version` | 显示脚本版本号并退出 |

## 📖 使用场景详解

### 场景 1：首次使用，下载一门课程的全部课件

```bash
# 1. 打开课程（会自动弹出浏览器，扫码登录）
python 雨课堂ppt下载脚本.py --url "你的课程URL"

# 2. 在交互菜单中选择 "all" → 下载全部
# 3. 也可以先 --list 看看有哪些课件
python 雨课堂ppt下载脚本.py --url "你的课程URL" --list
```

### 场景 2：使用已有的浏览器（避免重复登录）

```bash
# 先以调试模式启动浏览器

# --- Windows ---
start msedge --remote-debugging-port=9222     # Edge
start chrome --remote-debugging-port=9222     # Chrome

# --- macOS ---
/Applications/Microsoft\ Edge.app/Contents/MacOS/Microsoft\ Edge --remote-debugging-port=9222
/Applications/Google\ Chrome.app/Contents/MacOS/Google\ Chrome --remote-debugging-port=9222

# --- Linux ---
microsoft-edge --remote-debugging-port=9222
google-chrome --remote-debugging-port=9222

# 在打开的浏览器中登录雨课堂，进入课程页面
# 然后运行脚本（连接已有浏览器，无需再次登录）
python 雨课堂ppt下载脚本.py --connect --all

# 如果用 Chrome 启动的，加 --browser chrome 参数
python 雨课堂ppt下载脚本.py --browser chrome --connect --all
```

### 场景 3：多账号切换

```bash
# 登录第一个账号
python 雨课堂ppt下载脚本.py --profile 账号A --url "课程A的URL" --all

# 登录第二个账号（独立的浏览器配置，互不干扰）
python 雨课堂ppt下载脚本.py --profile 账号B --url "课程B的URL" --pick
```

### 场景 4：下载后合成 PPTX

```bash
# 下载时自动合成
python 雨课堂ppt下载脚本.py --url "..." --all --auto-pptx

# 或下载完成后批量合成
python 雨课堂ppt下载脚本.py --to-pptx

# 只合成特定课件
python 雨课堂ppt下载脚本.py --to-pptx 第一章
```

## 🔧 常见问题

### Q: 脚本无法连接浏览器？

如果使用 `--connect` 模式，确保浏览器已通过调试端口模式启动。按你的系统选择命令：

- **Windows：**
  ```bash
  taskkill /F /IM msedge.exe              # 先关闭所有 Edge
  start msedge --remote-debugging-port=9222
  # 或 Chrome：
  taskkill /F /IM chrome.exe
  start chrome --remote-debugging-port=9222
  ```
- **macOS：**
  ```bash
  /Applications/Google\ Chrome.app/Contents/MacOS/Google\ Chrome --remote-debugging-port=9222
  ```
- **Linux：**
  ```bash
  google-chrome --remote-debugging-port=9222
  ```

### Q: 提示"元素不可见"或无法点击课件？

脚本已内置 JS 直接点击方案，如果仍有问题，请确保页面完全加载后再操作，或尝试刷新后重试。

### Q: 下载的图片在哪里？

默认保存在脚本所在目录的 `课件下载/` 文件夹中，按课件名分目录存放。

### Q: 可以修改存储路径吗？

可以，直接修改脚本中的 `ASSETS_DIR` 变量，或在脚本开头配置区自定义。

### Q: 支持 Chrome 浏览器吗？

支持。使用 `--browser chrome` 参数即可：

```bash
python 雨课堂ppt下载脚本.py --browser chrome --url "课程URL"
```

也可以修改脚本顶部配置区的 `BROWSER_CHANNEL = "chrome"` 永久生效。

### Q: 雨课堂页面改版了怎么办？

如果雨课堂更新了页面结构（CSS 类名变了），修改脚本顶部配置区的选择器常量就行：

```python
COURSEWARE_TITLE_SEL = ".leaf-title"        # 课件标题的 CSS 类名
SLIDE_IMAGE_SEL = "img[alt=cover]"          # 幻灯片图片的选择器
IFRAME_SEL = "iframe"                       # 嵌套页面的 iframe
```

打开浏览器 F12 开发者工具，找到元素的新类名，替换上面三个值即可，无需改其他代码。

### Q: 没有显示下载进度条？

需要安装 tqdm：`pip install tqdm`。不装也不影响功能，只是下载时逐行打印文件名。

### Q: 运行日志在哪里？

每次运行脚本会自动在 `_logs/` 目录下生成一个带时间戳的日志文件（如 `yuketang_20260626_143021.log`），记录了终端的所有输出，方便排查问题。

### Q: 学校使用自定义域名（如 tsinghua.yuketang.cn）？

设置环境变量 `YUKETANG_HOME_URL` 即可：

```bash
# Windows PowerShell
$env:YUKETANG_HOME_URL="https://tsinghua.yuketang.cn/v2/web/studentLog"
python 雨课堂ppt下载脚本.py --pick

# macOS / Linux
export YUKETANG_HOME_URL="https://tsinghua.yuketang.cn/v2/web/studentLog"
python 雨课堂ppt下载脚本.py --pick
```

也可以直接修改脚本中的 `STUDENT_HOME_URL` 变量永久生效。

## 📁 项目结构

```
yuketang-ppt-downloader/
├── 雨课堂ppt下载脚本.py    # 主脚本
├── requirements.txt         # Python 依赖
├── README.md                # 本文档
├── LICENSE                  # MIT 开源许可证
├── .gitignore               # Git 忽略规则
├── _browser_profile/        # 浏览器配置（自动生成）
└── _logs/                   # 运行日志（自动生成）
```

## 📄 开源协议

本项目基于 [MIT License](LICENSE) 开源。

## ⚠️ 免责声明

本工具仅供学习研究使用。请遵守雨课堂平台的使用条款，下载的课件仅限个人学习使用，请勿用于商业用途或传播。
