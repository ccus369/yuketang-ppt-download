"""
雨课堂课件 PPT 下载脚本
========================
纯 Python 实现，基于 Playwright 自动控制 Edge/Chrome 浏览器。
无需 npx、无需 curl.exe、无需手动配置代理。

使用方法：
    python 雨课堂ppt下载脚本.py --url <课程URL>              # 指定课程，交互选择课件
    python 雨课堂ppt下载脚本.py --url <课程URL> --list        # 仅列出课件，不下载
    python 雨课堂ppt下载脚本.py --url <课程URL> --all         # 下载全部课件
    python 雨课堂ppt下载脚本.py --url <课程URL> --indices 0 2 5   # 按编号下载
    python 雨课堂ppt下载脚本.py --url <课程URL> --name 第一章     # 按关键词匹配下载
    python 雨课堂ppt下载脚本.py --pick                          # 交互选课：先选课程再下载
    python 雨课堂ppt下载脚本.py --pick --all                    # 交互选课后下载全部课件
    python 雨课堂ppt下载脚本.py --profile 账号A                 # 使用独立浏览器配置（换号登录）
    python 雨课堂ppt下载脚本.py --connect                       # 连接到已打开的 Edge 浏览器（复用登录状态）
    python 雨课堂ppt下载脚本.py --connect --url <课程URL> --all --auto-pptx  # 连接 + 下载全部 + 自动合成

    # JPG → PPTX 合成（无需浏览器，下载后离线运行）
    python 雨课堂ppt下载脚本.py --check-pptx                   # 检查各课件是否有 PPTX
    python 雨课堂ppt下载脚本.py --to-pptx                       # 全部课件合成为 PPTX
    python 雨课堂ppt下载脚本.py --to-pptx 第一章                # 仅合成匹配关键词的课件

依赖安装：
    pip install playwright
    pip install python-pptx     # 仅合成 PPTX 时需要
"""

# ============================================================
# 导入依赖模块
# ============================================================

import argparse    # 用来解析命令行参数（比如 --list、--all 这些）
import os          # 操作文件和路径（创建文件夹、判断文件存在等）
import re          # 正则表达式，用来在文本里匹配/提取特定模式
import sys         # 系统相关，比如 sys.exit(1) 退出程序
import time        # 时间相关，用来 sleep 等待页面加载、计算耗时
import hashlib     # 用来计算文件 MD5，判断两张图片是否一模一样

# --- 可选依赖：python-pptx，用来把 JPG 图片拼成 PPTX 文件 ---
try:
    from pptx import Presentation
    from pptx.util import Inches
    PPTX_AVAILABLE = True   # 标记 pptx 库可用
except ImportError:
    PPTX_AVAILABLE = False  # 没装这个库也不影响下载，只是不能合成 PPTX

# --- 可选依赖：Pillow (PIL)，用来获取图片原始尺寸，合成 PPTX 时保持比例 ---
try:
    from PIL import Image
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

# --- 可选依赖：tqdm，用来显示下载进度的进度条 ---
try:
    from tqdm import tqdm
    TQDM_AVAILABLE = True
except ImportError:
    TQDM_AVAILABLE = False

# 脚本版本号（--version 参数会显示这个）
__version__ = "1.1.0"

# Playwright：微软家的浏览器自动化库，就像程序员的"机器人手指"，可以操控浏览器做各种操作
from playwright.sync_api import sync_playwright

# ============================================================
# 配置区（根据实际情况修改这些值）
# ============================================================

# 默认的雨课堂课程页面 URL
# 留空则必须通过 --url 参数指定课程 URL
DEFAULT_COURSE_URL = None

# 雨课堂学生首页网址（会显示你所有课程列表）
# 配合 --pick 参数使用：打开这个页面让你手动点选要下载的课程
# 不同学校可能有不同的入口域名（如 tsinghua.yuketang.cn），可以：
#   1. 直接修改下面的 URL
#   2. 设置环境变量 YUKETANG_HOME_URL（优先级更高）
#      示例（Windows PowerShell）：$env:YUKETANG_HOME_URL="https://tsinghua.yuketang.cn/v2/web/studentLog"
STUDENT_HOME_URL = os.environ.get(
    "YUKETANG_HOME_URL",
    "https://www.yuketang.cn/v2/web/studentLog"
)

# 下载的课件图片存储目录
# 默认：脚本所在目录/课件下载/   (Courseware download folder)
# 可以改成任意路径，比如：
#   ASSETS_DIR = "./download"           # 英文名，国际用户友好
#   ASSETS_DIR = "D:/我的课件"          # 自定义绝对路径
ASSETS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "课件下载")

# 浏览器用户数据（登录信息、Cookie 等）存哪里
# 简单说就是每个 --profile 有自己的小隔间，登录互不干扰
# 实际路径是 脚本所在目录/_browser_profile/<profile名字>
BASE_USER_DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_browser_profile")

# ---- CSS 选择器配置 ----
# 如果雨课堂改版导致脚本找不到课件或图片，大概率是下面这些 CSS 类名变了。
# 打开浏览器的开发者工具（F12），找到页面上的元素，把新的类名填进来就行了。
#
# 几个关键选择器：
#   .leaf-title     → 课件标题的 CSS 类名
#   img[alt=cover]  → 幻灯片图片的选择器
#   iframe          → 课件列表所在的 iframe 标签
COURSEWARE_TITLE_SEL = ".leaf-title"        # 课件标题
SLIDE_IMAGE_SEL = "img[alt=cover]"          # 幻灯片图片
IFRAME_SEL = "iframe"                       # 嵌套页面的 iframe

# ---- 浏览器引擎配置 ----
# 默认优先用 Edge（Windows 自带），macOS/Linux 可以改成 "chrome"
# 支持的值：msedge（微软 Edge）、chrome（谷歌 Chrome）
BROWSER_CHANNEL = "msedge"

# ---- 超时时间设置（单位：秒） ----
NAVIGATE_TIMEOUT = 30        # 打开页面最多等 30 秒
WAIT_ELEMENT_TIMEOUT = 15    # 等页面上的某个元素出现，最多等 15 秒
LOGIN_WAIT_TIMEOUT = 120     # 等用户扫码登录，最多等 2 分钟
DOWNLOAD_TIMEOUT = 30        # 下载一张图片，最多等 30 秒

# 下载图片失败时重试几次
MAX_RETRIES = 3

# ============================================================
# 核心函数 —— 以下就是干活的主要逻辑
# ============================================================

def wait_for_login(page):
    """
    检查当前页面是不是登录页。
    如果是，就停下来等用户手动扫码登录，登录后再继续。
    参数 page 是 Playwright 的页面对象，代表浏览器里的一个标签页。
    """
    # 如果网址里含有 "login" 字样，说明跳到了登录页
    if "login" in page.url.lower():
        print("[登录] 请在浏览器窗口中扫码登录雨课堂...")
        try:
            # 耐心等着，直到网址变成 studentLog/ 开头（说明登录成功了）
            # 最长等 LOGIN_WAIT_TIMEOUT 秒
            page.wait_for_url("**/studentLog/**", timeout=LOGIN_WAIT_TIMEOUT * 1000)
            print("[OK] 登录成功")
        except Exception:
            print("[失败] 登录超时，请检查网络后重试")
            sys.exit(1)  # 超时了就直接退出，不继续往下跑了
    # 登录好了，再等页面上的网络请求都消停，内容完全加载完
    page.wait_for_load_state("networkidle", timeout=NAVIGATE_TIMEOUT * 1000)


def pick_course(page, context=None):
    """
    交互选课模式（--pick 参数用到的功能）：
    1. 打开雨课堂学生首页（显示所有课程的列表页）
    2. 让用户自己在浏览器里点击想下载的课程
    3. 脚本自动检测用户点了哪个课程，捕获那个课程的 URL

    为什么搞这么复杂？
    因为雨课堂的课程链接是一长串随机数字，手动复制很麻烦。
    让用户自己点一下，脚本偷偷记下网址，省事。

    参数:
        page:    当前浏览器标签页
        context: 浏览器上下文（用来监听到新开的标签页）

    返回: 捕获到的课程页面 URL
    """
    print("[选课] 正在打开课程列表页...")
    # 导航到学生首页，wait_until="domcontentloaded" 表示只要 HTML 骨架加载完就行
    page.goto(STUDENT_HOME_URL, timeout=NAVIGATE_TIMEOUT * 1000, wait_until="domcontentloaded")
    wait_for_login(page)

    print("\n" + "=" * 50)
    print("[选课] 请在浏览器中点击要下载的课程")
    print("  脚本会自动检测课程切换，无需手动复制 URL")
    print("  如果已进入某个课程页面，请等待检测...")
    print("  (按 Ctrl+C 取消)")
    print("=" * 50)

    import threading as _threading

    # 用列表来存捕获到的 URL，因为 Python 闭包里不能直接给普通变量赋值
    captured_url = [None]
    watch_done = [False]   # 标记是否已经捕获到了

    def watch_new_pages():
        """
        监听新标签页 —— 雨课堂点课程有时会"啪"地弹出一个新窗口。
        如果 context 存在，就注册一个事件监听：只要有新页面打开，就去检查它的网址。
        """
        if not context:
            return
        try:
            context.on("page", lambda new_page: _on_new_page(new_page))
        except Exception:
            pass

    def _on_new_page(new_page):
        """当检测到新标签页打开时，看它的网址是不是课程页面"""
        url = new_page.url
        if re.search(r'/studentLog/\d+', url):
            captured_url[0] = url
            watch_done[0] = True

    def watch_current_page():
        """
        轮询当前页面的 URL —— 有些课程点击后不弹新窗口，而是在当前页面跳转。
        所以每隔 0.5 秒看一眼当前网址变了没，变了的话可能就是要找的课程 URL。
        """
        old_url = page.url
        while not watch_done[0]:
            try:
                current_url = page.url
                if current_url != old_url and re.search(r'/studentLog/\d+', current_url):
                    captured_url[0] = current_url
                    watch_done[0] = True
                    break
            except Exception:
                pass
            time.sleep(0.5)  # 每隔半秒检查一次，避免 CPU 空转

    # 启动监听：一个线程检测新标签页，一个线程轮询当前页面
    watch_new_pages()
    t = _threading.Thread(target=watch_current_page, daemon=True)
    t.start()

    # 最多等 5 分钟，超时就算球
    deadline = time.time() + 300
    while not watch_done[0] and time.time() < deadline:
        time.sleep(1)

    if not captured_url[0]:
        print("[失败] 等待课程选择超时（5 分钟）")
        sys.exit(1)

    captured_url = captured_url[0]
    # 尝试获取页面标题显示给用户看
    try:
        course_name = page.title()
    except Exception:
        course_name = captured_url
    print(f"\n[选课] 已检测到课程：{course_name}")
    print(f"  URL: {captured_url}")
    return captured_url


def get_courseware_list(page):
    """
    扫描当前课程页面里的所有课件标题。
    雨课堂的课件列表是在一个 iframe（页面里嵌套的另一个页面）里的，
    所以要通过 iframe 进去找。

    返回: list[str] — 课件名称列表，按页面上显示的顺序排列
         比如 ["化工原理-第一章", "化工原理-第二章", ...]
    """
    # Playwright 的 frame_locator 可以钻进 iframe 里找东西
    iframe = page.frame_locator(IFRAME_SEL)

    try:
        # 等待 iframe 里的课件标题元素出现
        iframe.locator(COURSEWARE_TITLE_SEL).first.wait_for(
            state="attached",
            timeout=WAIT_ELEMENT_TIMEOUT * 1000
        )
    except Exception:
        # 等不到就算了，下面有 JS 兜底方案
        pass

    # 方法一：用 Playwright 的 locator 获取所有课件标题的文字
    try:
        titles = iframe.locator(COURSEWARE_TITLE_SEL).all_text_contents()
    except Exception:
        titles = []

    # 方法二（兜底）：如果上面没取到，直接用 JavaScript 在浏览器里执行代码来拿
    # 有时候 Playwright 的 locator 会因为页面结构特殊而失效
    if not titles:
        titles = page.evaluate(f"""
            () => {{
                const ifr = document.querySelector('{IFRAME_SEL}');
                if (!ifr) return [];
                const doc = ifr.contentDocument || ifr.contentWindow.document;
                const items = doc.querySelectorAll('{COURSEWARE_TITLE_SEL}');
                return Array.from(items).map(el => el.textContent.trim()).filter(Boolean);
            }}
        """)
    # 去掉每个标题的首尾空格，过滤掉空字符串
    titles = [t.strip() for t in titles if t.strip()]
    return titles


def get_slide_urls(page, leaf_idx):
    """
    点击指定索引的课件，等图片加载完，提取所有幻灯片图片的网址。
    简单说就是："点一下课件名字，然后把里面每张 PPT 的图片链接都捞出来"

    参数:
        page:     浏览器页面对象
        leaf_idx: 课件在列表中的序号（0 = 第一个课件）

    返回: list[str] — 图片 URL 列表，已经去掉重复的
    """
    iframe = page.frame_locator(IFRAME_SEL)

    # ---- 点击课件标题 ----
    # 为啥不用 Playwright 自带的 .click()？
    # 因为雨课堂页面里的元素藏得深，Playwright 老说"元素不可见"不给点。
    # 所以直接用 JavaScript 在浏览器里执行点击，绕过这些检查。
    try:
        clicked = page.evaluate(f"""
            () => {{
                const ifr = document.querySelector('{IFRAME_SEL}');
                if (!ifr) return false;
                const doc = ifr.contentDocument || ifr.contentWindow.document;
                const items = doc.querySelectorAll('{COURSEWARE_TITLE_SEL}');
                if (!items[{leaf_idx}]) return false;
                const el = items[{leaf_idx}];
                el.scrollIntoView({{block: 'center'}});
                el.click();
                return true;
            }}
        """)
        if not clicked:
            print("    [失败] 在 iframe 中未找到课件元素")
            return []
    except Exception as e:
        print(f"    [失败] 点击课件失败: {e}")
        return []

    # ---- 等图片加载 ----
    # 用 wait_for_function 代替固定 sleep：
    # 反复检查页面里有没有封面图片，找到了就继续，最多等设定的超时时间
    try:
        page.wait_for_function(
            f"""
            () => {{
                const ifr = document.querySelector('{IFRAME_SEL}');
                if (!ifr) return false;
                const doc = ifr.contentDocument || ifr.contentWindow.document;
                return doc.querySelector('{SLIDE_IMAGE_SEL}') !== null;
            }}
            """,
            timeout=WAIT_ELEMENT_TIMEOUT * 1000
        )
    except Exception:
        # 等不到就算了，可能这个课件本来就没图片
        pass

    # 再等一下让所有图片都下载完（固定间隔从 1→0.5，因为主要靠上面的 wait_for）
    time.sleep(0.5)

    # ---- 提取所有图片的 URL ----
    urls = []
    img_elements = iframe.locator(SLIDE_IMAGE_SEL).all()
    seen = set()
    for el in img_elements:
        src = el.get_attribute("src")
        if src and src not in seen:
            seen.add(src)
            urls.append(src)

    return urls


def download_slide(page, url, outpath):
    """
    下载单张幻灯片图片到本地磁盘。

    参数:
        page:    浏览器页面对象（用来发 HTTP 请求，自动带上登录 cookie）
        url:     图片的网址
        outpath: 存到本地的文件路径

    返回:
        "ok"      — 下载成功
        "skipped" — 文件已存在且有效，跳过（断点续传）
        其他字符串 — 错误原因
    """
    # ---- 断点续传 ----
    # 如果文件已经存在且大于 1000 字节（说明不是空文件），直接跳过
    # 这样下次再跑脚本就不会重复下载已经有的图片了
    if os.path.exists(outpath) and os.path.getsize(outpath) > 1000:
        return "skipped"

    # ---- 下载（带重试，每次重试间隔越来越长，避免频繁请求） ----
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            # 用浏览器的网络请求来下载（好处：自动带着登录状态，不用管 cookie）
            resp = page.request.fetch(url, timeout=DOWNLOAD_TIMEOUT * 1000)
            if resp.ok:
                body = resp.body()
                if len(body) > 1000:
                    # 确保目录存在，然后写入文件
                    os.makedirs(os.path.dirname(outpath), exist_ok=True)
                    with open(outpath, "wb") as f:
                        f.write(body)
                    return "ok"
                else:
                    return f"too small ({len(body)} bytes)"
            else:
                msg = f"HTTP {resp.status}"
                if attempt < MAX_RETRIES:
                    # 指数退避：第 1 次等 1s，第 2 次等 3s（以 2 为底递增）
                    wait = 2 ** (attempt - 1)
                    time.sleep(wait)
                    continue
                return msg
        except Exception as e:
            msg = str(e)
            if attempt < MAX_RETRIES:
                wait = 2 ** (attempt - 1)
                time.sleep(wait)
                continue
            return msg
    return "failed"


def get_downloaded_status(assets_dir, courseware_list):
    """
    检查每个课件文件夹里是否已经有下载好的图片。
    返回: list[bool] — 每个课件是否有至少一张有效图片
    """
    status = []
    for name in courseware_list:
        folder = os.path.join(assets_dir, name)
        if os.path.isdir(folder):
            valid_count = 0
            for f in os.listdir(folder):
                fpath = os.path.join(folder, f)
                if os.path.isfile(fpath) and os.path.getsize(fpath) > 1000:
                    valid_count += 1
            status.append(valid_count > 0)
        else:
            status.append(False)
    return status


def get_downloaded_count(assets_dir, name):
    """统计某个课件文件夹里有多少张有效图片（大于 1000 字节的算有效）"""
    folder = os.path.join(assets_dir, name)
    if not os.path.isdir(folder):
        return 0
    count = 0
    for f in os.listdir(folder):
        fpath = os.path.join(folder, f)
        if os.path.isfile(fpath) and os.path.getsize(fpath) > 1000:
            count += 1
    return count


def display_courseware_list(titles, downloaded_status):
    """
    把课件列表打印到屏幕上，格式漂亮一点。
    [V] = 已下载  [ ] = 未下载
    """
    print(f"\n[课件] 共发现 {len(titles)} 个课件：\n")
    for i, name in enumerate(titles):
        flag = "[V]" if downloaded_status[i] else "[ ]"
        count = get_downloaded_count(ASSETS_DIR, name)
        count_str = f" ({count} 张)" if count > 0 else ""
        print(f"  [{i:2d}] {flag}  {name}{count_str}")


def parse_selection(user_input, titles):
    """
    解析用户输入的下载选择，支持三种方式：
      - "all" / "全部" / "全选" → 下载所有课件
      - "0 2 5 8"              → 按编号下载（空格分隔数字）
      - "精馏 吸收"            → 按关键词匹配课件标题

    参数:
        user_input: 用户在终端输入的文字
        titles:     所有课件的名称列表

    返回: list[int] — 选中课件的索引列表
    """
    text = user_input.strip()
    if not text:
        return []

    # 情况 1：全部下载
    if text.lower() in ("all", "全部", "全选"):
        return list(range(len(titles)))

    # 判断输入的是数字还是文字：如果所有部分都是数字，就是编号模式
    parts = text.split()
    all_numbers = True
    for p in parts:
        if not p.isdigit():
            all_numbers = False
            break

    if all_numbers:
        # 情况 2：编号模式，比如 "0 2 5"
        indices = [int(p) for p in parts]
        # 过滤掉超出范围的编号（比如一共 10 个课件，你输了个 99）
        valid = [i for i in indices if 0 <= i < len(titles)]
        if not valid:
            print(f"  [!] 编号超出范围（有效范围 0-{len(titles)-1}），请重新输入")
        return valid

    # 情况 3：关键词模式，比如 "精馏" 会匹配所有标题里带"精馏"二字的课件
    matched = []
    for keyword in parts:
        for i, name in enumerate(titles):
            if keyword in name and i not in matched:
                matched.append(i)
    if matched:
        print(f"  [搜索] 关键词 '{' '.join(parts)}' 匹配到 {len(matched)} 个课件")
        return matched

    print(f"  [!] 未匹配到任何课件，请重新输入")
    return []


def download_courseware(page, titles, selected_indices, auto_pptx=False):
    """
    下载课件：遍历选中的课件列表，逐个下载里面的幻灯片图片。

    参数:
        page:             浏览器页面对象
        titles:           所有课件名称列表
        selected_indices: 要下载的课件索引列表（比如 [0, 2, 5]）
        auto_pptx:        True = 每个课件下载完自动合成 PPTX 文件

    返回: (成功张数, 跳过张数, 失败张数)
    """
    total_success = 0
    total_skipped = 0
    total_fail = 0
    selected_count = len(selected_indices)

    # 逐个课件处理
    for order, idx in enumerate(selected_indices, 1):
        name = titles[idx]
        print(f"\n========== [{order}/{selected_count}] {name} ==========")

        # ---- 第一步：获取该课件的所有图片网址 ----
        urls = get_slide_urls(page, idx)
        if not urls:
            print(f"  [跳过] 未找到幻灯片图片（可能该课件无内容或加载失败）")
            continue

        print(f"  发现 {len(urls)} 张幻灯片")

        # ---- 第二步：创建保存图片的文件夹 ----
        # 课件名里可能有 \ / : * ? " < > | 这些不能当文件夹名字的字符，替换掉
        safe_name = re.sub(r'[\\/:*?"<>|]', '_', name)
        dir_path = os.path.join(ASSETS_DIR, safe_name)
        os.makedirs(dir_path, exist_ok=True)

        # ---- 第三步：逐个下载图片（带进度条） ----
        success = 0
        skipped = 0
        fail = 0

        # 如果有 tqdm 就用进度条，否则回退到简化的逐行打印
        if TQDM_AVAILABLE:
            pbar = tqdm(total=len(urls), desc=f"  {safe_name}", unit="张",
                        bar_format="{desc:%s} {n_fmt}/{total_fmt} {bar} [{elapsed}]")
            for i, url in enumerate(urls):
                filename = f"{safe_name}-{i+1}.jpg"
                outpath = os.path.join(dir_path, filename)
                result = download_slide(page, url, outpath)
                if result == "ok":
                    success += 1
                elif result == "skipped":
                    skipped += 1
                    pbar.set_postfix_str("跳过")
                else:
                    fail += 1
                    pbar.set_postfix_str(f"失败:{result}")
                pbar.update(1)
            pbar.close()
        else:
            for i, url in enumerate(urls):
                filename = f"{safe_name}-{i+1}.jpg"
                outpath = os.path.join(dir_path, filename)
                result = download_slide(page, url, outpath)
                if result == "ok":
                    size = os.path.getsize(outpath)
                    print(f"    [{i+1}/{len(urls)}] {filename} [下载]  OK ({size:,} bytes)")
                    success += 1
                elif result == "skipped":
                    size = os.path.getsize(outpath)
                    print(f"    [{i+1}/{len(urls)}] {filename} [OK] 已存在（{size:,} bytes）")
                    skipped += 1
                else:
                    print(f"    [{i+1}/{len(urls)}] {filename} [失败] {result}")
                    fail += 1

        # 统计文件夹里总共多少文件
        file_count = len([f for f in os.listdir(dir_path)
                          if os.path.isfile(os.path.join(dir_path, f))])
        print(f"  [完成] {file_count} 张 -> {name}  （本批: [OK]{success} / [跳过]{skipped} / [失败]{fail}）")

        # ---- 第四步（可选）：下载完自动合成 PPTX ----
        if auto_pptx and success > 0 and PPTX_AVAILABLE:
            print(f"  [PPT] 正在自动合成为 PPTX...")
            out, pages, deduped = jpgs_to_pptx(dir_path, dedup=True)
            if out and out != "exists" and pages:
                print(f"  [PPT] 自动合成完成：{pages} 页" +
                      (f"（去重 {deduped} 张）" if deduped else ""))
            elif out == "exists":
                print(f"  [PPT] 已有 PPTX，跳过合成")
            else:
                print(f"  [PPT] 合成失败或无有效图片")

        total_success += success
        total_skipped += skipped
        total_fail += fail

    return total_success, total_skipped, total_fail


# ============================================================
# PPT 合成功能 —— 把下载好的 JPG 图片拼成 PPTX 文件
# 需要先装 python-pptx：pip install python-pptx
# ============================================================

def get_image_hash(filepath):
    """
    计算一张图片的 MD5 "指纹"。
    两张内容一模一样的图片，MD5 值也一模一样。
    用来判断两张图是不是重复的。
    """
    h = hashlib.md5()
    with open(filepath, "rb") as f:
        # 大文件分块读取，防止内存爆炸
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def natural_sort_key(text):
    """
    自然排序：让文件名里的数字按数值大小排序，而不是按字母顺序。
    比如：精馏-2.jpg < 精馏-10.jpg （而不是 "10" < "2"）
    """
    return [int(c) if c.isdigit() else c.lower() for c in re.split(r'(\d+)', text)]


def jpgs_to_pptx(folder_path, output_path=None, dedup=True, force=False):
    """
    把一个课件文件夹里的 JPG/PNG 图片按顺序合成一个 PPTX 文件。
    每张图片就是一页幻灯片。

    参数:
        folder_path: 课件图片所在的文件夹路径
        output_path: 输出的 .pptx 文件路径（默认放到课件文件夹里）
        dedup:       是否去重（连续相同的图片只留一张，默认开）
        force:       如果已有 PPTX 是否覆盖（默认不覆盖）

    返回:
        (输出路径, 有效页数, 去重张数) 或 (None, 0, 0) 表示失败
    """
    if not PPTX_AVAILABLE:
        print("[失败] 请先安装 python-pptx：pip install python-pptx")
        return None, 0, 0

    # 如果没有指定输出路径，默认放到课件文件夹里，用课件名命名
    if not output_path:
        folder_name = os.path.basename(folder_path)
        safe_name = re.sub(r'[\\/:*?"<>|]', '_', folder_name)
        output_path = os.path.join(folder_path, f"{safe_name}.pptx")

    # 如果 PPTX 已经存在且没要求强制覆盖，就跳过
    if os.path.exists(output_path) and not force:
        return "exists", 0, 0

    # ---- 收集课件文件夹里的所有图片，按文件名排序 ----
    image_files = sorted([
        f for f in os.listdir(folder_path)
        if f.lower().endswith((".jpg", ".jpeg", ".png"))
    ], key=natural_sort_key)
    if not image_files:
        return None, 0, 0

    # ---- 去重：连续一样的图片只保留第一张 ----
    # 雨课堂可能会把同一张 PPT 重复发多次，去掉免得 PPTX 里一堆重复页
    selected = []
    dedup_count = 0
    prev_hash = None
    for fname in image_files:
        fpath = os.path.join(folder_path, fname)
        if os.path.getsize(fpath) < 1000:
            continue  # 太小的文件可能是无效图片
        if dedup:
            cur_hash = get_image_hash(fpath)
            if prev_hash is not None and cur_hash == prev_hash:
                dedup_count += 1
                continue  # 和上一张一样，跳过
            prev_hash = cur_hash
        selected.append(fpath)

    if not selected:
        return None, 0, 0

    # ---- 创建 PPTX 文件 ----
    prs = Presentation()
    prs.slide_width = Inches(13.333)   # 16:9 宽屏
    prs.slide_height = Inches(7.5)

    # 找一个空白布局（没有占位符的那种），这样图片可以铺满整页
    blank_layout = None
    for layout in prs.slide_layouts:
        if not layout.placeholders:
            blank_layout = layout
            break
    if blank_layout is None:
        blank_layout = prs.slide_layouts[-1]  # 实在找不到就用最后一个布局

    slide_w = prs.slide_width
    slide_h = prs.slide_height
    margin = Inches(0.1)                  # 页面边距
    max_w = slide_w - 2 * margin          # 图片最大宽度
    max_h = slide_h - 2 * margin          # 图片最大高度

    # 每张图片生成一页幻灯片
    for img_path in selected:
        slide = prs.slides.add_slide(blank_layout)
        # 保持图片原始宽高比，居中显示
        if PIL_AVAILABLE:
            with Image.open(img_path) as img:
                orig_w, orig_h = img.size
            scale = min(max_w / orig_w, max_h / orig_h)
            draw_w = int(orig_w * scale)
            draw_h = int(orig_h * scale)
            offset_x = int((slide_w - draw_w) / 2)
            offset_y = int((slide_h - draw_h) / 2)
        else:
            # 没有 PIL 库的话就直接拉伸到全屏（可能会变形）
            draw_w = max_w
            draw_h = max_h
            offset_x = margin
            offset_y = margin
        slide.shapes.add_picture(img_path, offset_x, offset_y, draw_w, draw_h)

    prs.save(output_path)
    return output_path, len(selected), dedup_count


def batch_jpgs_to_pptx(assets_dir, dedup=True, force=False):
    """
    批量合成：把 assets/课件/ 下每个课件文件夹都合成一个 PPTX。
    相当于对每个文件夹调用一次 jpgs_to_pptx()。
    """
    folders = sorted([
        f for f in os.listdir(assets_dir)
        if os.path.isdir(os.path.join(assets_dir, f))
    ])
    if not folders:
        print("[跳过] assets/课件/ 下没有课件文件夹")
        return []

    results = []
    total_pages = 0
    total_dedup = 0
    ok = 0
    skipped = 0

    label = "强制重新合成" if force else "跳过已有"
    print(f"\n[PPT] 批量合成 PPTX，共 {len(folders)} 个课件（{label}）\n")
    for name in folders:
        fpath = os.path.join(assets_dir, name)
        print(f"  [{name}]", end=" ", flush=True)
        out, pages, deduped = jpgs_to_pptx(fpath, dedup=dedup, force=force)
        if out == "exists":
            print("[跳过] 已有 PPTX")
            skipped += 1
        elif out and pages:
            print(f"[OK] {pages} 页" + (f"（去重 {deduped} 张）" if deduped else ""))
            total_pages += pages
            total_dedup += deduped
            ok += 1
            results.append({"name": name, "path": out, "pages": pages, "deduped": deduped})
        else:
            print("[跳过] 无有效图片")

    print(f"\n[PPT] 完成：{ok} 个合成，{skipped} 个跳过，共 {total_pages} 页"
          + (f"，去重 {total_dedup} 张重复图片" if total_dedup else ""))
    return results


def check_pptx_status(assets_dir):
    """
    检查哪些课件已经有 PPTX 了，哪些还没有。
    用来跑 --check-pptx 参数时显示一目了然的状态。
    """
    folders = sorted([
        f for f in os.listdir(assets_dir)
        if os.path.isdir(os.path.join(assets_dir, f))
    ])
    has_pptx = 0
    missing = []
    for name in folders:
        fpath = os.path.join(assets_dir, name)
        safe = re.sub(r'[\\/:*?"<>|]', '_', name)
        pptx_path = os.path.join(fpath, f"{safe}.pptx")
        if os.path.exists(pptx_path):
            has_pptx += 1
            size = os.path.getsize(pptx_path)
            print(f"  [V] {name}  ({size // 1024} KB)")
        else:
            missing.append(name)
            print(f"  [ ] {name}  (无 PPTX)")
    print(f"\n[PPT] {has_pptx}/{len(folders)} 个课件已有 PPTX，{len(missing)} 个待合成")
    return missing


# ============================================================
# 日志输出（同时写终端和日志文件）
# ============================================================

class _Tee:
    """同时向多个文件/流写入数据。
    替换 sys.stdout 后，所有 print() 调用自动同时输出到终端和日志文件。"""
    def __init__(self, *files):
        self.files = files
    def write(self, data):
        for f in self.files:
            try:
                f.write(data)
                f.flush()
            except Exception:
                pass
    def flush(self):
        for f in self.files:
            try:
                f.flush()
            except Exception:
                pass


def setup_logging():
    """创建 _logs/ 目录，用 Tee 将所有 print 输出同时写入日志文件。"""
    log_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_logs")
    os.makedirs(log_dir, exist_ok=True)
    log_path = os.path.join(log_dir, f"yuketang_{time.strftime('%Y%m%d_%H%M%S')}.log")
    log_file = open(log_path, "w", encoding="utf-8")
    sys.stdout = _Tee(sys.stdout, log_file)
    return log_path


def validate_course_url(url):
    """
    检查课程 URL 格式是否合法。
    只做基本检查：必须是 http/https，且包含有效的课程路径格式。
    """
    if not url:
        return False
    if not url.startswith(("http://", "https://")):
        print(f"[警告] URL 必须以 http:// 或 https:// 开头，当前值：{url[:50]}")
        return False
    if "yuketang.cn" not in url:
        print(f"[警告] URL 域名不是 yuketang.cn，可能不是有效的雨课堂链接")
    # 检查是否包含有效的课程路径（/studentLog/数字）
    if not re.search(r'/studentLog/\d+', url):
        print(f"[警告] URL 缺少课程路径（/studentLog/数字），格式可能不正确")
        print(f"  有效格式示例：https://www.yuketang.cn/v2/web/studentLog/123456?classroom_id=123456")
        return False
    return True


# ============================================================
# 主入口 —— 命令行参数解析 + 程序主流程
# ============================================================

def main():
    log_path = setup_logging()
    print(f"[日志] 日志文件：{log_path}")
    # ---- 解析命令行参数 ----
    # argparse 就是帮你处理 python 脚本.py --xxx --yyy 这些东西的库
    parser = argparse.ArgumentParser(
        description="雨课堂课件 PPT 图片下载脚本",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "示例：\n"
            "  %(prog)s --version                       显示版本号\n"
            "  %(prog)s --url <课程URL>               交互模式，显示列表后选择下载\n"
            "  %(prog)s --url <课程URL> --list        仅列出课件，不下载\n"
            "  %(prog)s --url <课程URL> --all         下载全部课件\n"
            "  %(prog)s --url <课程URL> --indices 0 2 5  下载编号为 0、2、5 的课件\n"
            "  %(prog)s --url <课程URL> --name 课件名   下载名称含关键词的课件\n"
            "  %(prog)s --pick                       交互选课：先选择课程再下载课件\n"
            "  %(prog)s --pick --all                 交互选课后下载全部课件\n"
            "  %(prog)s --profile 账号A              使用独立浏览器配置（换号登录）\n"
            "  %(prog)s --connect                    连接到已开启调试端口的浏览器（复用登录状态）\n"
            "  %(prog)s --connect --port 9223        指定调试端口\n"
            "  %(prog)s --browser chrome             使用 Chrome 而不是 Edge（macOS/Linux 用）\n"
            "  %(prog)s --url <课程URL> --all --auto-pptx  下载全部 + 自动合成 PPTX\n"
        ),
    )
    # 各种命令行参数的说明
    parser.add_argument("--version", action="version",
                        version=f"%(prog)s {__version__}",
                        help="显示版本号并退出")
    parser.add_argument("--list", action="store_true", help="仅列出所有课件，不下载")
    parser.add_argument("--all", action="store_true", help="下载全部课件")
    parser.add_argument("--indices", nargs="+", type=int,
                        help="按编号下载，如 --indices 0 2 5")
    parser.add_argument("--name", type=str,
                        help="按名称关键词匹配，如 --name 精馏")
    parser.add_argument("--to-pptx", type=str, nargs="?",
                        const="__all__",
                        help="将已下载的 JPG 合成为 PPTX。"
                             "不指定参数则合成全部课件；指定关键词则仅合成匹配的课件")
    parser.add_argument("--check-pptx", action="store_true",
                        help="检查哪些课件已有 PPTX 文件")
    parser.add_argument("--url", type=str, default=None,
                        help="课程页面 URL（使用 --pick 时无需此参数）")
    parser.add_argument("--pick", action="store_true",
                        help="交互选课：打开课程列表页，用户点击要下载的课程后自动扫描")
    parser.add_argument("--profile", type=str, default="default",
                        help="浏览器配置文件名称，不同账号用不同 profile（如 --profile 账号A）")
    parser.add_argument("--connect", action="store_true",
                        help="连接到已开启调试端口的浏览器（复用登录状态）")
    parser.add_argument("--port", type=int, default=9222,
                        help="调试端口号（与 --connect 配合，默认 9222）")
    parser.add_argument("--browser", type=str, default=None,
                        help="浏览器引擎：msedge 或 chrome（默认自动检测，Windows 用 Edge，其他系统用 Chrome）")
    parser.add_argument("--auto-pptx", action="store_true",
                        help="下载完成后自动合成为 PPTX")
    parser.add_argument("--force", action="store_true",
                        help="与 --to-pptx 配合使用：强制重新合成，覆盖已有 PPTX")
    args = parser.parse_args()  # 这里才真正解析用户敲的参数

    # ---- PPTX 合成模式（不需要打开浏览器） ----
    # 如果用户只是想合成 PPTX，直接走这里，不启动浏览器
    if args.check_pptx:
        print("[PPT] 检查各课件 PPTX 状态...\n")
        check_pptx_status(ASSETS_DIR)
        return

    if args.to_pptx is not None:
        if not PPTX_AVAILABLE:
            print("[失败] 请先安装 python-pptx：pip install python-pptx")
            return
        if args.to_pptx == "__all__":
            # --to-pptx 不带参数 → 全部合成
            batch_jpgs_to_pptx(ASSETS_DIR, dedup=True, force=args.force)
        else:
            # --to-pptx 关键词 → 只合成匹配关键词的课件
            matched = []
            all_folders = sorted([
                f for f in os.listdir(ASSETS_DIR)
                if os.path.isdir(os.path.join(ASSETS_DIR, f))
            ])
            for name in all_folders:
                if args.to_pptx in name:
                    matched.append(name)
            if not matched:
                print(f"[失败] 未找到名称包含「{args.to_pptx}」的课件文件夹")
                print(f"  当前可用课件文件夹：")
                for f in all_folders:
                    has = " [V]" if os.path.exists(
                        os.path.join(ASSETS_DIR, f, re.sub(r'[\\/:*?"<>|]', '_', f) + ".pptx")
                    ) else ""
                    print(f"    - {f}{has}")
                return
            for name in matched:
                fpath = os.path.join(ASSETS_DIR, name)
                print(f"\n[PPT] 合成：{name}")
                out, pages, deduped = jpgs_to_pptx(fpath, dedup=True, force=args.force)
                if out == "exists":
                    print("  [跳过] 已有 PPTX（使用 --force 覆盖）")
                elif out and pages:
                    print(f"  [OK] {pages} 页（去重 {deduped} 张）-> {out}")
                else:
                    print("  [跳过] 无有效图片")
        return  # 干完 PPTX 的事就退出，不往下走了

    # ---- 下载模式（需要打开浏览器） ----
    context = None          # Playwright 浏览器上下文，用来关闭清理
    browser_ctx = None      # 浏览器上下文的引用，用于 --pick 模式检测新标签页
    try:
        with sync_playwright() as pw:
            # ---- 确定用什么浏览器 ----
            # 优先级：--browser 参数 > 配置文件 BROWSER_CHANNEL > 自动检测
            browser_channel = args.browser or BROWSER_CHANNEL

            # ---- 启动/连接浏览器 ----
            # 两种方式：
            #   --connect  → 连到用户已经打开的浏览器（不会关闭用户的浏览器）
            #   不加 --connect → 脚本自己启动一个浏览器窗口
            browser_name = "Edge" if browser_channel == "msedge" else "Chrome"

            if args.connect:
                # 方式 A：连接到已打开的浏览器（通过 Chrome DevTools Protocol 调试端口）
                # 好处：用户已经登录了雨课堂，脚本直接复用登录状态
                print(f"[连接] 正在连接到已打开的 {browser_name} 浏览器...")
                if browser_channel == "msedge":
                    print("  请确保 Edge 已通过以下命令启动：")
                    print(f"    Windows: start msedge --remote-debugging-port={args.port}")
                    print(f"    macOS:   /Applications/Microsoft\\ Edge.app/Contents/MacOS/Microsoft\\ Edge --remote-debugging-port={args.port}")
                    print(f"    Linux:   microsoft-edge --remote-debugging-port={args.port}")
                else:
                    print("  请确保 Chrome 已通过以下命令启动：")
                    print(f"    Windows: start chrome --remote-debugging-port={args.port}")
                    print(f"    macOS:   /Applications/Google\\ Chrome.app/Contents/MacOS/Google\\ Chrome --remote-debugging-port={args.port}")
                    print(f"    Linux:   google-chrome --remote-debugging-port={args.port}")
                try:
                    browser = pw.chromium.connect_over_cdp(f"http://localhost:{args.port}")
                except Exception as e:
                    print(f"[失败] 连接 {browser_name} 失败：{e}")
                    print("  解决方法：")
                    print(f"  1. 关闭所有 {browser_name} 窗口")
                    print(f"  2. 按上面的命令以调试模式启动")
                    print(f"  3. 在打开的浏览器中登录雨课堂并进入课程页面")
                    print(f"  4. 重新运行本脚本")
                    return
                # 拿到浏览器已有的标签页，不关用户的浏览器
                browser_ctx = browser.contexts[0] if browser.contexts else browser.new_context()
                pages = browser_ctx.pages
                page = pages[0] if pages else browser_ctx.new_page()
                print(f"[OK] 已连接到 {browser_name}（{len(pages)} 个标签页）")
            else:
                # 方式 B：脚本自己启动浏览器
                # 根据 --profile 使用不同的用户数据目录，不同账号的 cookie 互不干扰
                user_data_dir = os.path.join(BASE_USER_DATA_DIR, args.profile)
                if args.profile != "default":
                    print(f"[配置] 使用独立配置文件「{args.profile}」（目录: _browser_profile/{args.profile}）")
                print(f"[启动] 启动 {browser_name} 浏览器...")
                # launch_persistent_context = 启动浏览器 + 自动保存登录状态
                # 下次再用同一个 --profile 打开，之前的登录信息还在
                context = pw.chromium.launch_persistent_context(
                    user_data_dir=user_data_dir,
                    channel=browser_channel,
                    headless=False,                    # 显示浏览器窗口（不隐藏）
                    viewport={"width": 1280, "height": 800},
                    locale="zh-CN",
                    args=[
                        "--no-first-run",              # 跳过首次运行向导（不然启动慢）
                        "--disable-sync",              # 禁用浏览器同步（加速启动）
                        "--disable-background-networking",  # 禁止后台联网（省时间）
                        "--disable-default-apps",      # 跳过默认应用检查
                    ],
                )
                pages = context.pages
                page = pages[0] if pages else context.new_page()
                browser_ctx = context

            # ---- 确定要访问哪个课程 ----
            # 优先级：--pick（用户手动点选） > --url（参数指定） > 默认 URL
            if args.pick:
                course_url = pick_course(page, browser_ctx)
                if not validate_course_url(course_url):
                    print("[失败] 捕获的课程 URL 格式异常，请重试")
                    return
            else:
                if args.url:
                    course_url = args.url
                elif DEFAULT_COURSE_URL:
                    course_url = DEFAULT_COURSE_URL
                else:
                    print("[失败] 请通过 --url 参数指定课程 URL，或使用 --pick 交互选课")
                    return

                # 检查 URL 格式是否合法
                if not validate_course_url(course_url):
                    print("[失败] 课程 URL 格式无效，请检查后重试")
                    return

                print(f"[网络] 正在访问雨课堂...")
                page.goto(course_url, timeout=NAVIGATE_TIMEOUT * 1000, wait_until="domcontentloaded")
                # 检查是否需要登录，需要的话等用户扫码
                wait_for_login(page)

            # ---- 扫描课件列表 ----
            print(f"[搜索] 正在扫描课件列表...")
            titles = get_courseware_list(page)

            if not titles:
                print("[失败] 未找到课件列表，请检查页面是否正常加载")
                return

            # 检查哪些课件已经下载过了，显示状态
            downloaded_status = get_downloaded_status(ASSETS_DIR, titles)
            display_courseware_list(titles, downloaded_status)

            # --list 模式：只显示列表，不下载
            if args.list:
                print("\n[列表] 列表显示完毕（--list 模式，未下载）")
                return

            # ---- 确定要下载哪些课件 ----
            selected = []

            if args.all:
                selected = list(range(len(titles)))        # 全部下载
            elif args.indices:
                selected = [i for i in args.indices if 0 <= i < len(titles)]
                if len(selected) < len(args.indices):
                    print(f"  [!] 部分编号超出范围（有效范围 0-{len(titles)-1}），已自动过滤")
            elif args.name:
                keyword = args.name
                for i, name in enumerate(titles):
                    if keyword in name:
                        selected.append(i)
                if not selected:
                    print(f"  [失败] 未找到名称包含 '{keyword}' 的课件")
                    return
                print(f"  [搜索] 关键词 '{keyword}' 匹配到 {len(selected)} 个课件")
            else:
                # 交互模式：啥参数都没给，让用户自己选
                print("\n" + "-" * 50)
                print("[选择] 请选择要下载的课件：")
                print("  1) 输入编号：0 2 5 8（空格分隔）")
                print("  2) 输入关键词：精馏 吸收")
                print("  3) all → 全部下载")
                print("  4）回车 → 重新显示列表")
                print("-" * 50)

                while True:
                    user_input = input("\n> ").strip()
                    if user_input == "":
                        display_courseware_list(titles, downloaded_status)
                        continue
                    selected = parse_selection(user_input, titles)
                    if selected:
                        break

            if not selected:
                print("[失败] 未选择任何课件，退出")
                return

            # ---- 开始正式下载 ----
            print(f"\n[下载] 开始下载 {len(selected)} 个课件...")
            start_time = time.time()

            success, skipped, fail = download_courseware(page, titles, selected, auto_pptx=args.auto_pptx)

            elapsed = time.time() - start_time
            minutes = int(elapsed // 60)
            seconds = int(elapsed % 60)

            # 打印下载总结
            print("\n" + "=" * 50)
            print("[下载]  下载完成！")
            print(f"  [OK] 成功：{success} 张")
            print(f"  [跳过] 跳过：{skipped} 张（已存在）")
            print(f"  [失败] 失败：{fail} 张")
            print(f"  [耗时]  用时：{minutes}分{seconds}秒")
            print("=" * 50)

            # 如果没用 --auto-pptx，提示用户可以用这个命令合成 PPTX
            if success:
                if not args.auto_pptx:
                    print("\n[提示] 下载完成！可用以下命令将 JPG 合成为 PPTX：")
                    print("  python 雨课堂ppt下载脚本.py --to-pptx        全部合成")
                    print("  python 雨课堂ppt下载脚本.py --to-pptx 精馏   仅合成匹配的课件")
                    print("  python 雨课堂ppt下载脚本.py --check-pptx     查看合成进度")
                    print("  python 雨课堂ppt下载脚本.py --auto-pptx      下载时自动合成")
    except KeyboardInterrupt:
        # 用户按了 Ctrl+C
        print("\n[中断] 用户取消操作")
    finally:
        # 清理：关闭浏览器（但如果是 --connect 模式，不关用户自己的浏览器）
        if context is not None:
            try:
                context.close()
            except Exception:
                pass


if __name__ == "__main__":
    # 这行的意思是：只有直接运行这个脚本时才执行 main()
    # 如果被别的文件 import 了，不会自动运行
    main()
