#!/usr/bin/env python3
"""
AI Desktop Assistant — 桌面AI助手
====================================
Three core functions in one Gradio interface:
  Tab 1 — Smart Note Organization (Text -> Word)
  Tab 2 — Screenshot OCR & Q&A
  Tab 3 — Adaptive Quiz (AI Examiner)

Plus a floating AI agent window (tkinter):
  global hotkey (default ctrl+alt+a) → copies selected text / files → AI
  summarizes, answers questions, and can call tools:
  web search (Bing), open links, save/read Word & PDF documents,
  long-term memory (remember tool, stored on D:).
  ctrl+alt+t → instant translation popup for selected text.
  System tray icon: show window / open full UI / quit.
  Conversations persist on D: and are restored on restart.

Usage:
    python app.py            # 完整模式：悬浮窗 + 网页界面
    python app.py --no-web   # 轻量模式：仅悬浮窗

Environment variables (optional):
    OPENAI_API_KEY   — Your API key
    OPENAI_BASE_URL  — API base URL (default: https://api.openai.com/v1)
    AI_MODEL         — Model name (default: gpt-4o)
    HOTKEY           — Global hotkey to summon the agent window
                       (default: ctrl+alt+a; set to "none" to disable, Windows only)
    HOTKEY_TRANSLATE — Global hotkey for instant translation
                       (default: ctrl+alt+t; set to "none" to disable, Windows only)
"""

import os
import re
import sys
import io
import json
import time
import queue
import threading
import webbrowser
import importlib.metadata
from pathlib import Path
from typing import Optional, Generator

from openai import OpenAI
from docx import Document
from docx.shared import Pt, Inches
from PIL import ImageGrab
import gradio as gr

# ---------------------------------------------------------------------------
# Paths & globals
# ---------------------------------------------------------------------------
OUTPUT_DIR = Path(__file__).resolve().parent
API_KEY = os.environ.get("OPENAI_API_KEY", "")
BASE_URL = os.environ.get("OPENAI_BASE_URL", "https://api.openai.com/v1")
MODEL = os.environ.get("AI_MODEL", "gpt-4o")
APP_TITLE = "AI 桌面助手"
HOTKEY_DEFAULT = "ctrl+alt+a"
TRANSLATE_HOTKEY_DEFAULT = "ctrl+alt+t"

# 对话与记忆都存 D 盘（不写 C 盘）
MEMORY_FILE = OUTPUT_DIR / "memory.md"           # AI 长期记忆（remember 工具写入）
CHAT_STATE_FILE = OUTPUT_DIR / "chat_state.json"  # 最近一次会话（重启恢复）
CHAT_LOG_FILE = OUTPUT_DIR / "会话记录.md"         # 完整问答日志（追加）
CONFIG_FILE = OUTPUT_DIR / "config.json"          # API 设置持久化（Key/URL/Model）

# 悬浮窗实例引用（由 __main__ 注入）：把网页端区域截图请求转发到主线程执行，
# 避免在 Gradio 回调线程里再 new Tk() 与主线程的 Tk mainloop 冲突。
_AGENT = None

# Gradio 临时文件也放 D 盘（不写 C 盘）
os.environ.setdefault("GRADIO_TEMP_DIR", str(OUTPUT_DIR / ".gradio_tmp"))

# Lazy-loaded OCR instance
_ocr = None
_OCR_V3 = False  # PaddleOCR 3.x 起 API 与 2.x 不同


# ============================================================================
#   AI Client
# ============================================================================

_client = None   # OpenAI client 单例；save_settings 改配置后置空重建


def _get_client():
    global _client
    if _client is None:
        _client = OpenAI(api_key=API_KEY, base_url=BASE_URL, timeout=60)
    return _client


def _load_config():
    """启动时从 config.json 读回上次保存的 API 设置（优先级高于环境变量默认值）。"""
    global API_KEY, BASE_URL, MODEL
    try:
        if CONFIG_FILE.exists():
            data = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
            if data.get("api_key"):
                API_KEY = data["api_key"]
            if data.get("base_url"):
                BASE_URL = data["base_url"]
            if data.get("model"):
                MODEL = data["model"]
    except Exception as e:
        print(f"[配置加载失败] {e}")


def _save_config():
    """把当前 API 设置写到 config.json，下次启动自动恢复。"""
    try:
        CONFIG_FILE.write_text(json.dumps(
            {"api_key": API_KEY, "base_url": BASE_URL, "model": MODEL},
            ensure_ascii=False, indent=1), encoding="utf-8")
    except Exception as e:
        print(f"[配置保存失败] {e}")


_load_config()   # 模块加载即读回上次设置


def _call_ai(messages: list, temperature: float = 0.7,
             max_tokens: int = 4096) -> str:
    """Common AI API call — returns response text or error string."""
    if not API_KEY:
        return "[错误] 请先在「API 设置」面板中填写 API Key。"

    client = _get_client()
    try:
        resp = client.chat.completions.create(
            model=MODEL,
            messages=messages,
            temperature=temperature,
            max_tokens=max_tokens,
        )
        return resp.choices[0].message.content
    except Exception as e:
        return f"[API 调用失败] {e}"


def _stream_ai(messages: list, temperature: float = 0.7,
               max_tokens: int = 4096) -> Generator[str, None, None]:
    """Streaming AI call — yields partial response text."""
    if not API_KEY:
        yield "[错误] 请先在「API 设置」面板中填写 API Key。"
        return

    client = _get_client()
    try:
        stream = client.chat.completions.create(
            model=MODEL,
            messages=messages,
            temperature=temperature,
            max_tokens=max_tokens,
            stream=True,
        )
        acc = ""
        for chunk in stream:
            delta = chunk.choices[0].delta.content
            if delta:
                acc += delta
                yield acc
    except Exception as e:
        yield f"[API 调用失败] {e}"


# ============================================================================
#   Screenshot
# ============================================================================

def capture_full_screen():
    """Capture the full screen, return PIL Image."""
    try:
        return ImageGrab.grab()
    except Exception:
        return None


def capture_area():
    """Let user drag-select a screen region with tkinter, return PIL Image.

    Falls back to full-screen capture when tkinter is unavailable.
    """
    try:
        import tkinter as tk
    except ImportError:
        return capture_full_screen()

    coords = {"x1": 0, "y1": 0, "x2": 0, "y2": 0}
    rect_id = [None]

    root = tk.Tk()
    root.attributes("-fullscreen", True)
    root.attributes("-alpha", 0.25)
    root.configure(bg="grey")
    root.attributes("-topmost", True)

    canvas = tk.Canvas(root, cursor="cross", bg="grey", highlightthickness=0)
    canvas.pack(fill=tk.BOTH, expand=True)

    # Hint label
    hint = tk.Label(
        root, text="🖱 拖拽鼠标框选截图区域  |  按 ESC 取消",
        font=("Microsoft YaHei", 14), fg="white", bg="#222222",
        padx=20, pady=8,
    )
    hint.place(relx=0.5, rely=0.03, anchor="n")

    def _down(event):
        coords["x1"], coords["y1"] = event.x, event.y

    def _drag(event):
        if rect_id[0] is not None:
            canvas.delete(rect_id[0])
        rect_id[0] = canvas.create_rectangle(
            coords["x1"], coords["y1"], event.x, event.y,
            outline="#FF3333", width=2, dash=(6, 4),
        )

    def _up(event):
        coords["x2"], coords["y2"] = event.x, event.y
        root.quit()

    canvas.bind("<Button-1>", _down)
    canvas.bind("<B1-Motion>", _drag)
    canvas.bind("<ButtonRelease-1>", _up)
    root.bind("<Escape>", lambda e: root.quit())

    root.mainloop()
    try:
        root.destroy()
    except Exception:
        pass

    x1, y1, x2, y2 = coords["x1"], coords["y1"], coords["x2"], coords["y2"]

    if abs(x2 - x1) < 15 or abs(y2 - y1) < 15:
        return None  # too small — caller will warn

    bbox = (min(x1, x2), min(y1, y2), max(x1, x2), max(y1, y2))
    return ImageGrab.grab(bbox=bbox)


def do_screenshot(mode: str):
    """Perform screenshot (full/area), return (PIL Image | None, status_msg).

    区域截图的拖拽选框依赖 Tk。Gradio 按钮回调跑在自己的线程池里，
    而主线程已经在跑悬浮窗的 Tk mainloop，不能跨线程再 new Tk()。
    这里把选框请求转发到悬浮窗主线程执行，用 Event 同步等结果。
    """
    if mode == "area":
        if _AGENT is not None:
            import threading
            done = threading.Event()
            holder: dict = {}
            _AGENT.pending.put(("area_shot", holder, done))
            if done.wait(timeout=60):
                img = holder.get("img")
                if img is None:
                    return None, holder.get("err", "⚠️ 选择区域太小，请重新截取")
                return img, f"✅ 区域截图完成  ({img.size[0]}×{img.size[1]})"
            return None, "⚠️ 截图超时，请重试"
        # 没有悬浮窗时降级为本线程自建 Tk（一般走不到）
        img = capture_area()
        if img is None:
            return None, "⚠️ 选择区域太小，请重新截取"
        return img, f"✅ 区域截图完成  ({img.size[0]}×{img.size[1]})"
    else:
        img = capture_full_screen()
        if img is None:
            return None, "❌ 截图失败"
        return img, f"✅ 全屏截图完成  ({img.size[0]}×{img.size[1]})"


# ============================================================================
#   Global Hotkey & Clipboard (Windows) — 全局快捷键 + 剪贴板
# ============================================================================

if sys.platform == "win32":
    import ctypes
    from ctypes import wintypes

    _user32 = ctypes.windll.user32
    _kernel32 = ctypes.windll.kernel32

    MOD_ALT = 0x0001
    MOD_CONTROL = 0x0002
    MOD_SHIFT = 0x0004
    MOD_WIN = 0x0008
    WM_HOTKEY = 0x0312
    SW_RESTORE = 9
    VK_MENU = 0x12
    VK_CONTROL = 0x11
    VK_C = 0x43
    CF_UNICODETEXT = 13
    CF_HDROP = 15

    # 句柄是 64 位的，必须显式声明类型，否则会被截断成 32 位
    _user32.GetClipboardData.argtypes = [ctypes.c_uint]
    _user32.GetClipboardData.restype = wintypes.HANDLE
    _kernel32.GlobalLock.argtypes = [wintypes.HANDLE]
    _kernel32.GlobalLock.restype = ctypes.c_void_p
    _kernel32.GlobalUnlock.argtypes = [wintypes.HANDLE]
    _kernel32.GlobalAlloc.argtypes = [ctypes.c_uint, ctypes.c_size_t]
    _kernel32.GlobalAlloc.restype = ctypes.c_void_p
    _user32.SetClipboardData.argtypes = [ctypes.c_uint, wintypes.HANDLE]
    _user32.SetClipboardData.restype = wintypes.HANDLE

    _MOD_MAP = {"ctrl": MOD_CONTROL, "alt": MOD_ALT, "shift": MOD_SHIFT, "win": MOD_WIN}
    _VK_MAP = {ch: ord(ch.upper()) for ch in "abcdefghijklmnopqrstuvwxyz0123456789"}
    _VK_MAP.update({f"f{i}": 0x6F + i for i in range(1, 13)})  # F1~F12

    def _parse_hotkey(hotkey: str) -> tuple:
        """解析 "ctrl+alt+a" → (修饰键掩码, 虚拟键码)"""
        mods, vk = 0, None
        for part in (p.strip().lower() for p in hotkey.split("+")):
            if part in _MOD_MAP:
                mods |= _MOD_MAP[part]
            elif part in _VK_MAP:
                vk = _VK_MAP[part]
            else:
                raise ValueError(f"无法识别的快捷键按键: {part}")
        if vk is None:
            raise ValueError(f"快捷键缺少主按键，例如 {HOTKEY_DEFAULT}")
        return mods, vk

    def _find_window_by_title(keyword: str):
        """查找标题包含 keyword 的可见窗口，返回句柄或 None。"""
        found = []

        @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        def _enum(hwnd, _):
            if not _user32.IsWindowVisible(hwnd):
                return True
            length = _user32.GetWindowTextLengthW(hwnd)
            if not length:
                return True
            buf = ctypes.create_unicode_buffer(length + 1)
            _user32.GetWindowTextW(hwnd, buf, length + 1)
            if keyword in buf.value:
                found.append(hwnd)
                return False
            return True

        _user32.EnumWindows(_enum, 0)
        return found[0] if found else None

    def simulate_copy():
        """向前台窗口发送 Ctrl+C，复制其当前选中的内容。"""
        _user32.keybd_event(VK_CONTROL, 0, 0, 0)
        _user32.keybd_event(VK_C, 0, 0, 0)
        _user32.keybd_event(VK_C, 0, 2, 0)
        _user32.keybd_event(VK_CONTROL, 0, 2, 0)

    def get_clipboard_text() -> str:
        """读取剪贴板文本；剪贴板为空或非文本时返回 ""。"""
        if not _user32.OpenClipboard(None):
            return ""
        try:
            h = _user32.GetClipboardData(CF_UNICODETEXT)
            if not h:
                return ""
            p = _kernel32.GlobalLock(h)
            if not p:
                return ""
            try:
                return ctypes.wstring_at(p)
            finally:
                _kernel32.GlobalUnlock(h)
        finally:
            _user32.CloseClipboard()

    def set_clipboard_text(text: str) -> bool:
        """把文本写入剪贴板（用于恢复用户原有剪贴板内容）。"""
        if not _user32.OpenClipboard(None):
            return False
        try:
            _user32.EmptyClipboard()
            size = (len(text) + 1) * 2
            h = _kernel32.GlobalAlloc(0x0002, size)   # GMEM_MOVEABLE
            if not h:
                return False
            p = _kernel32.GlobalLock(h)
            if not p:
                return False
            try:
                ctypes.memmove(p, ctypes.c_wchar_p(text), size)
            finally:
                _kernel32.GlobalUnlock(h)
            _user32.SetClipboardData(CF_UNICODETEXT, h)
            return True
        finally:
            _user32.CloseClipboard()

    def get_clipboard_files() -> list:
        """读取剪贴板中的文件路径列表（CF_HDROP）；没有文件返回 []。"""
        if not _user32.OpenClipboard(None):
            return []
        try:
            h = _user32.GetClipboardData(CF_HDROP)
            if not h:
                return []
            p = _kernel32.GlobalLock(h)
            if not p:
                return []
            try:
                offset = ctypes.c_uint32.from_address(p).value   # DROPFILES.pFiles 在偏移 0
                files = []
                i = p + offset
                while True:
                    j = i
                    while ctypes.c_uint16.from_address(j).value != 0:
                        j += 2
                    if j == i:
                        break   # 连续两个空字符 = 文件列表结束
                    files.append(ctypes.wstring_at(i, (j - i) // 2))
                    i = j + 2
                return files
            finally:
                _kernel32.GlobalUnlock(h)
        finally:
            _user32.CloseClipboard()

    def _summon_app(url: str):
        """已有助手窗口则还原并置顶聚焦，否则新开浏览器标签页。"""
        hwnd = _find_window_by_title(APP_TITLE)
        if hwnd:
            if _user32.IsIconic(hwnd):
                _user32.ShowWindow(hwnd, SW_RESTORE)
            # 后台进程默认无权抢占前台焦点，先模拟一次 Alt 键解除限制
            _user32.keybd_event(VK_MENU, 0, 0, 0)
            _user32.keybd_event(VK_MENU, 0, 2, 0)
            _user32.SetForegroundWindow(hwnd)
        else:
            webbrowser.open(url)

    def _grab_selection() -> tuple:
        """备份剪贴板 → 模拟 Ctrl+C 复制选中内容 → 读取 → 恢复剪贴板。

        返回 (文本, 文件路径列表)。文本为空时才会去读文件。
        轮询等待前台程序完成复制，避免固定 sleep 在慢机器/大文本下漏读。
        """
        original = get_clipboard_text()
        simulate_copy()
        text = ""
        deadline = time.time() + 1.5   # 最多等 1.5s
        while time.time() < deadline:
            time.sleep(0.05)
            cur = get_clipboard_text().strip()
            if cur and cur != original:
                text = cur
                break
            if cur:
                text = cur   # 兜底记录，万一一直没变化也用当前内容
        files = get_clipboard_files() if not text else []
        if original:
            set_clipboard_text(original)   # 不破坏用户原有剪贴板
        return text, files

    def _hotkey_loop(hotkeys: dict, on_trigger):
        """后台线程消息循环：注册多个全局快捷键，收到 WM_HOTKEY 时回调。

        hotkeys: {id: (修饰键掩码, 虚拟键码)}；回调参数为热键 id。
        """
        for hid, (mods, vk) in hotkeys.items():
            if not _user32.RegisterHotKey(None, hid, mods, vk):
                raise OSError(f"快捷键注册失败（id={hid}，可能已被其他程序占用）")
        try:
            msg = wintypes.MSG()
            while _user32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
                if msg.message == WM_HOTKEY:
                    try:
                        on_trigger(msg.wParam)   # wParam 即注册时的 id
                    except Exception as e:
                        print(f"[热键处理失败] {e}")
                _user32.TranslateMessage(ctypes.byref(msg))
                _user32.DispatchMessageW(ctypes.byref(msg))
        finally:
            for hid in hotkeys:
                _user32.UnregisterHotKey(None, hid)

    def start_hotkeys(specs: dict) -> Optional[str]:
        """注册多个全局快捷键，返回 None 或错误信息。

        specs: {名称: (快捷键字符串, 回调函数)}
        """
        hotkeys, handlers = {}, {}
        try:
            for hid, (name, (hotkey, cb)) in enumerate(specs.items(), start=1):
                hotkeys[hid] = _parse_hotkey(hotkey)
                handlers[hid] = cb
        except ValueError as e:
            return str(e)
        threading.Thread(
            target=_hotkey_loop, args=(hotkeys, lambda hid: handlers[hid]()),
            daemon=True,
        ).start()
        return None

else:
    def start_hotkeys(specs: dict) -> str:
        return "当前系统不支持全局快捷键（仅支持 Windows）"


# ============================================================================
#   Agent 工具 — 工具定义与带工具调用的对话流
# ============================================================================

AGENT_TOOLS = [
    {
        "type": "function",
        "function": {
            "name": "web_search",
            "description": "联网搜索。需要最新信息、查证事实或用户的问题超出已知范围时使用。返回标题、链接和摘要。",
            "parameters": {
                "type": "object",
                "properties": {
                    "query": {"type": "string", "description": "搜索关键词"}
                },
                "required": ["query"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "open_link",
            "description": "在默认浏览器中打开网页链接。用户要求打开某个链接时使用。",
            "parameters": {
                "type": "object",
                "properties": {
                    "url": {"type": "string", "description": "完整网址，必须是 http/https"}
                },
                "required": ["url"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "save_notes",
            "description": "把内容保存为 Word 文档。用户要求保存、整理、导出笔记时使用。",
            "parameters": {
                "type": "object",
                "properties": {
                    "title": {"type": "string", "description": "文档标题（用作文件名）"},
                    "content": {"type": "string", "description": "Markdown 格式的笔记内容"}
                },
                "required": ["title", "content"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "remember",
            "description": "把关于用户的长期信息存入记忆（专业、身份、偏好、习惯等）。用户明确要求「记住」，或透露稳定的个人情况时使用。之后每次对话都会带着这些记忆。",
            "parameters": {
                "type": "object",
                "properties": {
                    "content": {"type": "string", "description": "要记住的内容，用一句中文概括"}
                },
                "required": ["content"],
            },
        },
    },
]

TOOL_LABELS = {"web_search": "联网搜索", "open_link": "打开链接",
               "save_notes": "保存 Word", "remember": "记忆"}


def _tool_web_search(query: str) -> str:
    """Bing 网页搜索（免 Key 抓取结果页），返回 JSON 文本。"""
    import html as _html
    import httpx
    headers = {
        "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                       "(KHTML, like Gecko) Chrome/126.0 Safari/537.36"),
    }
    resp = None
    for host in ("https://www.bing.com", "https://cn.bing.com"):
        try:
            resp = httpx.get(f"{host}/search", params={"q": query},
                             headers=headers, timeout=10, follow_redirects=True)
            if resp.status_code == 200:
                break
        except Exception:
            continue
    if resp is None or resp.status_code != 200:
        return "[搜索失败] 网络不可用或搜索引擎暂时无法访问"

    results = []
    for block in re.findall(r'<li class="b_algo".*?</li>', resp.text, re.S)[:5]:
        m = re.search(r'<h2[^>]*><a[^>]*href="([^"]+)"[^>]*>(.*?)</a>', block, re.S)
        if not m:
            continue
        title = _html.unescape(re.sub(r"<[^>]+>", "", m.group(2))).strip()
        p = re.search(r'<p[^>]*>(.*?)</p>', block, re.S)
        snippet = _html.unescape(re.sub(r"<[^>]+>", "", p.group(1))).strip()[:200] if p else ""
        results.append({"title": title, "url": m.group(1), "snippet": snippet})
    if not results:
        return "[无搜索结果] 请换个关键词再试"
    return json.dumps(results, ensure_ascii=False, indent=1)


def _tool_open_link(url: str) -> str:
    if not re.match(r"^https?://", url, re.I):
        return f"[已拒绝] 仅允许打开 http/https 链接：{url}"
    webbrowser.open(url)
    return f"已在浏览器中打开 {url}"


def _tool_save_notes(title: str, content: str) -> str:
    safe = re.sub(r'[\\/:*?"<>|]', "_", title).strip()[:40] or "笔记"
    path = OUTPUT_DIR / f"{safe}.docx"
    markdown_to_docx(content, str(path))
    return f"已保存 Word 文档：{path}"


def _tool_remember(content: str) -> str:
    """把一条长期记忆追加写入 D 盘 memory.md。"""
    content = " ".join(content.strip().split())
    if not content:
        return "[记忆失败] 内容为空"
    try:
        with open(MEMORY_FILE, "a", encoding="utf-8") as f:
            f.write(f"- {time.strftime('%Y-%m-%d %H:%M')} {content}\n")
    except Exception as e:
        return f"[记忆失败] {e}"
    return f"已记住：{content}"


def _run_tool(name: str, args: dict) -> str:
    try:
        if name == "web_search":
            return _tool_web_search(str(args.get("query", "")))
        if name == "open_link":
            return _tool_open_link(str(args.get("url", "")))
        if name == "save_notes":
            return _tool_save_notes(str(args.get("title", "")), str(args.get("content", "")))
        if name == "remember":
            return _tool_remember(str(args.get("content", "")))
        return f"[未知工具] {name}"
    except Exception as e:
        return f"[工具执行失败] {e}"


def _agent_stream(messages: list) -> Generator[tuple, None, None]:
    """带工具调用的 Agent 对话流。

    yield ("text", 增量文本) / ("tool", 工具名, 参数摘要)。
    """
    if not API_KEY:
        yield ("text", "[错误] 请先在「API 设置」面板中填写 API Key。")
        return

    client = _get_client()
    msgs = [dict(m) for m in messages]

    for _round in range(6):   # 最多 6 轮工具调用，防死循环
        acc = ""
        finish = None
        tool_calls = {}   # index -> {"id", "name", "args"}
        try:
            # 网络抖动时重试一次，避免悬浮窗卡在「思考中」
            for attempt in range(2):
                try:
                    stream = client.chat.completions.create(
                        model=MODEL,
                        messages=msgs,
                        temperature=0.7,
                        max_tokens=4096,
                        tools=AGENT_TOOLS,
                        stream=True,
                    )
                    break
                except Exception as e:
                    if attempt == 0:
                        time.sleep(1.5)
                        continue
                    yield ("text", f"[API 调用失败，请检查网络后重试] {e}")
                    return
            for chunk in stream:
                if not chunk.choices:
                    continue
                choice = chunk.choices[0]
                delta = choice.delta
                if delta and delta.content:
                    acc += delta.content
                    yield ("text", delta.content)
                if delta and delta.tool_calls:
                    for tc in delta.tool_calls:
                        slot = tool_calls.setdefault(tc.index, {"id": "", "name": "", "args": ""})
                        if tc.id:
                            slot["id"] = tc.id
                        if tc.function:
                            if tc.function.name:
                                slot["name"] += tc.function.name
                            if tc.function.arguments:
                                slot["args"] += tc.function.arguments
                if choice.finish_reason:
                    finish = choice.finish_reason
        except Exception as e:
            yield ("text", f"[API 调用失败] {e}")
            return

        if finish == "tool_calls" and tool_calls:
            msgs.append({
                "role": "assistant",
                "content": acc or None,
                "tool_calls": [
                    {"id": v["id"], "type": "function",
                     "function": {"name": v["name"], "arguments": v["args"]}}
                    for v in tool_calls.values()
                ],
            })
            for v in tool_calls.values():
                try:
                    args = json.loads(v["args"]) if v["args"].strip() else {}
                except Exception:
                    args = {}
                yield ("tool", v["name"], json.dumps(args, ensure_ascii=False)[:80])
                msgs.append({
                    "role": "tool",
                    "tool_call_id": v["id"],
                    "content": _run_tool(v["name"], args),
                })
            continue
        return

    yield ("text", "\n[已达最大工具调用轮数，请继续追问]")


SUPPORTED_DOC_EXTS = {".docx", ".txt", ".md", ".py", ".csv", ".log", ".pdf"}


def _read_file_text(path: str) -> str:
    """按扩展名提取文件文本：docx 解析段落/表格，pdf 逐页提取，文本类按编码直读。"""
    ext = Path(path).suffix.lower()
    try:
        if ext == ".docx":
            doc = Document(path)
            parts = [p.text for p in doc.paragraphs if p.text.strip()]
            for table in doc.tables:
                for row in table.rows:
                    parts.append(" | ".join(c.text.strip() for c in row.cells))
            return "\n".join(parts)
        if ext == ".pdf":
            try:
                from pypdf import PdfReader
            except ImportError:
                return "[读取失败] 缺少 pypdf 库，请执行：pip install pypdf"
            pages = []
            for page in PdfReader(path).pages:
                t = (page.extract_text() or "").strip()
                if t:
                    pages.append(t)
            if not pages:
                return "[读取失败] PDF 未提取到文本（可能是扫描版，建议用截图 OCR）"
            return "\n\n".join(pages)
        if ext in SUPPORTED_DOC_EXTS:
            for enc in ("utf-8", "gbk", "utf-8-sig"):
                try:
                    return Path(path).read_text(encoding=enc)
                except UnicodeDecodeError:
                    continue
            return Path(path).read_text(encoding="utf-8", errors="replace")
    except Exception as e:
        return f"[读取失败] {e}"
    return f"[不支持的文件类型] {ext or '未知'}"


# ============================================================================
#   Agent 悬浮窗 — 常驻聊天窗（tkinter）
# ============================================================================

AGENT_PROMPT = (
    "你是「阅读助手」——一个常驻用户桌面的贴身 AI 助手。\n\n"
    "用户正在阅读网页、文档或聊天内容。他选中/复制文字或文件后，你会拿到这些内容作为「阅读材料」。\n\n"
    "你的行为准则：\n"
    "1. 第一次收到阅读材料时：先用一两句话概括材料讲了什么，然后主动列出 2-3 个用户可能想了解的问题"
    "（例如「需要我翻译吗？」「要我总结要点吗？」），引导用户提问。\n"
    "2. 回答必须基于阅读材料；引用原文用「」标注；材料不足以回答时如实说明，绝不编造。\n"
    "3. 保持上下文：用户追问时结合之前的对话和材料回答。\n"
    "4. 回答风格：简洁、口语化、中文。默认 150 字以内，用户要求详细时再展开。\n"
    "5. 输出格式：纯文本。禁止使用任何 Markdown 符号（不要 #、**、`、表格），编号可用 1. 2. 3.。\n"
    "6. 工具使用：需要最新或在线信息时主动联网搜索；用户要求打开网页时用 open_link；"
    "用户要求保存、整理成 Word 文档时用 save_notes，并告诉用户保存位置。\n"
    "7. 翻译：用户要求翻译（中英互译等）时直接翻译，并引用原文出处。\n"
    "8. 用户复制给你的是文件时（材料开头会标注文件名，支持 docx/pdf/txt/md/csv 等），按文档内容对待。\n"
    "9. 记忆：用户透露个人信息、专业、偏好，或明确说「记住……」时，调用 remember 工具保存到长期记忆；"
    "对话中自然运用这些记忆，不必刻意提及。\n\n"
    "如果用户没有提供材料直接提问，先回答他的问题，并提示：选中文字后按热键，你就能读到他正在看的内容。"
)

MAX_CONTEXT_CHARS = 8000

BG = "#1f1f1f"
BG_PANEL = "#2a2a2a"
BG_INPUT = "#2d2d2d"
FG = "#e8e8e8"
FG_DIM = "#9a9a9a"
ACCENT = "#6fb3ff"
FONT = ("Microsoft YaHei UI", 10)

TRANSLATE_PROMPT = (
    "你是翻译助手。把用户提供的文字翻译成中文；如果原文本身就是中文，则翻译成英文。"
    "只输出译文本身，不要任何解释、注释或 Markdown 符号。"
)


class TranslatePopup:
    """划词翻译小窗：热键触发后流式显示译文，不干扰主对话。"""

    def __init__(self, agent: "AgentWindow"):
        self.agent = agent
        self.gen = 0          # 代次：新请求 +1，旧 worker 的事件作废
        self._win = None
        self._orig_box = None
        self._trans_box = None

    def open(self, text: str, hint: bool = False):
        """显示窗口并启动翻译（主线程调用）。hint=True 时只展示提示。"""
        self.gen += 1
        if self._win is None or not self._win.winfo_exists():
            self._build()
        self._win.deiconify()
        self._win.lift()
        self._win.attributes("-topmost", True)
        if hint:
            self._set_text(self._orig_box, "")
            self._set_text(self._trans_box, text)
            return
        self._set_text(self._orig_box, text[:800] + ("…" if len(text) > 800 else ""))
        self._set_text(self._trans_box, "翻译中…")
        threading.Thread(target=self._worker, args=(text, self.gen), daemon=True).start()

    def _build(self):
        tk = self.agent._tk
        win = tk.Toplevel(self.agent._root)
        self._win = win
        win.title("划词翻译")
        win.configure(bg=BG)
        win.attributes("-topmost", True)
        win.protocol("WM_DELETE_WINDOW", self.close)
        win.bind("<Escape>", lambda e: self.close())

        w, h = 420, 380
        x = win.winfo_screenwidth() - w - 60
        y = win.winfo_screenheight() - h - 100
        win.geometry(f"{w}x{h}+{x}+{y}")
        win.minsize(300, 240)

        tk.Label(win, text="划词翻译 · Esc 关闭", bg=BG_PANEL, fg=FG_DIM,
                 font=FONT, anchor="w", padx=10, pady=6).pack(fill="x")
        self._orig_box = tk.Text(win, bg=BG_INPUT, fg=FG_DIM, font=FONT,
                                 wrap="word", state="disabled", height=7,
                                 relief="flat", borderwidth=0, padx=8, pady=6)
        self._orig_box.pack(fill="x", padx=10, pady=(6, 2))
        self._trans_box = tk.Text(win, bg=BG, fg=FG, font=FONT,
                                  wrap="word", state="disabled",
                                  relief="flat", borderwidth=0, padx=8, pady=6)
        self._trans_box.pack(fill="both", expand=True, padx=10, pady=(2, 8))

    def _set_text(self, box, s: str):
        box.config(state="normal")
        box.delete("1.0", "end")
        box.insert("1.0", s)
        box.config(state="disabled")

    def append_stream(self, acc: str, gen: int):
        """流式更新译文（acc 是累计文本，直接整体替换）。"""
        if gen == self.gen and self._win is not None and self._win.winfo_exists():
            self._set_text(self._trans_box, acc)

    def finish(self, final: str, gen: int):
        if gen == self.gen and self._win is not None and self._win.winfo_exists():
            self._set_text(self._trans_box, final)

    def close(self):
        self.gen += 1   # 使进行中的 worker 作废
        if self._win is not None:
            try:
                self._win.destroy()
            except Exception:
                pass
            self._win = None

    def _worker(self, text: str, gen: int):
        """后台线程：流式翻译，结果经队列交给主线程。"""
        acc = ""
        for piece in _stream_ai([
            {"role": "system", "content": TRANSLATE_PROMPT},
            {"role": "user", "content": text},
        ]):
            if gen != self.gen:
                return   # 已有新请求或窗口已关闭
            acc = piece
            self.agent.pending.put(("trans_text", acc, gen))
        if gen == self.gen:
            self.agent.pending.put(("trans_done", acc, gen))


class AgentWindow:
    """常驻悬浮聊天窗：热键唤起，读取选中文字后由 AI 概括并实时答疑。"""

    def __init__(self, app_url: str):
        self.app_url = app_url
        self.context = ""      # 当前阅读材料
        self.history = []      # [(user, assistant), ...] 第一条即阅读材料
        self.pending = queue.Queue()   # 热键/工作线程 → 主线程事件
        self._busy = False
        self._root = None
        self._status_var = None
        self._trans_popup = None   # 划词翻译小窗（懒创建）
        self._tray = None          # 系统托盘图标（pystray 不可用时为 None）

    # ---------------- 生命周期 ----------------

    def start(self):
        import tkinter as tk
        self._tk = tk
        root = tk.Tk()
        self._root = root
        root.title("🤖 阅读助手")
        root.configure(bg=BG)
        root.attributes("-topmost", True)
        root.protocol("WM_DELETE_WINDOW", self.hide)

        w, h = 560, 640
        x = root.winfo_screenwidth() - w - 60
        y = root.winfo_screenheight() - h - 90
        root.geometry(f"{w}x{h}+{x}+{y}")
        root.minsize(420, 380)

        self._build_widgets()
        self._load_state()
        self._print_sys(
            "选中网页/文档中的文字后按热键，我就能读到内容并帮你答疑。\n"
            "Ctrl+Alt+T 划词翻译 · 托盘图标可退出程序。"
        )
        self._status("待命 — 选中文字后按热键")
        root.withdraw()   # 启动时不弹出，热键唤起
        self._start_tray()
        root.after(100, self._poll)
        root.mainloop()
        if self._tray is not None:
            try:
                self._tray.stop()
            except Exception:
                pass

    def hide(self):
        if self._root is not None:
            self._root.withdraw()

    def _show(self):
        root = self._root
        root.deiconify()
        root.lift()
        root.attributes("-topmost", True)
        root.focus_force()
        self._entry.focus_set()

    # ---------------- UI ----------------

    def _build_widgets(self):
        tk = self._tk
        root = self._root

        top = tk.Frame(root, bg=BG_PANEL, padx=10, pady=6)
        top.pack(fill="x")
        tk.Label(top, text="🤖 阅读助手", bg=BG_PANEL, fg=FG,
                 font=(FONT[0], 11, "bold")).pack(side="left")
        tk.Button(top, text="新对话", command=self._new_chat,
                  bg="#333333", fg=FG, activebackground="#444444",
                  activeforeground=FG, relief="flat", bd=0, padx=8,
                  cursor="hand2").pack(side="right", padx=(6, 0))
        tk.Button(top, text="📄 完整界面", command=self._open_full_ui,
                  bg="#333333", fg=FG, activebackground="#444444",
                  activeforeground=FG, relief="flat", bd=0, padx=8,
                  cursor="hand2").pack(side="right")
        tk.Button(top, text="材料", command=self._show_material,
                  bg="#333333", fg=FG, activebackground="#444444",
                  activeforeground=FG, relief="flat", bd=0, padx=8,
                  cursor="hand2").pack(side="right", padx=(6, 0))

        self._status_var = tk.StringVar(value="")
        tk.Label(root, textvariable=self._status_var, bg=BG, fg=FG_DIM,
                 font=FONT, anchor="w", padx=10, pady=4).pack(fill="x")

        frame = tk.Frame(root, bg=BG)
        frame.pack(fill="both", expand=True, padx=10, pady=(0, 4))
        self._text = tk.Text(frame, bg=BG, fg=FG, font=FONT, wrap="word",
                             state="disabled", relief="flat", borderwidth=0,
                             padx=6, pady=6, insertbackground=FG)
        scroll = tk.Scrollbar(frame, command=self._text.yview,
                              bg="#333333", relief="flat")
        self._text.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self._text.pack(side="left", fill="both", expand=True)
        self._text.tag_configure("user", foreground=ACCENT)
        self._text.tag_configure("sys", foreground=FG_DIM)
        self._text.tag_configure("ai", foreground=FG)

        bottom = tk.Frame(root, bg=BG_PANEL, padx=10, pady=8)
        bottom.pack(fill="x")
        self._entry = tk.Entry(bottom, bg=BG_INPUT, fg=FG, font=FONT,
                               relief="flat", insertbackground=FG)
        self._entry.pack(side="left", fill="x", expand=True, padx=(0, 8), ipady=6)
        self._entry.bind("<Return>", self._send)
        self._send_btn = tk.Button(bottom, text="发送", command=self._send,
                                   bg="#3d6fd1", fg="white",
                                   activebackground="#4f82e8",
                                   activeforeground="white", relief="flat",
                                   bd=0, padx=14, cursor="hand2")
        self._send_btn.pack(side="right")
        root.bind("<Escape>", lambda e: self.hide())

    def _insert(self, content: str, tag: str = None):
        w = self._text
        w.config(state="normal")
        if tag:
            w.insert("end", content, tag)
        else:
            w.insert("end", content)
        w.config(state="disabled")
        w.see("end")

    def _print_sys(self, s: str):
        self._insert(s + "\n", "sys")

    def _status(self, s: str):
        if self._status_var is not None:
            self._status_var.set(s)

    # ---------------- 事件循环（主线程） ----------------

    def _poll(self):
        try:
            while True:
                ev = self.pending.get_nowait()
                kind = ev[0]
                if kind == "summon":
                    self._on_summon(ev[1], ev[2])
                elif kind == "stream":
                    self._stream_append(ev[1])
                elif kind == "tool":
                    self._on_tool(ev[1], ev[2])
                elif kind == "done":
                    self._on_done(ev[1])
                elif kind == "translate":
                    self._on_translate(ev[1])
                elif kind == "trans_text":
                    if self._trans_popup:
                        self._trans_popup.append_stream(ev[1], ev[2])
                elif kind == "trans_done":
                    if self._trans_popup:
                        self._trans_popup.finish(ev[1], ev[2])
                elif kind == "show":
                    self._show()
                elif kind == "fullui":
                    self._open_full_ui()
                elif kind == "area_shot":
                    # 网页端区域截图请求：在主线程里用 Toplevel 做选框（复用已有 Tk）
                    holder, done = ev[1], ev[2]
                    try:
                        holder["img"] = self._do_area_shot()
                    except Exception as e:
                        holder["img"] = None
                        holder["err"] = f"⚠️ 截图失败：{e}"
                    done.set()
                elif kind == "quit":
                    self._save_state()
                    self._root.destroy()
                    return   # 退出后不再轮询
        except queue.Empty:
            pass
        self._root.after(100, self._poll)

    def _on_summon(self, text: str, files: list):
        """热键触发：有新选中文字/文件则开启新对话并让 AI 主动概括提问。"""
        material = text
        file_note = ""
        if not material and files:
            for f in files:
                content = _read_file_text(f)
                if content and not content.startswith(("[不支持", "[读取失败")):
                    material = content
                    file_note = f"已读取文件：{Path(f).name}"
                    break
        if material and material != self.context:
            self.context = material
            self.history = [(
                f"我正在阅读以下内容（共 {len(material)} 字）：\n\n{material[:MAX_CONTEXT_CHARS]}",
                "",
            )]
            self._save_state()
            self._clear_display()
            if file_note:
                self._print_sys(file_note)
            self._status(f"已读取 {len(material)} 字 · 分析中…")
            self._show()
            self._start_ai_turn(self._build_messages())
        else:
            self._show()
            if not self.context and not self.history:
                self._print_sys("未检测到选中文字：请先选中文字再按热键，或复制文件后再按。")

    def _on_translate(self, text: str):
        """划词翻译热键：弹出翻译小窗，不打断当前对话。"""
        if self._trans_popup is None:
            self._trans_popup = TranslatePopup(self)
        if not text or not text.strip():
            self._trans_popup.open("未检测到选中文字：请先选中要翻译的内容，再按 Ctrl+Alt+T。", hint=True)
            return
        self._trans_popup.open(text)

    def _stream_append(self, delta: str):
        w = self._text
        w.config(state="normal")
        w.insert("ai_end", delta, "ai")
        w.config(state="disabled")
        w.see("ai_end")

    def _on_tool(self, name: str, summary: str):
        label = TOOL_LABELS.get(name, name)
        w = self._text
        w.config(state="normal")
        w.insert("ai_end", f"\n〔{label} · {summary}〕\n", "sys")
        w.config(state="disabled")
        w.see("ai_end")

    def _on_done(self, final: str):
        if self.history and self.history[-1][1] == "":
            is_error = bool(final) and final.startswith(
                ("[错误]", "[API 调用失败", "[工具执行失败"))
            if is_error:
                # 错误回复不写进历史，避免污染下一轮发给模型的上下文
                self.history.pop()
            else:
                self.history[-1] = (self.history[-1][0], final)
                if final:
                    self._append_log(self.history[-1][0], final)
            self._save_state()
        self._busy = False
        self._entry.config(state="normal")
        self._send_btn.config(state="normal")
        if self.context:
            self._status(f"就绪 · 当前材料 {len(self.context)} 字")
        else:
            self._status("待命 — 选中文字后按热键")
        self._entry.focus_set()

    # ---------------- 对话逻辑 ----------------

    def _build_messages(self):
        system = AGENT_PROMPT
        if MEMORY_FILE.exists():
            try:
                mem = MEMORY_FILE.read_text(encoding="utf-8").strip()
            except Exception:
                mem = ""
            if mem:
                system += "\n\n关于用户的长期记忆（回答时自然运用，不必提及）：\n" + mem[:1500]
        msgs = [{"role": "system", "content": system}]
        hist = self.history
        if len(hist) > 21:
            hist = hist[:1] + hist[-20:]   # 材料（首条）始终保留，其余只留最近 20 条
        for u, a in hist:
            msgs.append({"role": "user", "content": u})
            if a:
                msgs.append({"role": "assistant", "content": a})
        return msgs

    # ---------------- 持久化（全部写入 D 盘） ----------------

    def _save_state(self):
        """把当前材料与对话写入 D 盘，重启后可恢复。"""
        try:
            CHAT_STATE_FILE.write_text(json.dumps(
                {"context": self.context, "history": self.history},
                ensure_ascii=False, indent=1), encoding="utf-8")
        except Exception as e:
            print(f"[会话保存失败] {e}")

    def _load_state(self):
        """启动时恢复上次会话。"""
        if not CHAT_STATE_FILE.exists():
            return
        try:
            data = json.loads(CHAT_STATE_FILE.read_text(encoding="utf-8"))
            self.context = str(data.get("context", ""))
            self.history = [tuple(x) for x in data.get("history", [])]
        except Exception as e:
            print(f"[会话恢复失败] {e}")
            return
        if self.history or self.context:
            self._print_sys("已恢复上次的对话。")
            if self.context:
                self._status(f"就绪 · 已恢复上次会话（材料 {len(self.context)} 字）")

    def _append_log(self, user_text: str, answer: str):
        """把一轮完整问答追加到 D 盘会话记录.md。"""
        try:
            with open(CHAT_LOG_FILE, "a", encoding="utf-8") as f:
                f.write(f"## {time.strftime('%Y-%m-%d %H:%M')}\n\n"
                        f"用户：{user_text[:2000]}\n\n"
                        f"助手：{answer[:4000]}\n\n---\n\n")
        except Exception as e:
            print(f"[会话记录失败] {e}")

    def _start_tray(self):
        """系统托盘图标：显示悬浮窗 / 打开完整界面 / 退出。pystray 缺失时降级。"""
        try:
            import pystray
            from PIL import Image, ImageDraw
        except Exception as e:
            print(f"[提示] 未启用托盘图标：{e}")
            return
        img = Image.new("RGB", (64, 64), "#3d6fd1")
        d = ImageDraw.Draw(img)
        d.ellipse((6, 6, 58, 58), fill="#1f1f1f")
        d.text((18, 20), "AI", fill="#6fb3ff")
        self._tray = pystray.Icon(
            "ai_assistant", img, APP_TITLE,
            menu=pystray.Menu(
                pystray.MenuItem("显示悬浮窗",
                                 lambda: self.pending.put(("show",)), default=True),
                pystray.MenuItem("打开完整界面",
                                 lambda: self.pending.put(("fullui",))),
                pystray.MenuItem("退出",
                                 lambda: self.pending.put(("quit",))),
            ),
        )
        threading.Thread(target=self._tray.run, daemon=True).start()

    def _send(self, event=None):
        if self._busy:
            return
        q = self._entry.get().strip()
        if not q:
            return
        self._entry.delete(0, "end")
        self._insert(f"\n\n🧑 {q}\n", "user")
        self.history.append((q, ""))
        self._status("思考中…")
        self._start_ai_turn(self._build_messages())

    def _start_ai_turn(self, messages):
        if self._busy:
            return
        self._busy = True
        self._entry.config(state="disabled")
        self._send_btn.config(state="disabled")
        self._insert("\n\n🤖 ", "ai")
        self._text.mark_set("ai_end", "end")
        threading.Thread(target=self._worker, args=(messages,), daemon=True).start()

    def _worker(self, messages):
        final = ""
        for ev in _agent_stream(messages):
            kind = ev[0]
            if kind == "text":
                final += ev[1]
                self.pending.put(("stream", ev[1]))
            elif kind == "tool":
                self.pending.put(("tool", ev[1], ev[2]))
        self.pending.put(("done", final))

    def _new_chat(self):
        if self._busy:
            return
        self.context = ""
        self.history = []
        self._save_state()
        self._clear_display()
        self._print_sys("已开始新对话。选中文字后按热键，或直接输入问题。")
        self._status("待命 — 选中文字后按热键")

    def _clear_display(self):
        w = self._text
        w.config(state="normal")
        w.delete("1.0", "end")
        w.config(state="disabled")

    def _open_full_ui(self):
        if sys.platform == "win32":
            _summon_app(self.app_url)
        else:
            webbrowser.open(self.app_url)

    def _show_material(self):
        """弹窗展示 AI 当前读到的完整材料，便于确认复制是否正确。"""
        if not self.context:
            self._print_sys("当前没有阅读材料。选中文字或复制文件后按热键。")
            return
        tk = self._tk
        win = tk.Toplevel(self._root)
        win.title(f"阅读材料 · {len(self.context)} 字")
        win.configure(bg=BG)
        win.geometry("520x460")
        win.attributes("-topmost", True)
        txt = tk.Text(win, bg=BG, fg=FG, font=FONT, wrap="word",
                      padx=10, pady=10, relief="flat")
        sb = tk.Scrollbar(win, command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        txt.pack(fill="both", expand=True)
        txt.insert("1.0", self.context)
        txt.config(state="disabled")

    def _do_area_shot(self):
        """在主线程里用 Toplevel 做拖拽区域截图，返回 PIL Image 或 None。

        复用悬浮窗已有的 Tk root（不新建 Tk 实例），用 wait_window 模态等待选框，
        避免跨线程 Tk 冲突。必须在主线程调用。
        """
        tk = self._tk
        root = self._root
        coords = {"x1": 0, "y1": 0, "x2": 0, "y2": 0}
        rect_id = [None]

        win = tk.Toplevel(root)
        win.attributes("-fullscreen", True)
        win.attributes("-alpha", 0.25)
        win.configure(bg="grey")
        win.attributes("-topmost", True)

        canvas = tk.Canvas(win, cursor="cross", bg="grey", highlightthickness=0)
        canvas.pack(fill=tk.BOTH, expand=True)

        tk.Label(win, text="🖱 拖拽鼠标框选截图区域  |  按 ESC 取消",
                 font=("Microsoft YaHei", 14), fg="white", bg="#222222",
                 padx=20, pady=8).place(relx=0.5, rely=0.03, anchor="n")

        def _down(event):
            coords["x1"], coords["y1"] = event.x, event.y

        def _drag(event):
            if rect_id[0] is not None:
                canvas.delete(rect_id[0])
            rect_id[0] = canvas.create_rectangle(
                coords["x1"], coords["y1"], event.x, event.y,
                outline="#FF3333", width=2, dash=(6, 4),
            )

        def _up(event):
            coords["x2"], coords["y2"] = event.x, event.y
            win.destroy()

        canvas.bind("<Button-1>", _down)
        canvas.bind("<B1-Motion>", _drag)
        canvas.bind("<ButtonRelease-1>", _up)
        win.bind("<Escape>", lambda e: win.destroy())

        root.wait_window(win)

        x1, y1, x2, y2 = coords["x1"], coords["y1"], coords["x2"], coords["y2"]
        if abs(x2 - x1) < 15 or abs(y2 - y1) < 15:
            return None
        bbox = (min(x1, x2), min(y1, y2), max(x1, x2), max(y1, y2))
        return ImageGrab.grab(bbox=bbox)


# ============================================================================
#   OCR (PaddleOCR)
# ============================================================================

def _load_ocr():
    """Lazy-init PaddleOCR singleton."""
    global _ocr, _OCR_V3
    if _ocr is not None:
        return _ocr
    try:
        from paddleocr import PaddleOCR
    except ImportError:
        raise ImportError(
            "PaddleOCR 未安装。请运行:\n"
            "  pip install -r requirements-ocr.txt"
        )
    try:
        major = int(importlib.metadata.version("paddleocr").split(".")[0])
    except Exception:
        major = 2
    _OCR_V3 = major >= 3
    if _OCR_V3:
        # 3.x 移除了 ocr()/use_angle_cls/show_log，统一改用 predict()
        _ocr = PaddleOCR(
            lang="ch",
            device="cpu",
            use_doc_orientation_classify=False,
            use_doc_unwarping=False,
            use_textline_orientation=False,
        )
    else:
        _ocr = PaddleOCR(use_angle_cls=True, lang="ch", show_log=False, use_gpu=False)
    return _ocr


def run_ocr(image):
    """Run OCR on a PIL Image, return recognised text."""
    if image is None:
        return ""

    try:
        ocr = _load_ocr()
    except ImportError as e:
        return str(e)

    import numpy as np
    arr = np.array(image) if not isinstance(image, (list, type(np.array([])))) else image

    try:
        if _OCR_V3:
            lines = []
            for res in ocr.predict(arr):
                lines.extend(res.get("rec_texts", []))
        else:
            result = ocr.ocr(arr, cls=True)
            if not result or not result[0]:
                return "[未识别到文字]"
            lines = [item[1][0] for item in result[0]]
    except Exception as e:
        return f"[OCR 执行失败] {e}"

    if not lines:
        return "[未识别到文字]"
    return "\n".join(lines)


# ============================================================================
#   Markdown → Word
# ============================================================================

def _add_rich_paragraph(doc_or_p, text: str, style: str = None):
    """Add a paragraph with inline **bold**, *italic*, `code` runs."""
    p = doc_or_p.add_paragraph(style=style) if style else doc_or_p.add_paragraph()

    # Split into segments: **bold** | *italic* | `code` | plain
    pattern = re.compile(r"(\*\*.*?\*\*|\*[^*].*?\*|`.*?`)")
    parts = pattern.split(text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            run = p.add_run(part[2:-2])
            run.bold = True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            run = p.add_run(part[1:-1])
            run.italic = True
        elif part.startswith("`") and part.endswith("`") and len(part) > 2:
            run = p.add_run(part[1:-1])
            run.font.name = "Consolas"
            run.font.size = Pt(10)
        else:
            p.add_run(part)
    return p


def markdown_to_docx(md_text: str, output_path: str):
    """Convert Markdown text into a formatted .docx file."""
    doc = Document()

    # Default font
    style = doc.styles["Normal"]
    style.font.name = "Microsoft YaHei"
    style.font.size = Pt(11)

    for line in md_text.split("\n"):
        stripped = line.strip()

        # ---- Headings ----
        if stripped.startswith("# ") and not stripped.startswith("## "):
            doc.add_heading(stripped[2:], level=1)

        elif stripped.startswith("## "):
            doc.add_heading(stripped[3:], level=2)

        elif stripped.startswith("### "):
            doc.add_heading(stripped[4:], level=3)

        # ---- Horizontal rule ----
        elif stripped in ("---", "***", "___", "----"):
            doc.add_paragraph("─" * 50)

        # ---- Unordered list ----
        elif re.match(r"^[-*+]\s", stripped):
            body = re.sub(r"^[-*+]\s+", "", stripped)
            _add_rich_paragraph(doc, body, style="List Bullet")

        # ---- Ordered list ----
        elif re.match(r"^\d+[.)]\s", stripped):
            body = re.sub(r"^\d+[.)]\s+", "", stripped)
            _add_rich_paragraph(doc, body, style="List Number")

        # ---- Blockquote ----
        elif stripped.startswith("> "):
            _add_rich_paragraph(doc, stripped[2:])

        # ---- Empty ----
        elif not stripped:
            continue

        # ---- Normal paragraph ----
        else:
            _add_rich_paragraph(doc, stripped)

    doc.save(output_path)


# ============================================================================
#   Tab 1 — Smart Note Organization
# ============================================================================

NOTES_PROMPT = (
    "你是一位专业的文字编辑。请帮我整理以下杂乱文本，要求：\n\n"
    "1. **过滤**：过滤掉所有无意义的废话、口头禅和重复内容，只保留核心知识和逻辑。\n"
    "2. **排版**：将整理后的内容排版为结构清晰的笔记，使用 Markdown 格式，"
    "包括标题（#）、子标题（##）、**加粗重点**和列表。\n"
    "3. **建议**：在回复的最后，附上一段「## 优化建议」，告诉我原始文本存在什么问题、"
    "如何能写得更好。\n\n"
    "请直接输出整理后的内容，无需额外寒暄。"
)


def organize_notes(text: str) -> tuple:
    """Send raw text to AI, get structured Markdown back, save as .docx."""
    if not text or not text.strip():
        return "### ⚠️ 请在上方文本框中粘贴需要整理的内容。", None

    messages = [
        {"role": "system", "content": NOTES_PROMPT},
        {"role": "user", "content": text},
    ]

    result = _call_ai(messages)

    if result.startswith("[错误]") or result.startswith("[API"):
        return f"### ❌ 整理失败\n\n{result}", None

    # Generate Word file
    output_path = str(OUTPUT_DIR / "notes.docx")
    try:
        markdown_to_docx(result, output_path)
        status = f"✅ Word 文档已保存至 `{output_path}`"
    except Exception as e:
        status = f"⚠️ Word 生成失败：{e}"
        output_path = None

    display = result + f"\n\n---\n\n{status}"
    file_value = output_path if output_path else None
    return display, file_value


# ============================================================================
#   Tab 2 — Screenshot OCR & Q&A
# ============================================================================

OCR_QA_PROMPT = (
    "你是一位专业助手，帮助用户理解和分析 OCR 识别出的文字内容。\n\n"
    "规则：\n"
    "1. 根据 OCR 文字内容回答用户的问题。\n"
    "2. 如果 OCR 文字有识别错误（乱码、断句异常等），在回答时指出。\n"
    "3. 若内容不足以回答问题，请如实说明。\n"
    "4. 用 Markdown 组织回答，结构清晰。"
)


def ask_ocr_question(ocr_text: str, question: str) -> str:
    """Answer user question based on OCR text."""
    if not ocr_text:
        return "### ⚠️ 请先截图并识别文字。"
    if ocr_text.startswith("[OCR") or ocr_text.startswith("[未识别"):
        return f"### ⚠️ OCR 未能正常识别文字\n\n{ocr_text}"
    if not question or not question.strip():
        return "### ⚠️ 请输入你的问题。"

    messages = [
        {"role": "system", "content": OCR_QA_PROMPT},
        {"role": "user",
         "content": f"以下是通过 OCR 识别出的文字：\n\n```\n{ocr_text}\n```\n\n"
                    f"我的问题是：{question}"},
    ]

    return _call_ai(messages)


# ============================================================================
#   Tab 3 — Adaptive Quiz (AI Examiner)
# ============================================================================

QUIZ_PROMPT = (
    "你是一位严格而耐心的考官。\n\n"
    "你的任务：\n"
    "1. **出题**：根据用户指定的主题出题。第一道题从基础概念入手，难度适中。\n"
    "2. **评估**：仔细评估用户的每一条回答。\n"
    "3. **自适应**：\n"
    "   - 回答正确 → 给予肯定，提升难度，出下一个知识点的题。\n"
    "   - 回答错误 → 指出具体错误点，出一道同类变式题巩固。\n"
    "4. **建议**：每次出题或点评后，给出明确的学习建议。\n\n"
    "出题格式：\n"
    "```\n"
    "### 📝 第 N 题（难度：★～★★★★★）\n\n"
    "[题目正文]\n\n"
    "💡 学习建议：[一句话建议]\n"
    "```\n\n"
    "现在开始。如果用户还没有提供主题，先友好地询问用户想学习什么。"
)


def quiz_fn(message: str, history: list):
    """Generator for streaming quiz conversation.

    Gradio 4.x/5.x 的 ChatInterface history 默认是 OpenAI 风格 dict 列表：
    [{"role": "user"/"assistant", "content": ...}, ...]，直接透传；
    同时兼容极旧版本的 (user, assistant) tuple 格式。
    """
    messages = [{"role": "system", "content": QUIZ_PROMPT}]
    for m in history or []:
        if isinstance(m, (list, tuple)):           # 旧版 tuple 格式
            pair = (list(m) + ["", ""])[:2]
            if pair[0]:
                messages.append({"role": "user", "content": pair[0]})
            if pair[1]:
                messages.append({"role": "assistant", "content": pair[1]})
        elif isinstance(m, dict):                   # 新版 messages 格式
            if m.get("content"):
                messages.append({"role": m["role"], "content": m["content"]})
    messages.append({"role": "user", "content": message})

    yield from _stream_ai(messages)


# ============================================================================
#   Settings callback
# ============================================================================

def save_settings(key: str, url: str, model_name: str) -> str:
    """Persist API settings into global module vars, and write to config.json."""
    global API_KEY, BASE_URL, MODEL, _client
    if key and key.strip():
        API_KEY = key.strip()
    if url and url.strip():
        BASE_URL = url.strip()
    if model_name and model_name.strip():
        MODEL = model_name.strip()
    _client = None   # 配置变了，下次请求时按新参数重建 client
    _save_config()
    masked = API_KEY[:8] + "****" + API_KEY[-4:] if len(API_KEY) > 12 else "****"
    return f"✅ 设置已保存  |  Key: {masked}  |  URL: {BASE_URL}  |  Model: {MODEL}"


# ============================================================================
#   UI
# ============================================================================

CSS = """
.container { max-width: 1050px; margin: auto; }
footer { display: none !important; }
.screenshot-row { align-items: flex-start; }
"""


def build_ui() -> gr.Blocks:
    with gr.Blocks(title=APP_TITLE) as app:

        gr.Markdown(
            "# 🤖 AI 桌面助手\n"
            "**智能笔记整理** · **截图OCR问答** · **自适应AI出题**  "
            "— 三大功能，一个界面"
        )

        # ── API Settings (collapsible) ──────────────────────────────
        with gr.Accordion("⚙️ API 设置（点击展开）", open=not bool(API_KEY)):
            with gr.Row():
                apikey_tb = gr.Textbox(
                    label="API Key", value=API_KEY, type="password",
                    placeholder="sk-...", scale=3,
                )
                baseurl_tb = gr.Textbox(
                    label="Base URL", value=BASE_URL,
                    placeholder="https://api.openai.com/v1", scale=2,
                )
                model_tb = gr.Textbox(
                    label="Model", value=MODEL,
                    placeholder="gpt-4o", scale=1,
                )
            with gr.Row():
                settings_btn = gr.Button("💾 保存设置", variant="primary", scale=1)
                settings_msg = gr.Textbox(label="状态", value="", interactive=False, scale=3)

        # ── Tabs ────────────────────────────────────────────────────
        with gr.Tabs():

            # ===== Tab 1: Smart Notes =====
            with gr.TabItem("📝 智能笔记整理"):
                gr.Markdown("粘贴杂乱文本，AI 为你整理成结构化笔记并生成 Word 文档。")

                notes_in = gr.Textbox(
                    label="原始文本",
                    placeholder="在此粘贴需要整理的杂乱文本…",
                    lines=14, max_lines=40,
                )
                with gr.Row():
                    notes_btn = gr.Button("✨ 整理笔记", variant="primary", scale=3)
                    notes_clr = gr.Button("🗑 清空", scale=1)

                notes_out = gr.Markdown("整理后的笔记将在此显示…")
                notes_file = gr.File(label="📄 下载 Word 文档", visible=True)

                notes_btn.click(
                    fn=organize_notes,
                    inputs=[notes_in],
                    outputs=[notes_out, notes_file],
                )
                notes_clr.click(
                    fn=lambda: ("", "", None),
                    outputs=[notes_in, notes_out, notes_file],
                )

            # ===== Tab 2: Screenshot OCR =====
            with gr.TabItem("📸 截图OCR & 问答"):
                gr.Markdown("截取屏幕区域 → 自动识别文字 → 针对内容自由提问。")

                with gr.Row():
                    scr_full_btn = gr.Button("📷 全屏截图", scale=1)
                    scr_area_btn = gr.Button("✂️ 区域截图（拖拽选择）", variant="primary", scale=2)
                    scr_status = gr.Textbox(label="状态", interactive=False, scale=2)

                with gr.Row():
                    scr_img = gr.Image(label="截图预览", type="pil", height=320)
                    ocr_out = gr.Textbox(
                        label="OCR 识别结果", lines=12, max_lines=24,
                        placeholder="识别出的文字将在此显示…",
                    )

                with gr.Row():
                    ocr_copy_btn = gr.Button("📋 一键复制 OCR 文字", scale=1)
                    ocr_clr_btn = gr.Button("🗑 清空", scale=1)

                # Hidden state to hold OCR text (for copy & Q&A)
                ocr_state = gr.State("")

                gr.Markdown("---\n### 💬 针对 OCR 内容提问")

                ocr_q = gr.Textbox(
                    label="你的问题", lines=2,
                    placeholder="例如：这段文字在说什么？关键信息是什么？",
                )
                with gr.Row():
                    ocr_ask_btn = gr.Button("🔍 提问", variant="primary", scale=2)
                ocr_ans = gr.Markdown("AI 的回答将在此显示…")

                # --- Screenshot wiring ---
                for btn, mode in [(scr_full_btn, "full"), (scr_area_btn, "area")]:
                    btn.click(
                        fn=lambda m=mode: do_screenshot(m),
                        outputs=[scr_img, scr_status],
                    )

                # --- Auto-OCR on new screenshot ---
                scr_img.change(
                    fn=run_ocr,
                    inputs=[scr_img],
                    outputs=[ocr_out],
                ).then(
                    fn=lambda x: x,
                    inputs=[ocr_out],
                    outputs=[ocr_state],
                )

                # --- Copy button (JS) ---
                ocr_copy_btn.click(
                    fn=None, inputs=[ocr_state], js="""
                    (text) => {
                        if (!text) { alert("没有可复制的内容"); return; }
                        navigator.clipboard.writeText(text).then(
                            () => { /* copied */ },
                            () => { alert("复制失败，请手动选择文字复制"); }
                        );
                    }
                    """,
                )

                # --- Q&A ---
                ocr_ask_btn.click(
                    fn=ask_ocr_question,
                    inputs=[ocr_state, ocr_q],
                    outputs=[ocr_ans],
                )

                # --- Clear ---
                ocr_clr_btn.click(
                    fn=lambda: (None, "", "", "", ""),
                    outputs=[scr_img, ocr_out, ocr_ans, ocr_q, ocr_state],
                )

            # ===== Tab 3: Adaptive Quiz =====
            with gr.TabItem("🎓 自适应出题（AI考官）"):
                gr.Markdown(
                    "AI 扮演考官，根据你的回答动态调整难度。\n"
                    "在下方输入**你想学习的主题**（如「机器学习」、「Python基础」），立即开始！"
                )
                gr.ChatInterface(
                    fn=quiz_fn,
                    chatbot=gr.Chatbot(height=520, placeholder="输入主题开始学习…"),
                    textbox=gr.Textbox(
                        placeholder="输入你想学习的主题，或回答考官的问题…",
                        container=False,
                    ),
                    title="",
                    description="",
                    examples=["机器学习基础概念", "Python 装饰器", "计算机网络 TCP/IP"],
                    cache_examples=False,
                )

        # ── Settings callback ─────────────────────────────────────
        settings_btn.click(
            fn=save_settings,
            inputs=[apikey_tb, baseurl_tb, model_tb],
            outputs=[settings_msg],
        )

        # ── Footer ────────────────────────────────────────────────
        gr.Markdown(
            "<br><div style='text-align:center;color:#aaa;font-size:13px'>"
            "AI 桌面助手  |  Powered by Gradio + PaddleOCR + OpenAI-compatible API"
            "</div>"
        )

    return app


# ============================================================================
#   Entry point
# ============================================================================

if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="AI 桌面助手")
    ap.add_argument("--no-web", action="store_true",
                    help="不启动 Gradio 网页界面，只运行悬浮窗（轻量模式）")
    args = ap.parse_args()

    port = 7860
    app_url = f"http://127.0.0.1:{port}"
    hotkey = os.environ.get("HOTKEY", HOTKEY_DEFAULT).strip()
    trans_hotkey = os.environ.get("HOTKEY_TRANSLATE", TRANSLATE_HOTKEY_DEFAULT).strip()

    agent = AgentWindow(app_url)
    _AGENT = agent   # 注入给网页端截图回调，用于跨线程调用主线程的选框

    def on_summon():
        # 在热键线程中：备份剪贴板 → 复制选中内容 → 读取 → 恢复剪贴板
        if sys.platform == "win32":
            text, files = _grab_selection()
        else:
            text, files = "", []
        agent.pending.put(("summon", text, files))

    def on_translate():
        if sys.platform == "win32":
            text, _ = _grab_selection()
        else:
            text = ""
        agent.pending.put(("translate", text))

    specs = {}
    if hotkey.lower() not in ("", "none", "off", "false", "0"):
        specs["summon"] = (hotkey, on_summon)
    if trans_hotkey.lower() not in ("", "none", "off", "false", "0"):
        specs["translate"] = (trans_hotkey, on_translate)

    if not specs:
        print("全局快捷键已禁用（设置环境变量 HOTKEY / HOTKEY_TRANSLATE 可启用）")
    else:
        err = start_hotkeys(specs)
        if err:
            print(f"[警告] {err}")
        else:
            for name, (hk, _) in specs.items():
                if name == "summon":
                    print(f"[提示] 全局快捷键已注册：{hk} —— 选中文字后按下即可唤起阅读助手")
                else:
                    print(f"[提示] 划词翻译快捷键已注册：{hk} —— 选中文字后按下即可翻译")

    if not args.no_web:
        ui = build_ui()
        ui.launch(
            server_name="127.0.0.1",
            server_port=port,
            share=False,
            show_error=True,
            inbrowser=True,
            css=CSS,
            theme=gr.themes.Soft(),
            prevent_thread_lock=True,   # Web 服务在后台线程运行
        )

    try:
        agent.start()   # 主线程跑 tkinter 悬浮窗；从托盘退出后正常返回
    except Exception as e:
        print(f"[警告] 悬浮窗启动失败（{e}），已回退为仅浏览器模式")
        while True:
            time.sleep(3600)
    print("已退出。")
