#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
划词问答 —— 阅读文档时选中文字，小窗口即时给出 AI 解答。

工作方式：
  1. 全局鼠标监听：检测「拖选」或「双击选词」结束后松开左键的瞬间；
  2. 向当前前台应用发送 Ctrl+C，把选中的文字取到剪贴板（读完立刻还原原剪贴板）；
  3. 把选中文字发给 OpenAI 兼容接口（DeepSeek / 通义 / 智谱 / 月之暗面等），流式显示回答。

文档上下文：
  点「加载文档」选择 PDF / Word / 文本后，文档只在加载时解析一次并存在内存中；
  之后每次划词，会按选中文字自动检索文档中最相关的若干片段（默认最多约 3000 字）
  随问题一起发送，回答会优先依据文档内容。文档被外部修改保存后会自动重新解析。

依赖：pynput、pyperclip、requests、pypdf（PDF）、python-docx（Word）
      Pillow 为可选依赖，用于在顶栏显示图标里的角色形象，缺少时自动省略
运行：pythonw select_ai.py
"""

import ctypes
import json
import math
import queue
import random
import re
import sys
import threading
import time
import traceback
import tkinter as tk
from ctypes import wintypes
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, ttk

import pyperclip
import requests
from pynput import keyboard, mouse

try:  # 桌宠动画引擎（只负责画面与动画，不含交互）
    from pet_anim import PetAnimator, layout as pet_layout
except Exception:  # 引擎缺失时桌宠不显示，其余功能不受影响
    PetAnimator = None
    pet_layout = None

try:  # 系统托盘（纯 ctypes 实现）
    from tray_icon import TrayIcon
except Exception:  # 托盘模块缺失时，关闭窗口仍按原来的方式退出
    TrayIcon = None

if getattr(sys, "frozen", False):
    # 打包成 exe 后：配置、历史、图标都放在 exe 同目录
    APP_DIR = Path(sys.executable).resolve().parent
else:
    APP_DIR = Path(__file__).resolve().parent
CONFIG_PATH = APP_DIR / "config.json"
LOG_PATH = APP_DIR / "error.log"
HISTORY_PATH = APP_DIR / "history.json"
HISTORY_MAX = 100    # 最多保留的历史问答条数
FOOTER_HIDE_H = 540  # 窗口高度低于此值（逻辑像素）时折叠底部操作栏
FOOTER_SHOW_H = 565  # 窗口高度回升到此值以上时恢复底部操作栏


def resource_path(name: str) -> Path:
    """图标等只读资源：优先程序目录，打包后回退到内部资源目录。"""
    p = APP_DIR / name
    if p.exists():
        return p
    base = getattr(sys, "_MEIPASS", None)
    if base:
        q = Path(base) / name
        if q.exists():
            return q
    return p

# 罗小黑（Luo Xiaohei）原版森雾竹青 + 温润宣纸米白 · 液态玻璃（Liquid Glass）视觉主题
BG = "#f4f1e8"             # 窗口底色：设定图同款温润宣纸米白
GLASS = "#faf9f3"          # 液态玻璃文档条底色
FOOT_BG = "#e8ebe0"        # 底部淡竹雾灰收尾色
CARD = "#fbfaf6"           # 文字框 / 阅读卡：柔润雾面毛玻璃暖白（护眼不刺眼，与液态玻璃自然衔接）
CARD_HOVER = "#ebf0e6"     # 次级按钮悬停：嫩竹浅青
CARD_SHADOW = "#d7d8cc"    # 卡片底部浅柔暖影
BORDER = "#c1ceb9"         # 卡片与按钮描边：克制设定图青灰绿细边
BTN_BG = "#f8f7f0"         # 正文次级按钮：宣纸乳白玻璃
HEADER_L = "#d6e2d2"       # 顶栏 / 标题栏主色：森雾淡竹青灰绿（与 Win11 浅色栏无缝一体）
HEADER_R = "#d6e2d2"       # 顶栏底色
HEADER_LINE = "#e1eae0"    # 过渡辅助色
HEADER_FG = "#1e3228"      # 顶栏标题文字：深森墨绿（高对比醒目）
HEADER_SUB = "#3d5749"     # 顶栏未激活开关文字
HEADER_BTN = "#eef3ea"     # 顶栏次级按钮底色（液态玻璃浅竹）
HEADER_BTN_HOVER = "#ffffff"
HEADER_BTN_EDGE = "#9bb39c"
FG = "#1c241f"             # 正文主文字：深墨炭黑（舒适长阅读）
TEXT_SOFT = "#2b3730"      # 提问框与次级文字：深苔墨黑
SUB = "#58685c"            # 辅助说明文字：沉静竹灰褐
ACCENT = "#2d6a4f"         # 主按钮：罗小黑深森翡翠绿（液态玻璃琉璃质感）
ACCENT_HOVER = "#21513c"   # 主按钮悬停
OK = "#258c5d"             # 监听状态灯：清透翡翠灵光绿
WARN = "#b86818"           # 警示色：烤鱼琥珀棕
SEL = "#dcead7"            # 文本选中高亮：柔淡竹青
GOLD = "#9c6d14"           # 浅底标题强调金：元宝暖棕深金
GOLD_STAR = "#e0b024"      # 顶栏 / 眼冒金星亮点金
SKY = "#538632"            # 罗小黑竹叶耳羽绿（小节竖条 / 行内标签 / 历史标题）
CODE_BG = "#eef2e7"        # 行内代码底色
FONT = "Microsoft YaHei UI"
MONO = "Consolas"

DOC_CHUNK = 700      # 文档分块大小（字符）
DOC_TOP_K = 4        # 每次最多引用的片段数
DOC_BUDGET = 30000     # 每次随问题附带的文档片段总字数（新用户默认值，可在设置中调高）

HEADING_RE = re.compile(
    r"^(#{1,6}\s|第[一二三四五六七八九十百零两\d]+[章节篇部]|chapter\s+\d)",
    re.IGNORECASE,
)

DEFAULT_CONFIG = {
    "base_url": "https://api.deepseek.com/v1",
    "model": "deepseek-flash",
    "api_key": "",
    "system_prompt": (
        "你是精炼的学习助手。用户会发来阅读时选中的一段文字，请用中文解释："
        "它在讲什么、关键概念是什么、为什么重要；若是代码或公式，说明作用与原理。"
        "默认控制在 200 字以内，必要时用短分点，不要复述原文。"
        "未加载参考文档时直接快速作答；加载了参考文档时，请先深入分析文档片段与问题的关联、"
        "梳理相关证据后再作答，回答可适当展开到 400 字左右，不要急于下结论；"
        "若文档片段没有覆盖提问内容，请使用联网搜索查找相关资料后作答。"
    ),
    "max_chars": 2000,
    "doc_context_chars": DOC_BUDGET,
    "web_search": False,
    "block_inner_select": False,
    "last_doc_path": "",
    "last_doc_paths": [],
    "topmost": True,
    "window_pos": None,
    "pet_enabled": False,
    "pet_pos": None,
    "pet_size": 128,
}


def log(msg: str) -> None:
    try:
        with LOG_PATH.open("a", encoding="utf-8") as f:
            f.write(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {msg}\n")
    except Exception:
        pass


def load_config() -> dict:
    cfg = dict(DEFAULT_CONFIG)
    try:
        if CONFIG_PATH.exists():
            data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                cfg.update(data)
    except Exception:
        log("读取配置失败\n" + traceback.format_exc())
    # 旧模型名或大小写偏差自动修正为标准小写 deepseek-flash
    if "deepseek.com" in str(cfg.get("base_url") or ""):
        if cfg.get("model") in ("deepseek-chat", "deepseek-reasoner", "deepseek-v4-flash", "deepseek-Flash"):
            cfg["model"] = "deepseek-flash"
    # 旧版内置提示词自动升级到整合后的新默认值；用户自定义过的提示词保持不变
    base_200 = (
        "你是精炼的学习助手。用户会发来阅读时选中的一段文字，请用中文解释："
        "它在讲什么、关键概念是什么、为什么重要；若是代码或公式，说明作用与原理。"
        "默认控制在 200 字以内，必要时用短分点，不要复述原文。"
    )
    legacy_prompts = {
        (
            "你是精炼的学习助手。用户会发来阅读时选中的一段文字，请立刻用中文解释："
            "它在讲什么、关键概念是什么、为什么重要；若是代码或公式，说明作用与原理。"
            "默认控制在 150 字以内，必要时用短分点，不要复述原文。"
        ),
        base_200,
        base_200
        + "\n加载文档的情况下，若提问词在文档中找不到相关的，就自己去联网搜索找到相关的",
        base_200
        + "未加载参考文档时直接快速作答；加载了参考文档时，请先深入分析文档片段与问题的关联、"
        "充分思考后再给出简洁答案，不要急于下结论；若文档片段没有覆盖提问内容，"
        "请使用联网搜索查找相关资料后作答。",
    }
    if (cfg.get("system_prompt") or "").strip() in legacy_prompts:
        cfg["system_prompt"] = DEFAULT_CONFIG["system_prompt"]
    return cfg


def save_config(cfg: dict) -> None:
    try:
        CONFIG_PATH.write_text(
            json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    except Exception:
        log("保存配置失败\n" + traceback.format_exc())


# 常见 OpenAI 兼容服务商：选择后自动填入接口地址与默认模型
PROVIDERS = {
    "DeepSeek": ("https://api.deepseek.com/v1", "deepseek-flash"),
    "通义千问": ("https://dashscope.aliyuncs.com/compatible-mode/v1", "qwen-plus"),
    "智谱 GLM": ("https://open.bigmodel.cn/api/paas/v4", "glm-4-flash"),
    "月之暗面 Kimi": ("https://api.moonshot.cn/v1", "moonshot-v1-8k"),
    "OpenAI": ("https://api.openai.com/v1", "gpt-4o-mini"),
}


def provider_of(base_url: str) -> str:
    """按接口地址识别服务商；匹配不到时返回「自定义」。"""
    base = str(base_url or "")
    hosts = {
        "api.deepseek.com": "DeepSeek",
        "dashscope.aliyuncs.com": "通义千问",
        "open.bigmodel.cn": "智谱 GLM",
        "api.moonshot.cn": "月之暗面 Kimi",
        "api.openai.com": "OpenAI",
    }
    for host, name in hosts.items():
        if host in base:
            return name
    return "自定义"


def enable_dpi_awareness() -> None:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def clip_get() -> str:
    for i in range(3):
        try:
            return pyperclip.paste() or ""
        except Exception:
            if i < 2:
                time.sleep(0.015)
    return ""


def clip_set(text: str) -> None:
    for i in range(3):
        try:
            pyperclip.copy(text)
            return
        except Exception:
            if i < 2:
                time.sleep(0.015)


def clipboard_seq() -> int:
    """剪贴板修改序号：每次内容被写入都会 +1，用于判断期间是否被别处改动。"""
    try:
        return int(ctypes.windll.user32.GetClipboardSequenceNumber())
    except Exception:
        return 0


def ctrl_or_alt_down() -> bool:
    """Ctrl / Alt 按下时不触发，避免误伤 Ctrl+拖拽等其它操作。"""
    try:
        u = ctypes.windll.user32
        return bool(u.GetAsyncKeyState(0x11) & 0x8000) or bool(
            u.GetAsyncKeyState(0x12) & 0x8000
        )
    except Exception:
        return False


# ---------------------------------------------------------------- 文档处理
def read_document(path: Path) -> str:
    """把 PDF / DOCX / 文本文件读成纯文本（在后台线程调用）。"""
    suffix = path.suffix.lower()
    if suffix in (".doc", ".ppt", ".xls"):
        raise ValueError("不支持旧版 Office 格式，请另存为 .docx / .pdf / .txt")
    if suffix == ".pdf":
        try:
            from pypdf import PdfReader
        except ImportError as e:
            raise RuntimeError("缺少 pypdf，请运行 pip install pypdf") from e
        reader = PdfReader(str(path))
        parts = []
        for pi, page in enumerate(reader.pages):
            try:
                parts.append(page.extract_text() or "")
            except Exception:
                parts.append("")
            if (pi & 7) == 7:
                time.sleep(0)
        return "\n\n".join(parts)
    if suffix == ".docx":
        try:
            import docx
        except ImportError as e:
            raise RuntimeError("缺少 python-docx，请运行 pip install python-docx") from e
        doc = docx.Document(str(path))
        parts = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                try:
                    # 直接遍历底层 XML <w:tc> 单元格，避免合并单元格表格下 row.cells 产生指数级卡死
                    tcs = getattr(row._tr, "tc_lst", None)
                    if tcs is not None:
                        cells_txt = ["".join(tc.itertext()).strip() for tc in tcs]
                    else:
                        cells_txt = [c.text.strip() for c in row.cells]
                    line = " | ".join(t for t in cells_txt if t)
                except Exception:
                    line = ""
                if line:
                    parts.append(line)
        return "\n".join(parts)

    raw = path.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        try:
            return raw.decode("utf-16")
        except UnicodeDecodeError:
            pass
    raise ValueError("无法识别文件编码，请转成 UTF-8 文本")


def normalize_text(text: str) -> str:
    lines = [ln.rstrip(" \t") for ln in text.replace("\r\n", "\n").replace("\r", "\n").split("\n")]
    text = "\n".join(lines)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def split_chunks(text: str, size: int = DOC_CHUNK) -> list:
    """按段落优先切块，单块不超过 size 字符。"""
    units = []
    for para in re.split(r"\n\s*\n", text):
        para = para.strip()
        if not para:
            continue
        if len(para) <= size:
            units.append(para)
            continue
        for sent in re.split(r"(?<=[。！？；!?;])|\n", para):
            sent = sent.strip()
            while len(sent) > size:
                units.append(sent[:size])
                sent = sent[size:]
            if sent:
                units.append(sent)
    chunks, buf = [], ""
    for u in units:
        is_heading = len(u) < 80 and bool(HEADING_RE.match(u))
        if buf and (
            len(buf) + len(u) + 1 > size
            or (is_heading and len(buf) >= size // 2)
        ):
            chunks.append(buf)
            buf = u
        else:
            buf = (buf + "\n" + u).strip() if buf else u
    if buf:
        chunks.append(buf)
    return chunks


def _bigrams(s: str) -> set:
    """字符二元组，用于中英文混合的轻量相关性打分。"""
    s = re.sub(r"[\s\W_]+", "", s.lower())
    if len(s) < 2:
        return {s} if s else set()
    return {s[i : i + 2] for i in range(len(s) - 1)}


def retrieve_chunk_indices(query: str, chunks, grams, top_k: int = DOC_TOP_K, budget: int = DOC_BUDGET) -> list:
    """挑出与选中文字最相关的片段下标，按原文顺序返回。"""
    if not chunks or budget <= 0:
        return []
    picked, total = [], 0
    q = _bigrams(query)
    if len(q) >= 4 and grams and len(grams) == len(chunks):
        scored = []
        for i, g in enumerate(grams):
            hit = len(q & g)
            if hit:
                scored.append((hit / len(q), i))
        scored.sort(key=lambda x: (-x[0], x[1]))
        # 只保留与最佳片段相关性相当的块，避免把弱相关的无关章节带进上下文
        cutoff = max(0.08, scored[0][0] * 0.3) if scored else 1.0
        for score, i in scored:
            if score < cutoff or len(picked) >= top_k:
                break
            c = chunks[i]
            if picked and total + len(c) > budget:
                continue
            picked.append(i)
            total += len(c)
        # 附带第一块，帮助模型把握文档主题（预算允许时）
        if picked and 0 not in picked and len(chunks) > 1 and total + len(chunks[0]) <= budget:
            picked.append(0)
    if not picked:  # 没有命中或选中太短：退回开头几块
        for i, c in enumerate(chunks):
            if len(picked) >= top_k:
                break
            if picked and total + len(c) > budget:
                continue
            picked.append(i)
            total += len(c)
    picked.sort()
    return picked


def retrieve_chunks(query: str, chunks, grams, top_k: int = DOC_TOP_K, budget: int = DOC_BUDGET) -> list:
    """挑出与选中文字最相关的片段，按原文顺序返回。"""
    return [chunks[i] for i in retrieve_chunk_indices(query, chunks, grams, top_k, budget)]


def doc_query_relevant(query: str, chunks, grams) -> bool:
    """判断提问词是否能在文档中找到相关内容（阈值与检索一致）。"""
    if not chunks:
        return False
    q = _bigrams(query)
    if len(q) >= 4 and grams and len(grams) == len(chunks):
        best = max((len(q & g) / len(q) for g in grams), default=0.0)
        return best >= 0.08
    # 短查询无法用二元组打分时，直接看原文是否包含
    text = re.sub(r"\s+", "", query or "")
    if len(text) >= 2:
        return any(text in re.sub(r"\s+", "", c) for c in chunks)
    # 查询过短，无法判断，按“有相关”处理，避免误触发联网搜索
    return True


def context_too_long(detail: str) -> bool:
    """识别接口返回的上下文超限错误。"""
    low = (detail or "").lower()
    return (
        "too long" in low
        or "exceeds max" in low
        or "maximum context" in low
        or ("context" in low and "exceed" in low)
        or "上下文过长" in low
        or "超出" in low
    )


def shrink_doc_chunks(chunks):
    """上下文超限时把文档片段总量减半，保证总量确实下降。"""
    total = sum(len(c) for c in chunks)
    if total <= 0:
        return chunks
    target = max(1000, total // 2)
    out, used = [], 0
    for c in chunks:
        remain = target - used
        if remain <= 0:
            break
        if len(c) <= remain:
            out.append(c)
            used += len(c)
        else:
            out.append(c[:remain])
            used = target
            break
    return out


class App:
    def __init__(self) -> None:
        self.cfg = load_config()
        self.cfg["topmost"] = True  # 每次启动都默认置顶
        self.listening = False
        self._resume_listen_on_restore = False
        self.gen = 0
        self.answer_text = ""
        self.last_text = ""
        self.last_text_at = 0.0
        self.last_click = (0.0, 0.0, 0.0)
        self.press = None
        self.press_inside = False
        self.win_rect = (0, 0, 0, 0)
        self._root_hwnd = 0
        self._pet_hwnd = 0
        self._capture_lock = threading.Lock()
        self._capture_seq = 0
        self._last_hook_check = 0.0
        self.msg_q: "queue.Queue[tuple]" = queue.Queue()
        self._moved_by_self = False
        self.footer_hidden = False
        self.pet = None
        self.pet_photo = None
        self.pet_drag = None
        self.pet_size = 128
        self.pet_exited = False
        self.balance_loading = False
        self.balance_bubble = None
        self._bubble_after = None
        self._bubble_size = (0, 0)
        self._bubble_anchor = (22, 0)
        self._bubble_kind = "idle"
        self._bubble_dib = None
        self._bubble_hwnd = 0
        self._bubble_alpha = 255
        self._fade_start = None
        self._fade_mode = "out"
        self._pet_menu_obj = None
        self.pet_anim = None
        self._pet_preloaded = None
        self._pet_preloading = False
        self._bubble_img_cache = {}
        self._bubble_font_cache = {}
        self.tray = None
        self._egg_after = None
        self._idle_first = True
        self._idle_bag = []
        self._idle_followup = None
        self._last_idle_text = ""
        self._qa_work_idx = 0
        self._last_work_bubble_at = 0.0
        self.ask_grip = None

        # 文档上下文（支持一次加载多个文档并常驻内存，提问时跨文档检索相关片段）
        self.doc_lock = threading.Lock()
        self.doc_gen = 0
        self.docs = []
        self.doc_path = None
        self.doc_text = ""
        self.doc_total_chars = 0
        self.doc_chunks = ()
        self.doc_sources = ()
        self.doc_grams = ()
        self.doc_mtime = 0.0

        # 历史问答（每次成功解答后保存到 history.json）
        self.history = self._load_history()
        self.history_win = None
        self.current_question = ""

        self.root = tk.Tk()
        self.root.withdraw()  # 先隐藏，等界面与尺寸就绪后一次性显示
        self.root.title("划词问答")
        self._apply_icon(self.root)
        self.root.configure(bg=BG)

        # 界面缩放系数（96 DPI = 1.0）：像素尺寸随屏幕缩放
        self.ui = 1.0
        try:
            self.ui = max(1.0, float(self.root.tk.call("tk", "scaling")) / (96 / 72))
        except Exception:
            pass
        self.head_h = int(50 * self.ui)
        self.brand_w = int(172 * self.ui)
        self._bg_brushes = ()
        self._wndproc_ref = None
        self._old_wndproc = None
        self._subclassed_hwnd = 0
        # 顶栏里的罗小黑设定图高清头像（缺少 Pillow 时自动省略）
        self.mascot = None
        try:
            from PIL import Image, ImageTk

            src = Image.open(resource_path("app_mascot.png")).convert("RGBA")
            side = int(42 * self.ui)
            self.mascot = ImageTk.PhotoImage(src.resize((side, side), Image.LANCZOS))
        except Exception:
            self.mascot = None

        self.root.minsize(380, 400)
        self.root.geometry(self._initial_geometry())
        self.root.attributes("-topmost", bool(self.cfg.get("topmost", True)))
        try:
            self.root.attributes("-alpha", 0.97)
        except Exception:
            pass
        self.root.protocol("WM_DELETE_WINDOW", self.hide_to_tray)
        self.root.bind("<Unmap>", self._on_minimize)
        self.root.bind("<Map>", self._on_restore)
        self.root.after(600, self._titlebar)

        self._build_ui()
        self.root.update_idletasks()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        need_w = max(430, min(self.root.winfo_reqwidth(), 560))
        need_h = min(self.root.winfo_reqheight(), sh - 100)
        pos = self.cfg.get("window_pos")
        if isinstance(pos, list) and len(pos) == 2:
            x, y = int(pos[0]), int(pos[1])
        else:
            x, y = sw - need_w - 40, 140
        x = max(20, min(x, sw - need_w - 20))
        y = max(20, min(y, sh - need_h - 60))
        self.root.geometry(f"{need_w}x{need_h}+{x}+{y}")
        self.root.update()  # 先把界面绘制完成，避免首帧空白小窗
        self._root_hwnd = self._hwnd(self.root)
        self._titlebar()
        self._install_bg_guard()
        self.std_h = 0
        self.root.deiconify()
        self.root.lift()
        self.root.update_idletasks()
        self.std_h = self.root.winfo_height()  # 主窗口标准高度（初版布局）

        # 全局鼠标 & 热键监听
        self.mouse_listener = None
        self._ensure_mouse_listener(refresh=False)

        self.hotkeys = None
        try:
            self.hotkeys = keyboard.GlobalHotKeys(
                {"<ctrl>+<alt>+q": lambda: self.msg_q.put(("toggle", 0, None))}
            )
            self.hotkeys.daemon = True
            self.hotkeys.start()
        except Exception:
            self.hotkeys = None
            log("注册全局热键失败\n" + traceback.format_exc())

        self._update_win_rect()
        # 启动后系统托盘立即呈现；桌宠在后台低优先级分片解码贴图后无卡顿弹出，保证启动瞬间鼠标丝滑
        if self.cfg.get("pet_enabled"):
            self._start_async_pet_boot()
        self.root.after(80, self._ensure_tray)
        self.root.after(40, self._pump)
        self.root.after(300, self._autoload_doc)

    # ---------------------------------------------------------------- UI
    def _initial_geometry(self) -> str:
        pos = self.cfg.get("window_pos")
        if isinstance(pos, list) and len(pos) == 2:
            return f"430x500+{int(pos[0])}+{int(pos[1])}"
        sw = self.root.winfo_screenwidth()
        return f"430x500+{max(0, sw - 470)}+140"

    def _hwnd(self, win=None) -> int:
        try:
            return int(ctypes.windll.user32.GetAncestor(int((win or self.root).winfo_id()), 2))
        except Exception:
            return 0

    def _icon_file(self) -> Path:
        for name in ("app_mag_v114.ico", "app_mag_v113.ico", "app_mag_v112.ico", "app_mag_v111.ico", "app_mag_v110.ico", "app_mag_v109.ico", "app.ico"):
            p = resource_path(name)
            if p.exists():
                return p
        return resource_path("app.ico")

    def _apply_icon(self, win) -> None:
        """按 DPI 精确加载图标尺寸，避免任务栏把大图缩放后发虚。"""
        ico = str(self._icon_file())
        try:
            win.iconbitmap(ico)
        except Exception:
            pass
        try:
            win.update_idletasks()
            hwnd = self._hwnd(win)
            if not hwnd:
                return
            u = ctypes.WinDLL("user32")
            u.GetDpiForWindow.argtypes = [ctypes.c_void_p]
            u.GetDpiForWindow.restype = ctypes.c_uint
            dpi = int(u.GetDpiForWindow(ctypes.c_void_p(hwnd))) or 96
            u.LoadImageW.argtypes = [
                ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_uint,
                ctypes.c_int, ctypes.c_int, ctypes.c_uint,
            ]
            u.LoadImageW.restype = ctypes.c_void_p
            u.SendMessageW.argtypes = [
                ctypes.c_void_p, ctypes.c_uint, ctypes.c_void_p, ctypes.c_void_p
            ]
            if not hasattr(self, "_icon_cache"):
                self._icon_cache = {}
            # 小图标供任务栏/标题栏，大图标供 Alt+Tab；按 96 DPI 基准乘缩放
            for slot, cx in ((0, round(24 * dpi / 96)), (1, round(32 * dpi / 96))):
                key = (slot, cx)
                hicon = self._icon_cache.get(key)
                if not hicon:
                    hicon = u.LoadImageW(None, ico, 1, cx, cx, 0x00000010)
                    if hicon:
                        self._icon_cache[key] = hicon
                if hicon:
                    u.SendMessageW(ctypes.c_void_p(hwnd), 0x80, slot, hicon)
        except Exception:
            log("设置窗口图标失败\n" + traceback.format_exc())

    def _fit_on_screen(self) -> None:
        """按窗口的真实像素尺寸把窗口收进屏幕内，避免高 DPI 下溢出。"""
        try:
            self.root.update_idletasks()
            hwnd = self._hwnd()
            rect = wintypes.RECT()
            if not hwnd or not ctypes.windll.user32.GetWindowRect(hwnd, ctypes.byref(rect)):
                return
            sw = ctypes.windll.user32.GetSystemMetrics(0)
            sh = ctypes.windll.user32.GetSystemMetrics(1)
            w, h = rect.right - rect.left, rect.bottom - rect.top
            x = max(20, min(rect.left, sw - w - 20))
            y = max(20, min(rect.top, sh - h - 50))
            if (x, y) != (rect.left, rect.top):
                self.root.geometry(f"+{x}+{y}")
        except Exception:
            log("窗口位置校正失败\n" + traceback.format_exc())

    def _fit_window_on_screen(self, win) -> None:
        """把子窗口按真实像素收进屏幕，避免高 DPI 或居于屏幕右侧时溢出。"""
        try:
            win.update_idletasks()
            hwnd = int(ctypes.windll.user32.GetAncestor(int(win.winfo_id()), 2))
            rect = wintypes.RECT()
            if not hwnd or not ctypes.windll.user32.GetWindowRect(hwnd, ctypes.byref(rect)):
                return
            sw = ctypes.windll.user32.GetSystemMetrics(0)
            sh = ctypes.windll.user32.GetSystemMetrics(1)
            w, h = rect.right - rect.left, rect.bottom - rect.top
            x = max(10, min(rect.left, sw - w - 10))
            y = max(10, min(rect.top, sh - h - 40))
            if (x, y) != (rect.left, rect.top):
                ctypes.windll.user32.SetWindowPos(hwnd, 0, x, y, 0, 0, 0x0001 | 0x0004)
        except Exception:
            log("窗口位置校正失败\n" + traceback.format_exc())

    @staticmethod
    def _colorref(hex_color: str) -> int:
        c = hex_color.lstrip("#")
        r, g, b = int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)
        return (b << 16) | (g << 8) | r

    def _titlebar(self, win=None) -> None:
        try:
            hwnd = self._hwnd(win)
            if not hwnd:
                return
            dwm = ctypes.windll.dwmapi
            # 保持 0（浅色模式），避免 Win11 任务栏恢复窗口时先闪黑底；搭配深色 CaptionColor 系统会自动给按钮配浅色图标
            dark = ctypes.c_int(0)
            for attr in (20, 19):
                if dwm.DwmSetWindowAttribute(
                    hwnd, attr, ctypes.byref(dark), ctypes.sizeof(dark)
                ) == 0:
                    break
            # Windows 11 原生圆角 + 标题栏染色 + 液态玻璃亮白高光外框
            try:
                corner = ctypes.c_int(2)  # DWMWCP_ROUND
                dwm.DwmSetWindowAttribute(hwnd, 33, ctypes.byref(corner), ctypes.sizeof(corner))
            except Exception:
                pass
            for attr, hex_col in (
                (35, HEADER_L),     # DWMWA_CAPTION_COLOR
                (36, HEADER_FG),    # DWMWA_TEXT_COLOR
                (34, "#dde8db"),    # DWMWA_BORDER_COLOR：柔和液态玻璃亮边
            ):
                val = ctypes.c_int(self._colorref(hex_col))
                dwm.DwmSetWindowAttribute(
                    hwnd, attr, ctypes.byref(val), ctypes.sizeof(val)
                )
        except Exception:
            pass

    def _install_bg_guard(self) -> None:
        """为主窗口设置宣纸米白 Win32 背景画刷并拦截 WM_ERASEBKGND，避免恢复时闪黑框。"""
        try:
            hwnd = self._hwnd(self.root)
            if not hwnd or self._subclassed_hwnd == hwnd:
                return
            u = ctypes.WinDLL("user32")
            g = ctypes.WinDLL("gdi32")
            g.CreateSolidBrush.argtypes = [wintypes.DWORD]
            g.CreateSolidBrush.restype = ctypes.c_void_p
            g.DeleteObject.argtypes = [ctypes.c_void_p]
            u.FillRect.argtypes = [ctypes.c_void_p, ctypes.POINTER(wintypes.RECT), ctypes.c_void_p]
            u.GetClientRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
            u.SetClassLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
            u.SetClassLongPtrW.restype = ctypes.c_void_p

            head_br = g.CreateSolidBrush(self._colorref(HEADER_L))
            bg_br = g.CreateSolidBrush(self._colorref(BG))
            self._bg_brushes = (head_br, bg_br)
            # 为 TkTopLevel 类设置默认浅樱底刷（取代原本的 NULL 空白刷）
            u.SetClassLongPtrW(hwnd, -10, bg_br)

            LRESULT = ctypes.c_ssize_t
            WNDPROC = ctypes.WINFUNCTYPE(
                LRESULT, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM
            )
            u.CallWindowProcW.argtypes = [
                ctypes.c_void_p, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM
            ]
            u.CallWindowProcW.restype = LRESULT
            u.SetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
            u.SetWindowLongPtrW.restype = ctypes.c_void_p

            old_ref = {"ptr": None}

            def wndproc(h, msg, wp, lp):
                if msg == 0x0014 and wp:  # WM_ERASEBKGND
                    rc = wintypes.RECT()
                    if u.GetClientRect(h, ctypes.byref(rc)):
                        split = min(rc.bottom, self.head_h)
                        r_top = wintypes.RECT(rc.left, rc.top, rc.right, split)
                        r_bot = wintypes.RECT(rc.left, split, rc.right, rc.bottom)
                        u.FillRect(wp, ctypes.byref(r_top), head_br)
                        u.FillRect(wp, ctypes.byref(r_bot), bg_br)
                        return 1
                if msg == 0x0082 and old_ref["ptr"]:  # WM_NCDESTROY
                    u.SetWindowLongPtrW(h, -4, old_ref["ptr"])
                return u.CallWindowProcW(old_ref["ptr"], h, msg, wp, lp)

            cb = WNDPROC(wndproc)
            old_ptr = u.SetWindowLongPtrW(hwnd, -4, ctypes.cast(cb, ctypes.c_void_p))
            old_ref["ptr"] = old_ptr
            self._wndproc_ref = cb
            self._old_wndproc = old_ptr
            self._subclassed_hwnd = hwnd
        except Exception:
            log("背景防闪烁挂载失败\n" + traceback.format_exc())

    @staticmethod
    def _gradient(cv, w: int, h: int, c0: str, c1: str) -> None:
        """在画布上从左到右画一条横向渐变。"""
        a = tuple(int(c0[i : i + 2], 16) for i in (1, 3, 5))
        b = tuple(int(c1[i : i + 2], 16) for i in (1, 3, 5))
        for x in range(w):
            t = x / max(1, w - 1)
            color = "#%02x%02x%02x" % tuple(
                int(a[i] + (b[i] - a[i]) * t) for i in range(3)
            )
            cv.create_line(x, 0, x, h, fill=color)

    @staticmethod
    def _draw_round_rect(cv, x1: int, y1: int, x2: int, y2: int, r: int,
                         fill: str, outline: str = "", tags: str = "rr") -> None:
        """在 Canvas 上绘制锯齿平滑的圆角矩形（弧角 + 矩形 + 细边线）。"""
        r = max(1, min(r, (x2 - x1) // 2, (y2 - y1) // 2))
        boxes = (
            (x1, y1, x1 + 2 * r, y1 + 2 * r),
            (x2 - 2 * r, y1, x2, y1 + 2 * r),
            (x2 - 2 * r, y2 - 2 * r, x2, y2),
            (x1, y2 - 2 * r, x1 + 2 * r, y2),
        )
        starts = (90, 0, 270, 180)
        for box, start in zip(boxes, starts):
            cv.create_arc(*box, start=start, extent=90, style="pieslice",
                          fill=fill, outline="", tags=tags)
            if outline:
                cv.create_arc(*box, start=start, extent=90, style="arc",
                              outline=outline, tags=tags)
        cv.create_rectangle(x1 + r, y1, x2 - r, y2, fill=fill, outline="", tags=tags)
        cv.create_rectangle(x1, y1 + r, x2, y2 - r, fill=fill, outline="", tags=tags)
        if outline:
            cv.create_line(x1 + r, y1, x2 - r, y1, fill=outline, tags=tags)
            cv.create_line(x1 + r, y2, x2 - r, y2, fill=outline, tags=tags)
            cv.create_line(x1, y1 + r, x1, y2 - r, fill=outline, tags=tags)
            cv.create_line(x2, y1 + r, x2, y2 - r, fill=outline, tags=tags)

    @staticmethod
    def _hex_rgb(c: str) -> tuple:
        s = c.lstrip("#")
        return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)

    def _render_capsule_photo(
        self, w: int, h: int, parent_bg: str, fill: str, edge: str,
        sh: str, top_hi: str, rad: int, depth: int, dy: int, show_shadow: bool,
        sx: float = 1.0, sy: float = 1.0, bg_crop=None,
    ):
        """4 倍超采样 iOS 26/27 液态玻璃（Liquid Glass）单边无重框全圆角胶囊：
        静止态与原效果完全一致；支持传入父画布玻璃底图切片 bg_crop 实现零色块无缝叠合，以及 (sx, sy) 果冻回弹。"""
        if not hasattr(self, "_btn_img_cache"):
            self._btn_img_cache = {}
        if not hasattr(self, "_btn_rgba_cache"):
            self._btn_rgba_cache = {}

        is_rest = abs(sx - 1.0) < 1e-3 and abs(sy - 1.0) < 1e-3
        base_key = (w, h, fill, edge, sh, top_hi, rad, depth, dy, show_shadow)
        if is_rest and bg_crop is None:
            rest_key = (base_key, parent_bg)
            hit = self._btn_img_cache.get(rest_key)
            if hit is not None:
                return hit
        try:
            import numpy as np
            from PIL import Image, ImageDraw, ImageFilter, ImageTk
        except Exception:
            return None

        p_rgb = self._hex_rgb(parent_bg)
        rgba_im = self._btn_rgba_cache.get(base_key)
        if rgba_im is None:
            S = 4
            W, H = w * S, h * S
            f_rgb = self._hex_rgb(fill)
            e_rgb = self._hex_rgb(edge)
            sh_rgb = self._hex_rgb(sh)
            hi_rgb = self._hex_rgb(top_hi) if top_hi else (255, 255, 255)
            is_dark = (0.299 * f_rgb[0] + 0.587 * f_rgb[1] + 0.114 * f_rgb[2]) < 145.0

            canvas = Image.new("RGBA", (W, H), (0, 0, 0, 0))
            pad_x = int(1.8 * S)
            y_top = max(S // 2, dy * S)
            y_bot = H - int(1.5 * S) - max(depth, 1) * S + dy * S
            if y_bot <= y_top + 8:
                y_bot = H - S
            bh = y_bot - y_top
            bw = W - 2 * pad_x
            r_px = max(6, min(bh // 2, bw // 2))

            # 1. 轻盈弥散悬浮柔影（无生硬实线）
            if show_shadow and depth > 0:
                sh_layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
                ImageDraw.Draw(sh_layer).rounded_rectangle(
                    [pad_x + S, y_top + int(1.8 * S), W - pad_x - S, min(H - 1, y_bot + int(2.2 * S))],
                    radius=r_px, fill=sh_rgb + (115 if is_dark else 88,),
                )
                sh_layer = sh_layer.filter(ImageFilter.GaussianBlur(radius=1.8 * S))
                canvas = Image.alpha_composite(canvas, sh_layer)

            # 2. 胶囊裁剪蒙版 + 液态玻璃渐变内体
            mask = Image.new("L", (W, H), 0)
            ImageDraw.Draw(mask).rounded_rectangle([pad_x, y_top, W - pad_x, y_bot], radius=r_px, fill=255)

            body = Image.new("RGBA", (W, H), (0, 0, 0, 0))
            bd = ImageDraw.Draw(body)
            for yy in range(y_top, y_bot + 1):
                t = (yy - y_top) / max(1.0, float(bh))
                if is_dark:
                    if t < 0.48:
                        k = (1.0 - t / 0.48) ** 1.55 * 0.25
                        col = tuple(min(255, int(f_rgb[c] + (255 - f_rgb[c]) * k)) for c in range(3))
                    elif t > 0.74:
                        k = ((t - 0.74) / 0.26) ** 1.45 * 0.18
                        col = (
                            min(255, int(f_rgb[0] + (148 - f_rgb[0]) * k)),
                            min(255, int(f_rgb[1] + (234 - f_rgb[1]) * k)),
                            min(255, int(f_rgb[2] + (188 - f_rgb[2]) * k)),
                        )
                    else:
                        col = f_rgb
                else:
                    if t < 0.46:
                        k = (1.0 - t / 0.46) ** 1.35 * 0.74
                        col = tuple(min(255, int(f_rgb[c] + (255 - f_rgb[c]) * k)) for c in range(3))
                    elif t > 0.76:
                        k = ((t - 0.76) / 0.24) ** 1.4 * 0.30
                        col = tuple(min(255, int(f_rgb[c] + (255 - f_rgb[c]) * k)) for c in range(3))
                    else:
                        col = f_rgb
                bd.line([(pad_x, yy), (W - pad_x, yy)], fill=col + (255,))

            # 3. 顶部柔和水滴弯月反光（大羽化自然融入）
            dome = Image.new("RGBA", (W, H), (0, 0, 0, 0))
            dome_h = max(6, int(bh * 0.46))
            ImageDraw.Draw(dome).rounded_rectangle(
                [pad_x + int(2.2 * S), y_top + int(1.2 * S), W - pad_x - int(2.2 * S), y_top + dome_h],
                radius=max(4, dome_h // 2),
                fill=(255, 255, 255, 44 if is_dark else 96),
            )
            dome = dome.filter(ImageFilter.GaussianBlur(radius=2.6 * S))
            body = Image.alpha_composite(body, dome)

            br, bg_c, bb, _ = body.split()
            body = Image.merge("RGBA", (br, bg_c, bb, mask))
            canvas = Image.alpha_composite(canvas, body)

            # 4. 单圈无重线 iOS 菲涅尔液态玻璃光边
            rim_stroke = Image.new("L", (W, H), 0)
            rw = max(4, int(round(1.25 * S)))
            ImageDraw.Draw(rim_stroke).rounded_rectangle(
                [pad_x, y_top, W - pad_x, y_bot], radius=r_px, outline=255, width=rw,
            )
            yy_g, xx_g = np.mgrid[0:H, 0:W]
            nx = (xx_g - W * 0.5) / max(1.0, bw * 0.5)
            ny = (yy_g - (y_top + bh * 0.5)) / max(1.0, bh * 0.5)
            tl = np.clip((-0.55 * nx - 0.83 * ny), 0.0, 1.3) / 1.1
            br_k = np.clip((0.55 * nx + 0.83 * ny), 0.0, 1.3) / 1.1
            shine = np.clip((tl ** 1.15) * 0.96 + (br_k ** 1.65) * 0.52, 0.0, 1.0) if top_hi else np.zeros_like(tl)

            rim_rgb = np.zeros((H, W, 4), dtype=np.uint8)
            for c in range(3):
                rim_rgb[:, :, c] = np.clip(e_rgb[c] + (hi_rgb[c] - e_rgb[c]) * shine, 0, 255).astype(np.uint8)
            base_a = 215.0 if is_dark else 165.0
            rim_a = np.clip(base_a + (252.0 - base_a) * shine, 0.0, 255.0)
            rim_rgb[:, :, 3] = (rim_a * (np.array(rim_stroke, dtype=np.float32) / 255.0)).astype(np.uint8)
            canvas = Image.alpha_composite(canvas, Image.fromarray(rim_rgb, "RGBA"))

            rgba_im = canvas.convert("RGBa").resize((w, h), Image.LANCZOS).convert("RGBA")
            if len(self._btn_rgba_cache) > 192:
                self._btn_rgba_cache.clear()
            self._btn_rgba_cache[base_key] = rgba_im

        if bg_crop is not None and bg_crop.size == (w, h):
            bg_im = bg_crop.convert("RGBA")
        else:
            bg_im = Image.new("RGBA", (w, h), p_rgb + (255,))
        if is_rest:
            comp = Image.alpha_composite(bg_im, rgba_im).convert("RGB")
            photo = ImageTk.PhotoImage(comp)
            if bg_crop is None:
                if len(self._btn_img_cache) > 256:
                    self._btn_img_cache.clear()
                self._btn_img_cache[(base_key, parent_bg)] = photo
            return photo

        # 果冻挤压/回弹帧：直接以中心缩放缓存好的透明玻璃胶囊（<0.4ms，60fps 极度顺滑）
        nw = max(4, int(round(w * sx)))
        nh = max(4, int(round(h * sy)))
        scaled = rgba_im.convert("RGBa").resize((nw, nh), Image.BILINEAR).convert("RGBA")
        ox = (w - nw) // 2
        oy = (h - nh) // 2
        # 支持轻微向外膨胀（nw > w 或 nh > h）时自动居中裁剪，绝不越界报错
        sx0 = max(0, -ox)
        sy0 = max(0, -oy)
        dx0 = max(0, ox)
        dy0 = max(0, oy)
        cw = min(w - dx0, nw - sx0)
        ch = min(h - dy0, nh - sy0)
        if cw > 0 and ch > 0:
            crop = scaled.crop((sx0, sy0, sx0 + cw, sy0 + ch))
            bg_im.alpha_composite(crop, (dx0, dy0))
        return ImageTk.PhotoImage(bg_im.convert("RGB"))

    def _mkbtn(self, parent, text, cmd, primary=False, font_size=9, in_header=False, fixed_width=None):
        """立体柔和超采样圆角胶囊按钮：随按钮当前明暗自动匹配柔和投影与边线，无锯齿无黑边。"""
        import tkinter.font as tkfont

        if primary:
            bg, abg, edge = ACCENT, ACCENT_HOVER, "#245740"
            fg = "#ffffff"
        elif in_header:
            bg, abg, edge = HEADER_BTN, HEADER_BTN_HOVER, HEADER_BTN_EDGE
            fg = HEADER_FG
        else:
            bg, abg, edge = BTN_BG, "#e6f0e1", BORDER
            fg = TEXT_SOFT

        try:
            parent_bg = parent.cget("bg")
        except Exception:
            parent_bg = BG

        weight = "bold" if primary else "normal"
        fnt = tkfont.Font(family=FONT, size=font_size, weight=weight)
        padx = int((14 if primary else 12) * self.ui)
        pady = int(5.5 * self.ui)
        rad = int(9 * self.ui)
        depth = max(1, int(round(1.5 * self.ui)))

        cv = tk.Canvas(parent, bg=parent_bg, bd=0, highlightthickness=0, cursor="hand2")
        st = {
            "text": text,
            "cmd": cmd,
            "bg": bg,
            "abg": abg,
            "edge": edge,
            "fg": fg,
            "in_header": in_header or primary,
            "state": "normal",
            "hover": False,
            "down": False,
            "size": None,
            "fixed_w": fixed_width,
            "photo": None,
            "sx": 1.0,
            "sy": 1.0,
            "anim": None,
        }

        def stop_anim():
            aid = st.get("anim")
            if aid is not None:
                try:
                    cv.after_cancel(aid)
                except Exception:
                    pass
                st["anim"] = None

        def start_jelly(mode: str):
            """果冻物理弹动：按下时横向微展纵向压扁，松手时阻尼弹性来回 Q 弹回位。"""
            stop_anim()
            t0 = time.monotonic()

            def tick():
                st["anim"] = None
                try:
                    if not cv.winfo_exists():
                        return
                except Exception:
                    return
                dt = time.monotonic() - t0
                if mode == "press":
                    dur = 0.085
                    p = min(1.0, dt / dur)
                    e = 1.0 - (1.0 - p) ** 3
                    st["sx"] = 1.0 + 0.048 * e
                    st["sy"] = 1.0 - 0.135 * e
                    redraw()
                    if p < 1.0 and st["down"]:
                        st["anim"] = cv.after(16, tick)
                else:
                    dur = 0.34
                    if dt >= dur:
                        st["sx"], st["sy"] = 1.0, 1.0
                        redraw()
                        return
                    # 体积守恒阻尼余弦果冻回弹：压扁 -> 竖向弹高 -> 横向轻展 -> 细微果冻余震 -> 静止
                    wave = math.exp(-8.2 * dt) * math.cos(2.0 * math.pi * 3.2 * dt)
                    st["sx"] = 1.0 + 0.055 * wave
                    st["sy"] = 1.0 - 0.125 * wave
                    redraw()
                    st["anim"] = cv.after(16, tick)

            tick()

        def measure():
            tw = fnt.measure(st["text"])
            if st["fixed_w"]:
                w = max(st["fixed_w"], tw + int(14 * self.ui))
            else:
                w = tw + 2 * padx
            h = fnt.metrics("linespace") + 2 * pady + depth
            cv.configure(width=w, height=h)
            return w, h

        def redraw(_event=None, force=True):
            w = cv.winfo_width()
            h = cv.winfo_height()
            if w < 4 or h < 4:
                w, h = int(cv.cget("width")), int(cv.cget("height"))
            if not force and st["size"] == (w, h):
                return
            st["size"] = (w, h)
            cv.delete("btn")
            disabled = st["state"] == "disabled"
            hot = not disabled and (st["hover"] or st["down"])
            fill = st["abg"] if hot else st["bg"]
            fg_col = SUB if disabled else st["fg"]
            fr, fg_c, fb = self._hex_rgb(fill)
            is_dark = (0.299 * fr + 0.587 * fg_c + 0.114 * fb) < 145.0
            if is_dark:
                aedge = "#193e2d"
                sh_col = "#214b37"
                top_hi = "#d8faea"
            else:
                aedge = ACCENT
                sh_col = "#b6c7b5" if st["in_header"] else "#c8cbc0"
                top_hi = "#ffffff"
            edge_col = BORDER if disabled else (aedge if hot else st["edge"])
            dy = 1 if (st["down"] and not disabled) else 0
            show_sh = (not disabled) and (not st["down"])
            sx_v = 1.0 if disabled else st["sx"]
            sy_v = 1.0 if disabled else st["sy"]
            bg_slice = getattr(parent, "_crop_for_child", lambda *_a: None)(cv, w, h)
            photo = self._render_capsule_photo(
                w, h, parent_bg, fill, edge_col, sh_col,
                "" if disabled else top_hi, rad, depth, dy, show_sh,
                sx=sx_v, sy=sy_v, bg_crop=bg_slice,
            )
            if photo is not None:
                st["photo"] = photo
                cv.create_image(0, 0, image=photo, anchor="nw", tags="btn")
            else:
                if show_sh:
                    self._draw_round_rect(cv, 0, depth, w - 1, h - 1, rad, fill=sh_col, outline="", tags="btn")
                self._draw_round_rect(cv, 0, dy, w - 1, h - 1 - depth + dy, rad, fill=fill, outline=edge_col, tags="btn")
            text_dy = dy + int(round((1.0 - sy_v) * 6.0))
            cv.create_text(w // 2, (h - depth) // 2 + text_dy, text=st["text"], fill=fg_col, font=fnt, tags="btn")

        def on_enter(_e):
            if st["state"] != "disabled":
                st["hover"] = True
                redraw()

        def on_leave(_e):
            was_down = st["down"]
            st["hover"] = False
            st["down"] = False
            if was_down:
                start_jelly("release")
            else:
                redraw()

        def on_press(_e):
            if st["state"] != "disabled":
                st["down"] = True
                start_jelly("press")

        def on_release(e):
            was_down = st["down"]
            st["down"] = False
            if was_down:
                start_jelly("release")
            else:
                redraw()
            if was_down and st["state"] != "disabled" and st["cmd"]:
                if 0 <= e.x <= cv.winfo_width() and 0 <= e.y <= cv.winfo_height():
                    st["cmd"]()

        def config_btn(**kw):
            need_size = False
            if "text" in kw:
                st["text"] = kw.pop("text")
                need_size = True
            if "command" in kw:
                st["cmd"] = kw.pop("command")
            if "state" in kw:
                st["state"] = kw.pop("state")
                cv.configure(cursor="" if st["state"] == "disabled" else "hand2")
            for k, sk in (
                ("bg", "bg"),
                ("activebackground", "abg"),
                ("fg", "fg"),
                ("highlightbackground", "edge"),
            ):
                if k in kw:
                    st[sk] = kw.pop(k)
            kw.pop("activeforeground", None)
            if kw:
                tk.Canvas.configure(cv, **kw)
            if need_size:
                measure()
            redraw()

        cv.config = config_btn
        cv.configure = config_btn
        cv._force_redraw = lambda: redraw(force=True)
        measure()
        redraw()
        cv.bind("<Configure>", lambda _e: redraw(force=False))
        cv.bind("<Enter>", on_enter)
        cv.bind("<Leave>", on_leave)
        cv.bind("<ButtonPress-1>", on_press)
        cv.bind("<ButtonRelease-1>", on_release)
        return cv

    def _mkpill_toggle(self, parent, text: str, var: tk.BooleanVar, cmd):
        """顶栏专用胶囊开关（用于「置顶」等状态切换）。"""
        import tkinter.font as tkfont

        fnt = tkfont.Font(family=FONT, size=9)
        padx = int(10 * self.ui)
        pady = int(4 * self.ui)
        rad = int(8 * self.ui)
        try:
            parent_bg = parent.cget("bg")
        except Exception:
            parent_bg = HEADER_R

        cv = tk.Canvas(parent, bg=parent_bg, bd=0, highlightthickness=0, cursor="hand2")
        st = {"hover": False, "down": False, "size": None, "sx": 1.0, "sy": 1.0, "anim": None}

        def stop_anim():
            aid = st.get("anim")
            if aid is not None:
                try:
                    cv.after_cancel(aid)
                except Exception:
                    pass
                st["anim"] = None

        def start_jelly(mode: str):
            stop_anim()
            t0 = time.monotonic()

            def tick():
                st["anim"] = None
                try:
                    if not cv.winfo_exists():
                        return
                except Exception:
                    return
                dt = time.monotonic() - t0
                if mode == "press":
                    p = min(1.0, dt / 0.085)
                    e = 1.0 - (1.0 - p) ** 3
                    st["sx"] = 1.0 + 0.048 * e
                    st["sy"] = 1.0 - 0.135 * e
                    redraw()
                    if p < 1.0 and st["down"]:
                        st["anim"] = cv.after(16, tick)
                else:
                    if dt >= 0.34:
                        st["sx"], st["sy"] = 1.0, 1.0
                        redraw()
                        return
                    wave = math.exp(-8.2 * dt) * math.cos(2.0 * math.pi * 3.2 * dt)
                    st["sx"] = 1.0 + 0.055 * wave
                    st["sy"] = 1.0 - 0.125 * wave
                    redraw()
                    st["anim"] = cv.after(16, tick)

            tick()

        def measure():
            w = fnt.measure("✓ " + text) + 2 * padx
            h = fnt.metrics("linespace") + 2 * pady
            cv.configure(width=w, height=h)
            return w, h

        def redraw(_event=None, force=True):
            w = cv.winfo_width()
            h = cv.winfo_height()
            if w < 4 or h < 4:
                w, h = int(cv.cget("width")), int(cv.cget("height"))
            if not force and st["size"] == (w, h):
                return
            st["size"] = (w, h)
            cv.delete("pill")
            on = bool(var.get())
            if on:
                fill = "#f2f9ee" if st["hover"] else "#f8fcf5"
                edge = ACCENT if st["hover"] else "#76a27e"
                fg_col = HEADER_FG
                label = "✓ " + text
            else:
                fill = "#f3f6ef" if st["hover"] else "#e3ece0"
                edge = "#85a689" if st["hover"] else "#b6c9b4"
                fg_col = HEADER_SUB
                label = text
            dy = 1 if st["down"] else 0
            bg_slice = getattr(parent, "_crop_for_child", lambda *_a: None)(cv, w, h)
            photo = self._render_capsule_photo(
                w, h, parent_bg, fill, edge, "#b7c8b6", "#ffffff", rad, 2, dy, not st["down"],
                sx=st["sx"], sy=st["sy"], bg_crop=bg_slice,
            )
            if photo is not None:
                st["photo"] = photo
                cv.create_image(0, 0, image=photo, anchor="nw", tags="pill")
            else:
                self._draw_round_rect(cv, 0, 1, w - 1, h - 1, rad, fill="#c4d3c2", outline="", tags="pill")
                self._draw_round_rect(cv, 0, 0, w - 1, h - 2, rad, fill=fill, outline=edge, tags="pill")
            text_dy = dy + int(round((1.0 - st["sy"]) * 6.0))
            cv.create_text(w // 2, (h - 1) // 2 + text_dy, text=label, fill=fg_col, font=fnt, tags="pill")

        def on_press(_e):
            st["down"] = True
            start_jelly("press")

        def on_leave(_e):
            was_down = st["down"]
            st["hover"] = False
            st["down"] = False
            if was_down:
                start_jelly("release")
            else:
                redraw()

        def on_click(e):
            was_down = st["down"]
            st["down"] = False
            if was_down and 0 <= e.x <= cv.winfo_width() and 0 <= e.y <= cv.winfo_height():
                var.set(not bool(var.get()))
                start_jelly("release")
                if cmd:
                    cmd()
            elif was_down:
                start_jelly("release")

        cv._force_redraw = lambda: redraw(force=True)
        measure()
        redraw()
        cv.bind("<Configure>", lambda _e: redraw(force=False))
        cv.bind("<Enter>", lambda _e: (st.__setitem__("hover", True), redraw()))
        cv.bind("<Leave>", on_leave)
        cv.bind("<ButtonPress-1>", on_press)
        cv.bind("<ButtonRelease-1>", on_click)
        return cv

    def _section_label(self, parent, text: str, bar_color: str = SKY) -> None:
        """带竖条的小节标题。"""
        bar = tk.Frame(parent, bg=bar_color, width=3, height=13)
        bar.pack(side="left", padx=(2, 7), pady=1)
        tk.Label(parent, text=text, fg=TEXT_SOFT, bg=BG, font=(FONT, 9, "bold")).pack(side="left")

    def _render_card_photo(self, w: int, h: int, parent_bg: str, fill: str, outline: str, radius: int, glass_sheen: bool = False):
        """2 倍超采样圆角悬浮卡片（内芯纯色，杜绝内部 Frame 矩形接缝）：
        - glass_sheen=True（设置页输入槽 / 提示卡）：通透菲涅尔液态玻璃光边；
        - glass_sheen=False（提问内容 / AI 解答阅读框）：柔润雾面毛玻璃（Frosted Matte）漫反射珠光柔边 + 轻雾环境晕，护眼且与液态玻璃自然衔接。"""
        if not hasattr(self, "_card_img_cache"):
            self._card_img_cache = {}
        key = (w, h, parent_bg, fill, outline, radius, glass_sheen)
        hit = self._card_img_cache.get(key)
        if hit is not None:
            return hit
        try:
            import numpy as np
            from PIL import Image, ImageDraw, ImageFilter, ImageTk
        except Exception:
            return None

        S = 2
        W, H = w * S, h * S
        p_rgb = self._hex_rgb(parent_bg)
        f_rgb = self._hex_rgb(fill)
        o_rgb = self._hex_rgb(outline)
        sh_rgb = self._hex_rgb(CARD_SHADOW)
        is_focus = (outline == ACCENT)

        pad_x = 2 * S
        y_top = 1 * S
        y_bot = H - 3 * S
        if y_bot <= y_top + 8:
            y_bot = H - S
        bw = W - 2 * pad_x
        bh = y_bot - y_top
        r_px = max(8, min(radius * S, bw // 2, bh // 2))

        canvas = Image.new("RGBA", (W, H), p_rgb + (255,))

        # 1. 柔和雾化环境过渡晕（让雾面阅读卡与背景/液态玻璃柔和衔接，不生硬割裂）
        sh = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        if is_focus and not glass_sheen:
            ImageDraw.Draw(sh).rounded_rectangle(
                [pad_x - S, y_top, W - pad_x + S, min(H - 1, y_bot + 2 * S)],
                radius=r_px + S, fill=o_rgb + (78,),
            )
        else:
            ImageDraw.Draw(sh).rounded_rectangle(
                [pad_x, y_top + 2 * S, W - pad_x, min(H - 1, y_bot + 2 * S)],
                radius=r_px, fill=sh_rgb + (115 if glass_sheen else 98,),
            )
        sh = sh.filter(ImageFilter.GaussianBlur(radius=(1.8 if glass_sheen else 2.2) * S))
        canvas = Image.alpha_composite(canvas, sh)

        # 2. 雾面磨砂暖白内芯（全幅均匀纯色，与内部 Text 100% 融为一体，零内框接缝）
        mask = Image.new("L", (W, H), 0)
        ImageDraw.Draw(mask).rounded_rectangle([pad_x, y_top, W - pad_x, y_bot], radius=r_px, fill=255)
        body = Image.new("RGBA", (W, H), f_rgb + (255,))
        br, bg_c, bb, _ = body.split()
        body = Image.merge("RGBA", (br, bg_c, bb, mask))
        canvas = Image.alpha_composite(canvas, body)

        # 3. 边缘：液态玻璃用清亮菲涅尔光边；雾面阅读卡用微雾柔化珠光磨砂边（与液态玻璃同源光向、柔和承接）
        rim_stroke = Image.new("L", (W, H), 0)
        rw = max(2, int(round((1.45 if is_focus else (1.25 if glass_sheen else 1.35)) * S)))
        ImageDraw.Draw(rim_stroke).rounded_rectangle(
            [pad_x, y_top, W - pad_x, y_bot], radius=r_px, outline=255, width=rw,
        )
        if not glass_sheen and not is_focus:
            rim_stroke = rim_stroke.filter(ImageFilter.GaussianBlur(radius=0.45 * S))
        yy_g, xx_g = np.mgrid[0:H, 0:W]
        nx = (xx_g - W * 0.5) / max(1.0, bw * 0.5)
        ny = (yy_g - (y_top + bh * 0.5)) / max(1.0, bh * 0.5)
        tl = np.clip((-0.55 * nx - 0.83 * ny), 0.0, 1.3) / 1.1
        br_k = np.clip((0.55 * nx + 0.83 * ny), 0.0, 1.3) / 1.1
        if glass_sheen:
            shine = np.clip((tl ** 1.15) * (0.35 if is_focus else 0.88) + (br_k ** 1.7) * (0.20 if is_focus else 0.42), 0.0, 1.0)
            base_a = 228.0 if is_focus else 172.0
        else:
            # 雾面漫反射：光线更柔和均匀（不刺眼反光，但保留与液态玻璃同源的光向）
            shine = np.clip((tl ** 1.3) * (0.22 if is_focus else 0.58) + (br_k ** 1.8) * (0.12 if is_focus else 0.26), 0.0, 1.0)
            base_a = 205.0 if is_focus else 148.0
        rim_rgb = np.zeros((H, W, 4), dtype=np.uint8)
        for c in range(3):
            rim_rgb[:, :, c] = np.clip(o_rgb[c] + (255.0 - o_rgb[c]) * shine, 0, 255).astype(np.uint8)
        rim_a = np.clip(base_a + (245.0 - base_a) * shine, 0.0, 255.0)
        rim_rgb[:, :, 3] = (rim_a * (np.array(rim_stroke, dtype=np.float32) / 255.0)).astype(np.uint8)
        canvas = Image.alpha_composite(canvas, Image.fromarray(rim_rgb, "RGBA"))

        comp = canvas.convert("RGB").resize((w, h), Image.LANCZOS)
        photo = ImageTk.PhotoImage(comp)
        if len(self._card_img_cache) > 96:
            self._card_img_cache.clear()
        self._card_img_cache[key] = photo
        return photo

    def _card(self, parent, bg, pad=5, radius=13, fill_color=None, glass=None, **pack_kw):
        """圆角悬浮卡片：内部无矩形色差断层。"""
        fc = fill_color or CARD
        glass_sheen = (fc == GLASS) if glass is None else bool(glass)
        cv = tk.Canvas(parent, bg=bg, bd=0, highlightthickness=0)
        cv.pack(**pack_kw)
        inner = tk.Frame(cv, bg=fc)
        win = cv.create_window(0, 0, window=inner, anchor="nw")
        st = {"outline": BORDER, "req": None, "size": None, "photo": None}
        inset_x = max(4, pad)
        inset_top = max(4, pad)
        inset_bot = max(6, pad + 2)

        def draw(_event=None, force=False):
            w, h = cv.winfo_width(), cv.winfo_height()
            if w < 8 or h < 8:
                return
            if not force and st["size"] == (w, h):
                return
            st["size"] = (w, h)
            cv.delete("card")
            photo = self._render_card_photo(w, h, bg, fc, st["outline"], radius, glass_sheen=glass_sheen)
            if photo is not None:
                st["photo"] = photo
                cv.create_image(0, 0, image=photo, anchor="nw", tags="card")
            else:
                x2, y2 = w - 1, h - 3
                self._draw_round_rect(cv, 0, 2, x2, y2 + 2, radius, fill=CARD_SHADOW, outline="", tags="card")
                self._draw_round_rect(cv, 0, 0, x2, y2, radius, fill=fc, outline=st["outline"], tags="card")
            cv.coords(win, inset_x, inset_top)
            cv.itemconfigure(win, width=max(1, w - 2 * inset_x), height=max(1, h - inset_top - inset_bot))

        def fit(_event=None):
            # 画布不会自动跟随内部控件，这里按内部需求尺寸同步画布的请求尺寸
            size = (inner.winfo_reqwidth() + 2 * inset_x, inner.winfo_reqheight() + inset_top + inset_bot)
            if size != st["req"]:
                st["req"] = size
                cv.configure(width=size[0], height=size[1])

        cv.bind("<Configure>", draw)
        inner.bind("<Configure>", fit)
        fit()
        return inner, lambda color: (st.__setitem__("outline", color), draw(force=True))

    @staticmethod
    def _vfade(cv, c0: str, c1: str, wave: bool = False, glass_lip: str = "") -> None:
        """逐像素 smootherstep 连续渐变（可选融入连续水波微澜与液态玻璃弯月折射亮棱）。"""
        def mix(a, b, t):
            return "#%02x%02x%02x" % tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))

        state = {"size": None, "img": None}

        def draw(_event=None):
            w = cv.winfo_width()
            h = cv.winfo_height()
            if w < 2 or h < 2 or state["size"] == (w, h):
                return
            state["size"] = (w, h)
            cv.delete("fade")
            a = tuple(int(c0[i : i + 2], 16) for i in (1, 3, 5))
            b = tuple(int(c1[i : i + 2], 16) for i in (1, 3, 5))
            try:
                from PIL import Image, ImageTk

                buf = bytearray(w * h * 3)
                den = max(1, h - 1)
                idx = 0
                if wave and h >= 12:
                    ang_x = [math.sin(x * 2.0 * math.pi / max(1, w) + 0.4) * 0.065 for x in range(w)]
                else:
                    ang_x = None
                for y in range(h):
                    yn = y / den
                    env = math.sin(math.pi * yn) if ang_x is not None else 0.0
                    # 液态玻璃折射亮棱：顶栏下缘或底栏上缘呈现柔和珠光玻璃弧棱
                    lip_k = 0.0
                    if glass_lip == "top":
                        lip_k = math.exp(-((yn - 0.16) / 0.14) ** 2) * 0.46
                    elif glass_lip == "bottom":
                        lip_k = math.exp(-((yn - 0.62) / 0.16) ** 2) * 0.55
                    for x in range(w):
                        u = yn + (env * ang_x[x] if ang_x is not None else 0.0)
                        if u <= 0.0:
                            t = 0.0
                        elif u >= 1.0:
                            t = 1.0
                        else:
                            t = u * u * u * (u * (6.0 * u - 15.0) + 10.0)
                        r_v = a[0] + (b[0] - a[0]) * t
                        g_v = a[1] + (b[1] - a[1]) * t
                        b_v = a[2] + (b[2] - a[2]) * t
                        if lip_k > 0.002:
                            # 沿水平方向轻微中心聚光，模拟曲率玻璃反光
                            xk = 0.65 + 0.35 * math.sin(math.pi * (x / max(1, w - 1)))
                            lk = lip_k * xk
                            r_v += (255.0 - r_v) * lk
                            g_v += (255.0 - g_v) * lk
                            b_v += (255.0 - b_v) * lk
                        buf[idx] = min(255, max(0, int(r_v + 0.5)))
                        buf[idx + 1] = min(255, max(0, int(g_v + 0.5)))
                        buf[idx + 2] = min(255, max(0, int(b_v + 0.5)))
                        idx += 3
                im = Image.frombytes("RGB", (w, h), bytes(buf))
                photo = ImageTk.PhotoImage(im)
                state["img"] = photo
                cv.create_image(0, 0, image=photo, anchor="nw", tags="fade")
            except Exception:
                for y in range(h):
                    u = y / max(1, h - 1)
                    t = u * u * u * (u * (6.0 * u - 15.0) + 10.0)
                    cv.create_line(0, y, w, y, fill=mix(a, b, t), tags="fade")

        cv.bind("<Configure>", draw)

    def _render_glass_bar_pil(self, w: int, h: int, parent_bg: str, fill: str, edge: str):
        """与按钮完全同款配方的全画布液态玻璃胶囊条（无内部 Frame 矩形接缝！）：
        柔和弥散浮影 + 顶部乳白玻璃光泽 + 水滴弯月柔光 + 单圈 135° 菲涅尔流光边。"""
        import numpy as np
        from PIL import Image, ImageDraw, ImageFilter

        S = 2
        W, H = w * S, h * S
        p_rgb = self._hex_rgb(parent_bg)
        f_rgb = self._hex_rgb(fill)
        e_rgb = self._hex_rgb(edge)
        sh_rgb = self._hex_rgb("#c8cbc0")

        canvas = Image.new("RGBA", (W, H), p_rgb + (255,))
        pad_x = 2 * S
        y_top = 1 * S
        y_bot = H - 3 * S
        if y_bot <= y_top + 10:
            y_bot = H - S
        bh = y_bot - y_top
        bw = W - 2 * pad_x
        r_px = max(8, min(bh // 2, int(16 * self.ui * S)))

        sh_layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        ImageDraw.Draw(sh_layer).rounded_rectangle(
            [pad_x + S, y_top + 2 * S, W - pad_x - S, min(H - 1, y_bot + 2 * S)],
            radius=r_px, fill=sh_rgb + (92,),
        )
        sh_layer = sh_layer.filter(ImageFilter.GaussianBlur(radius=1.8 * S))
        canvas = Image.alpha_composite(canvas, sh_layer)

        mask = Image.new("L", (W, H), 0)
        ImageDraw.Draw(mask).rounded_rectangle([pad_x, y_top, W - pad_x, y_bot], radius=r_px, fill=255)

        body = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        bd = ImageDraw.Draw(body)
        for yy in range(y_top, y_bot + 1):
            t = (yy - y_top) / max(1.0, float(bh))
            if t < 0.48:
                k = (1.0 - t / 0.48) ** 1.35 * 0.78
                col = tuple(min(255, int(f_rgb[c] + (255 - f_rgb[c]) * k)) for c in range(3))
            elif t > 0.76:
                k = ((t - 0.76) / 0.24) ** 1.4 * 0.34
                col = tuple(min(255, int(f_rgb[c] + (255 - f_rgb[c]) * k)) for c in range(3))
            else:
                col = f_rgb
            bd.line([(pad_x, yy), (W - pad_x, yy)], fill=col + (255,))

        dome = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        dome_h = max(6, int(bh * 0.44))
        ImageDraw.Draw(dome).rounded_rectangle(
            [pad_x + 3 * S, y_top + S, W - pad_x - 3 * S, y_top + dome_h],
            radius=max(4, dome_h // 2), fill=(255, 255, 255, 92),
        )
        dome = dome.filter(ImageFilter.GaussianBlur(radius=2.2 * S))
        body = Image.alpha_composite(body, dome)

        br, bg_c, bb, _ = body.split()
        body = Image.merge("RGBA", (br, bg_c, bb, mask))
        canvas = Image.alpha_composite(canvas, body)

        rim_stroke = Image.new("L", (W, H), 0)
        rw = max(2, int(round(1.25 * S)))
        ImageDraw.Draw(rim_stroke).rounded_rectangle(
            [pad_x, y_top, W - pad_x, y_bot], radius=r_px, outline=255, width=rw,
        )
        yy_g, xx_g = np.mgrid[0:H, 0:W]
        nx = (xx_g - W * 0.5) / max(1.0, bw * 0.5)
        ny = (yy_g - (y_top + bh * 0.5)) / max(1.0, bh * 0.5)
        tl = np.clip((-0.55 * nx - 0.83 * ny), 0.0, 1.3) / 1.1
        br_k = np.clip((0.55 * nx + 0.83 * ny), 0.0, 1.3) / 1.1
        shine = np.clip((tl ** 1.15) * 0.94 + (br_k ** 1.65) * 0.50, 0.0, 1.0)
        rim_rgb = np.zeros((H, W, 4), dtype=np.uint8)
        for c in range(3):
            rim_rgb[:, :, c] = np.clip(e_rgb[c] + (255.0 - e_rgb[c]) * shine, 0, 255).astype(np.uint8)
        rim_a = np.clip(165.0 + (252.0 - 165.0) * shine, 0.0, 255.0)
        rim_rgb[:, :, 3] = (rim_a * (np.array(rim_stroke, dtype=np.float32) / 255.0)).astype(np.uint8)
        canvas = Image.alpha_composite(canvas, Image.fromarray(rim_rgb, "RGBA"))

        return canvas.convert("RGB").resize((w, h), Image.LANCZOS)

    @staticmethod
    def _attach_glass_crop(cv):
        """让子按钮直接截取父玻璃画布对应坐标的底图进行 Alpha 叠合，彻底消除按钮四角矩形底色块。"""
        cv._glass_pil = None
        cv._child_coords = {}

        def _crop(child, cw, ch):
            im = getattr(cv, "_glass_pil", None)
            pos = cv._child_coords.get(child)
            if im is None or pos is None:
                return None
            x0, y0 = int(round(pos[0])), int(round(pos[1]))
            if x0 < 0 or y0 < 0 or x0 + cw > im.width or y0 + ch > im.height:
                return None
            return im.crop((x0, y0, x0 + cw, y0 + ch))

        cv._crop_for_child = _crop

    def _build_ui(self) -> None:
        import tkinter.font as tkfont

        class _CanvasLabelProxy:
            def __init__(self, cv, item_id, full_text="", fg_col=TEXT_SOFT, on_change=None):
                self._cv = cv
                self._id = item_id
                self._text = full_text
                self._fg = fg_col
                self._on_change = on_change

            def config(self, **kw):
                if "text" in kw:
                    self._text = str(kw["text"])
                if "fg" in kw:
                    self._fg = kw["fg"]
                    self._cv.itemconfigure(self._id, fill=self._fg)
                if self._on_change:
                    self._on_change()
                else:
                    self._cv.itemconfigure(self._id, text=self._text)

            configure = config

            def cget(self, key):
                if key == "text":
                    return self._text
                if key == "fg":
                    return self._fg
                return self._cv.itemcget(self._id, key)

        # ---- 1. 顶栏：一体式无接缝液态玻璃顶舱（珠光漫反射光泽 + 对角流光 + 弯月折射亮棱平滑融进底色）
        fade_h = max(16, int(16 * self.ui))
        total_head_h = self.head_h + fade_h
        header = tk.Canvas(
            self.root, width=int(392 * self.ui), height=total_head_h,
            bg=HEADER_R, bd=0, highlightthickness=0,
        )
        header.pack(fill="x")
        self._attach_glass_crop(header)

        self.btn_set = self._mkbtn(header, "设置", self.open_settings, in_header=True)
        self.btn_listen = self._mkbtn(header, "开始检测", self.toggle_listen, primary=True)
        self.var_top = tk.BooleanVar(value=bool(self.cfg.get("topmost", True)))
        chk = self._mkpill_toggle(header, "置顶", self.var_top, self._on_topmost)

        win_set = header.create_window(0, 0, window=self.btn_set, anchor="nw")
        win_listen = header.create_window(0, 0, window=self.btn_listen, anchor="nw")
        win_chk = header.create_window(0, 0, window=chk, anchor="nw")

        tx = int(10 * self.ui)
        mx = tx + (self.mascot.width() // 2 if self.mascot is not None else 0)
        my = self.head_h // 2
        if self.mascot is not None:
            tx += self.mascot.width() + int(9 * self.ui)

        head_st = {"size": None, "photo": None, "reflow_anim": None}

        def place_header_btns(cur_wl=None, redraw_set=False):
            w = header.winfo_width()
            if w < 40:
                return
            ws, hs = int(self.btn_set.cget("width")), int(self.btn_set.cget("height"))
            hl = int(self.btn_listen.cget("height"))
            wl = int(round(cur_wl)) if cur_wl is not None else int(self.btn_listen.cget("width"))
            if cur_wl is not None:
                tk.Canvas.configure(self.btn_listen, width=wl)
            wc, hc = int(chk.cget("width")), int(chk.cget("height"))
            xs = w - int(12 * self.ui) - ws
            ys = (self.head_h - hs) // 2
            xl = xs - int(6 * self.ui) - wl
            yl = (self.head_h - hl) // 2
            xc = xl - int(6 * self.ui) - wc
            yc = (self.head_h - hc) // 2
            header.coords(win_set, xs, ys)
            header.coords(win_listen, xl, yl)
            header.coords(win_chk, xc, yc)
            header._child_coords[self.btn_set] = (xs, ys)
            header._child_coords[self.btn_listen] = (xl, yl)
            header._child_coords[chk] = (xc, yc)
            if redraw_set:
                self.btn_set._force_redraw()
            self.btn_listen._force_redraw()
            chk._force_redraw()

        def layout_header(_e=None):
            w = header.winfo_width()
            h = total_head_h
            if w < 40:
                return
            if head_st["size"] != (w, h):
                head_st["size"] = (w, h)
                try:
                    import numpy as np
                    from PIL import Image, ImageDraw, ImageTk

                    hr = self._hex_rgb(HEADER_R)
                    bg_c = self._hex_rgb(BG)
                    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
                    xn = xx / max(1.0, float(w - 1))

                    # 上半部为顶栏液态玻璃区，底部 fade_h 通过柔波 + 玻璃折射亮棱平滑融进宣纸底色
                    arr = np.zeros((h, w, 3), dtype=np.float32)
                    top_m = yy < self.head_h
                    yt = np.clip(yy / max(1.0, float(self.head_h - 1)), 0.0, 1.0)
                    # 顶部高光漫反射 + 135° 斜向柔光带 + 底缘微回光
                    sheen = ((1.0 - yt) ** 2.0) * 0.34 + np.exp(-((xn * 0.7 + yt * 0.5 - 0.28) / 0.32) ** 2) * 0.16
                    for c in range(3):
                        arr[:, :, c] = hr[c] + (255.0 - hr[c]) * sheen

                    # 罗小黑头像后方柔和晶透光晕直接烘焙在顶栏玻璃层上
                    if self.mascot is not None:
                        r_out = self.mascot.width() * 0.62
                        dist = np.sqrt((xx - mx) ** 2 + (yy - my) ** 2)
                        halo = np.clip(1.0 - dist / max(1.0, r_out), 0.0, 1.0) ** 1.5 * 0.78
                        for c, hc in enumerate((253.0, 252.0, 247.0)):
                            arr[:, :, c] = arr[:, :, c] + (hc - arr[:, :, c]) * halo

                    # 底部弯月玻璃棱过渡带
                    yf = np.clip((yy - self.head_h) / max(1.0, float(fade_h - 1)), 0.0, 1.0)
                    wave_u = np.clip(yf + np.sin(yf * math.pi) * np.sin(xn * 2.0 * math.pi + 0.4) * 0.055, 0.0, 1.0)
                    t_s = wave_u * wave_u * wave_u * (wave_u * (6.0 * wave_u - 15.0) + 10.0)
                    lip = np.exp(-((yf - 0.14) / 0.16) ** 2) * (0.48 * (0.65 + 0.35 * np.sin(math.pi * xn)))
                    for c in range(3):
                        f_col = hr[c] + (bg_c[c] - hr[c]) * t_s
                        f_col = f_col + (255.0 - f_col) * lip
                        arr[:, :, c] = np.where(top_m, arr[:, :, c], f_col)

                    pil_im = Image.fromarray(np.clip(arr + 0.5, 0, 255).astype(np.uint8), "RGB")
                    header._glass_pil = pil_im
                    head_st["photo"] = ImageTk.PhotoImage(pil_im)
                    header.delete("hbg")
                    header.create_image(0, 0, image=head_st["photo"], anchor="nw", tags="hbg")
                    header.tag_lower("hbg")
                except Exception:
                    pass

            header.delete("hbrand")
            if self.mascot is not None:
                header.create_image(mx, my, image=self.mascot, anchor="center", tags="hbrand")
            tid = header.create_text(
                tx, my, text="划词问答", fill=HEADER_FG, font=(FONT, 11, "bold"), anchor="w", tags="hbrand",
            )
            bb_t = header.bbox(tid)
            if bb_t:
                sx_t = bb_t[2] + int(4 * self.ui)
                sy_t = my - int(1 * self.ui)
                header.create_text(sx_t, sy_t, text="✦", fill=GOLD_STAR, font=(FONT, 9), anchor="w", tags="hbrand")
                header.create_text(sx_t + int(9 * self.ui), sy_t - int(5 * self.ui), text="✧", fill=SKY, font=(FONT, 7), anchor="w", tags="hbrand")

            place_header_btns(redraw_set=True)

        orig_listen_cfg = self.btn_listen.config

        def _listen_btn_cfg(**kw):
            had_text = "text" in kw
            old_w = float(self.btn_listen.winfo_width() or self.btn_listen.cget("width"))
            aid = head_st.get("reflow_anim")
            if aid is not None:
                try:
                    header.after_cancel(aid)
                except Exception:
                    pass
                head_st["reflow_anim"] = None
            orig_listen_cfg(**kw)
            target_w = float(self.btn_listen.cget("width"))
            if had_text and abs(target_w - old_w) > 1.5 and header.winfo_width() >= 40:
                t0 = time.monotonic()
                dur = 0.22

                def _slide_step():
                    head_st["reflow_anim"] = None
                    try:
                        if not header.winfo_exists():
                            return
                    except Exception:
                        return
                    dt = time.monotonic() - t0
                    if dt >= dur:
                        place_header_btns(cur_wl=target_w)
                        return
                    p = dt / dur
                    # 柔和阻尼微弹平滑曲线，带动「✓ 置顶」与「开始检测/暂停」同步滑动紧密排列
                    e = 1.0 - (1.0 - p) ** 3
                    cur_w = old_w + (target_w - old_w) * e
                    place_header_btns(cur_wl=cur_w)
                    head_st["reflow_anim"] = header.after(16, _slide_step)

                _slide_step()
            else:
                place_header_btns()

        self.btn_listen.config = _listen_btn_cfg
        self.btn_listen.configure = _listen_btn_cfg
        header.bind("<Configure>", layout_header)

        # 正文小按钮（移除 / 换文档 / 历史 / 复制 / 清空）采用与「历史」统一的固定宽高
        self._small_btn_w = int(45 * self.ui)

        # ---- 2. 文档栏：与按钮 100% 同款配方的全圆角无接缝液态玻璃胶囊条（无内部矩形色块！）
        doc_fnt = tkfont.Font(family=FONT, size=9)
        self.btn_doc_clear = self._mkbtn(
            self.root, "移除", self.remove_doc, font_size=8, fixed_width=self._small_btn_w
        )
        doc_bar_h = int(self.btn_doc_clear.cget("height")) + int(12 * self.ui)
        doc_cv = tk.Canvas(self.root, height=doc_bar_h, bg=BG, bd=0, highlightthickness=0)
        doc_cv.pack(fill="x", padx=12, pady=(0, 6))
        self._attach_glass_crop(doc_cv)

        # 重新挂载到 doc_cv 以享受无缝底图切片
        self.btn_doc_clear.destroy()
        self.btn_doc_clear = self._mkbtn(
            doc_cv, "移除", self.remove_doc, font_size=8, fixed_width=self._small_btn_w
        )
        self.btn_doc = self._mkbtn(
            doc_cv, "加载文档", self.choose_doc, font_size=8, fixed_width=self._small_btn_w
        )
        win_doc = doc_cv.create_window(0, 0, window=self.btn_doc, anchor="nw")
        win_doc_clear = doc_cv.create_window(-500, -500, window=self.btn_doc_clear, anchor="nw", state="hidden")

        doc_icon_id = doc_cv.create_text(int(16 * self.ui), doc_bar_h // 2 - 1, text="◈", fill=SKY, font=(FONT, 9), anchor="w")
        doc_txt_id = doc_cv.create_text(
            int(32 * self.ui), doc_bar_h // 2 - 1,
            text="未加载文档 · 回答基于通用知识", fill=TEXT_SOFT, font=doc_fnt, anchor="w",
        )
        doc_st = {"size": None, "photo": None, "clear_shown": False}

        def refresh_doc_text():
            w = doc_cv.winfo_width()
            if w < 40:
                doc_cv.itemconfigure(doc_txt_id, text=self.lbl_doc._text)
                return
            wb = int(self.btn_doc.cget("width"))
            wc = int(self.btn_doc_clear.cget("width")) if doc_st["clear_shown"] else 0
            right_used = int(12 * self.ui) + wb + (int(5 * self.ui) + wc if doc_st["clear_shown"] else 0) + int(10 * self.ui)
            avail = max(40, w - int(34 * self.ui) - right_used)
            raw = self.lbl_doc._text
            if doc_fnt.measure(raw) <= avail:
                doc_cv.itemconfigure(doc_txt_id, text=raw)
            else:
                s = raw
                while len(s) > 1 and doc_fnt.measure(s + "…") > avail:
                    s = s[:-1]
                doc_cv.itemconfigure(doc_txt_id, text=s + "…")

        self.lbl_doc = _CanvasLabelProxy(doc_cv, doc_txt_id, "未加载文档 · 回答基于通用知识", TEXT_SOFT, on_change=refresh_doc_text)

        def layout_doc(_e=None, force_btns=False):
            w = doc_cv.winfo_width()
            h = doc_bar_h
            if w < 40:
                return
            if doc_st["size"] != (w, h):
                doc_st["size"] = (w, h)
                try:
                    from PIL import ImageTk
                    # 文档栏底座使用清爽雾面磨砂底（不加液态高光反光），仅右侧按钮呈现液态玻璃效果
                    photo = self._render_card_photo(w, h, BG, GLASS, BORDER, 13, glass_sheen=False)
                    # 生成对应的纯色底图供右侧「移除 / 换文档」液态玻璃按钮做无缝边缘叠合
                    from PIL import Image
                    doc_cv._glass_pil = Image.new("RGB", (w, h), self._hex_rgb(GLASS))
                    doc_st["photo"] = photo
                    doc_cv.delete("dbg")
                    if photo is not None:
                        doc_cv.create_image(0, 0, image=photo, anchor="nw", tags="dbg")
                        doc_cv.tag_lower("dbg")
                    force_btns = True
                except Exception:
                    pass
            cy = (h - 2) // 2
            doc_cv.coords(doc_icon_id, int(15 * self.ui), cy)
            doc_cv.coords(doc_txt_id, int(31 * self.ui), cy)
            wb, hb = int(self.btn_doc.cget("width")), int(self.btn_doc.cget("height"))
            xb = w - int(9 * self.ui) - wb
            yb = (h - 2 - hb) // 2
            doc_cv.coords(win_doc, xb, yb)
            doc_cv._child_coords[self.btn_doc] = (xb, yb)
            if doc_st["clear_shown"]:
                wc, hc = int(self.btn_doc_clear.cget("width")), int(self.btn_doc_clear.cget("height"))
                xc = xb - int(5 * self.ui) - wc
                yc = (h - 2 - hc) // 2
                doc_cv.itemconfigure(win_doc_clear, state="normal")
                doc_cv.coords(win_doc_clear, xc, yc)
                doc_cv._child_coords[self.btn_doc_clear] = (xc, yc)
                self.btn_doc_clear._force_redraw()
            else:
                doc_cv.itemconfigure(win_doc_clear, state="hidden")
                doc_cv._child_coords.pop(self.btn_doc_clear, None)
            if force_btns:
                self.btn_doc._force_redraw()
            refresh_doc_text()

        # 兼容原代码的 pack / pack_forget / winfo_manager 调用以显示或隐藏「移除」按钮
        self.btn_doc_clear.winfo_manager = lambda: ("canvas" if doc_st["clear_shown"] else "")
        self.btn_doc_clear.pack = lambda **_kw: (doc_st.__setitem__("clear_shown", True), layout_doc(force_btns=True))
        self.btn_doc_clear.pack_forget = lambda: (doc_st.__setitem__("clear_shown", False), layout_doc(force_btns=True))
        orig_doc_cfg = self.btn_doc.config
        def _doc_btn_cfg(**kw):
            orig_doc_cfg(**kw)
            layout_doc(force_btns=True)
        self.btn_doc.config = _doc_btn_cfg
        self.btn_doc.configure = _doc_btn_cfg
        doc_cv.bind("<Configure>", layout_doc)

        body = tk.Frame(self.root, bg=BG)
        self.body = body
        body.pack(fill="both", expand=True, padx=12, pady=(2, 0))

        # ---- 提问内容：白色圆角卡片，聚焦时边框变翡翠绿
        ask_head = tk.Frame(body, bg=BG)
        ask_head.pack(fill="x")
        self._section_label(ask_head, "提问内容")
        tk.Label(
            ask_head, text="划词或输入 · Enter 发送", fg=SUB, bg=BG, font=(FONT, 8)
        ).pack(side="right", padx=4)
        ask_wrap = tk.Frame(body, bg=BG)
        ask_wrap.pack(fill="x", pady=(4, 9))
        self.ask_wrap = ask_wrap
        sel_inner, sel_outline = self._card(ask_wrap, BG, fill="x")
        self.txt_sel = tk.Text(
            sel_inner,
            height=4,
            width=1,
            bg=CARD,
            fg=TEXT_SOFT,
            insertbackground=FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=(FONT, 9),
            wrap="word",
            padx=8,
            pady=6,
            spacing1=1,
            spacing3=1,
            selectbackground=SEL,
            selectforeground=FG,
            inactiveselectbackground=SEL,
        )
        ask_sb = ttk.Scrollbar(
            sel_inner,
            orient="vertical",
            command=self.txt_sel.yview,
            style="Xiaohei.Vertical.TScrollbar",
        )
        self.txt_sel.configure(yscrollcommand=ask_sb.set)
        ask_sb.pack(side="right", fill="y", padx=(2, 5), pady=3)
        self.txt_sel.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=3)
        self.txt_sel.bind("<MouseWheel>", self._ask_wheel)
        # 提问框下边缘可拖动加高（临时查看更多内容，窗口缩放时恢复标准高度）
        self.ask_canvas = sel_inner.master
        self.ask_inner = sel_inner
        for w in (self.ask_canvas, sel_inner, self.txt_sel):
            w.bind("<ButtonPress-1>", self._ask_grip_press)
            w.bind("<Motion>", self._ask_grip_cursor)
            w.bind("<Leave>", self._ask_grip_leave)
        # 拖动过程中鼠标会移到其它部件上，交由窗口级绑定持续处理
        self.root.bind("<B1-Motion>", self._ask_grip_move, add="+")
        self.root.bind("<ButtonRelease-1>", self._ask_grip_release, add="+")
        self.txt_sel.bind("<Return>", self._ask_from_input)
        self.txt_sel.bind("<FocusIn>", lambda e: sel_outline(ACCENT))
        self.txt_sel.bind("<FocusOut>", lambda e: sel_outline(BORDER))

        # ---- AI 解答：珍珠白圆角卡片，滚动条收在卡片内
        top_row = tk.Frame(body, bg=BG)
        top_row.pack(fill="x")
        self._section_label(top_row, "AI 解答", bar_color=GOLD)
        btn_hist = self._mkbtn(
            top_row, "历史", self.open_history, font_size=8, fixed_width=self._small_btn_w
        )
        btn_hist.pack(side="right", padx=(0, 0))
        self.lbl_meta = tk.Label(
            top_row, text="", fg=SUB, bg=BG, font=(FONT, 8)
        )
        self.lbl_meta.pack(side="right", padx=(4, 8))
        ans_inner, _ = self._card(body, BG, fill="both", expand=True, pady=(5, 0))
        self.txt_ans = tk.Text(
            ans_inner,
            height=10,
            width=1,
            bg=CARD,
            fg=FG,
            insertbackground=FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=(FONT, 10),
            wrap="word",
            padx=10,
            pady=8,
            spacing1=2,
            spacing3=3,
            selectbackground=SEL,
            selectforeground=FG,
            inactiveselectbackground=SEL,
        )
        sb = ttk.Scrollbar(
            ans_inner, orient="vertical", command=self.txt_ans.yview, style="Xiaohei.Vertical.TScrollbar"
        )
        self.txt_ans.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y", padx=(2, 5), pady=6)
        self.txt_ans.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=4)
        self._setup_tags()

        # ---- 3. 底栏：一体式无接缝液态玻璃底舱（顶部珠光玻璃折射亮棱 + 通透漫反射光泽，无套娃方框）
        foot_fnt = tkfont.Font(family=FONT, size=8)
        btn_clear_tmp = self._mkbtn(self.root, "清空", self.clear_answer, font_size=8, fixed_width=self._small_btn_w)
        foot_btn_h = int(btn_clear_tmp.cget("height"))
        btn_clear_tmp.destroy()
        foot_top_fade = max(9, int(9 * self.ui))
        foot_h = foot_top_fade + foot_btn_h + int(12 * self.ui)

        footer = tk.Canvas(self.root, height=foot_h, bg=FOOT_BG, bd=0, highlightthickness=0)
        self.footer = footer
        footer.pack(side="bottom", fill="x", before=body)
        self._attach_glass_crop(footer)

        btn_clear = self._mkbtn(
            footer, "清空", self.clear_answer, font_size=8, fixed_width=self._small_btn_w
        )
        btn_copy = self._mkbtn(
            footer, "复制", self.copy_answer, font_size=8, fixed_width=self._small_btn_w
        )
        win_fclear = footer.create_window(0, 0, window=btn_clear, anchor="nw")
        win_fcopy = footer.create_window(0, 0, window=btn_copy, anchor="nw")

        f_cy = foot_top_fade + (foot_h - foot_top_fade) // 2 - 1
        dot_id = footer.create_text(int(16 * self.ui), f_cy, text="●", fill=SUB, font=foot_fnt, anchor="w")
        stat_id = footer.create_text(
            int(30 * self.ui), f_cy, text="已暂停 · 点「开始检测」生效", fill=TEXT_SOFT, font=foot_fnt, anchor="w",
        )
        self.dot = _CanvasLabelProxy(footer, dot_id, "●", SUB)
        self.status = _CanvasLabelProxy(footer, stat_id, "已暂停 · 点「开始检测」生效", TEXT_SOFT)

        foot_st = {"size": None, "photo": None}

        def layout_footer(_e=None):
            w = footer.winfo_width()
            h = foot_h
            if w < 40:
                return
            if foot_st["size"] != (w, h):
                foot_st["size"] = (w, h)
                try:
                    import numpy as np
                    from PIL import Image, ImageTk

                    bg_c = self._hex_rgb(BG)
                    fb_c = self._hex_rgb(FOOT_BG)
                    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
                    xn = xx / max(1.0, float(w - 1))
                    arr = np.zeros((h, w, 3), dtype=np.float32)

                    # 上缘柔和浮影 + 亮白液态玻璃折射棱 + 底部通透玻璃漫反射
                    top_band = yy < foot_top_fade
                    ut = np.clip(yy / max(1.0, float(foot_top_fade - 1)), 0.0, 1.0)
                    ts = ut * ut * (3.0 - 2.0 * ut)

                    ub = np.clip((yy - foot_top_fade) / max(1.0, float(h - foot_top_fade - 1)), 0.0, 1.0)
                    deck_sheen = ((1.0 - ub) ** 1.8) * 0.56 + ((np.clip((ub - 0.72) / 0.28, 0.0, 1.0)) ** 1.4) * 0.22
                    lip = np.exp(-((yy - foot_top_fade) / max(1.2, 1.5 * self.ui)) ** 2) * (0.78 * (0.6 + 0.4 * np.sin(math.pi * xn)))

                    for c in range(3):
                        top_col = bg_c[c] + (fb_c[c] * 0.96 - bg_c[c]) * ts
                        bot_col = fb_c[c] + (255.0 - fb_c[c]) * deck_sheen
                        val = np.where(top_band, top_col, bot_col)
                        val = val + (255.0 - val) * lip
                        arr[:, :, c] = val

                    pil_im = Image.fromarray(np.clip(arr + 0.5, 0, 255).astype(np.uint8), "RGB")
                    footer._glass_pil = pil_im
                    foot_st["photo"] = ImageTk.PhotoImage(pil_im)
                    footer.delete("fbg")
                    footer.create_image(0, 0, image=foot_st["photo"], anchor="nw", tags="fbg")
                    footer.tag_lower("fbg")
                except Exception:
                    pass

            wcl, hcl = int(btn_clear.cget("width")), int(btn_clear.cget("height"))
            wcp, hcp = int(btn_copy.cget("width")), int(btn_copy.cget("height"))
            xcl = w - int(12 * self.ui) - wcl
            ycl = foot_top_fade + (h - foot_top_fade - hcl) // 2
            xcp = xcl - int(6 * self.ui) - wcp
            ycp = foot_top_fade + (h - foot_top_fade - hcp) // 2
            footer.coords(win_fclear, xcl, ycl)
            footer.coords(win_fcopy, xcp, ycp)
            footer._child_coords[btn_clear] = (xcl, ycl)
            footer._child_coords[btn_copy] = (xcp, ycp)
            btn_clear._force_redraw()
            btn_copy._force_redraw()

        footer.bind("<Configure>", layout_footer)

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        try:
            style.layout(
                "Xiaohei.Vertical.TScrollbar",
                [
                    (
                        "Vertical.Scrollbar.trough",
                        {
                            "sticky": "ns",
                            "children": [
                                ("Vertical.Scrollbar.thumb", {"expand": "1", "sticky": "nswe"}),
                            ],
                        },
                    )
                ],
            )
        except Exception:
            pass
        style.configure(
            "Xiaohei.Vertical.TScrollbar",
            background="#cbd5c7",
            troughcolor=CARD,
            bordercolor=CARD,
            arrowcolor="#546b5a",
            darkcolor="#cbd5c7",
            lightcolor="#cbd5c7",
            gripcount=0,
            width=max(5, int(6 * self.ui)),
        )
        style.map("Xiaohei.Vertical.TScrollbar", background=[("active", "#adc0a9")])
        style.configure(
            "Xiaohei.TCombobox",
            fieldbackground=CARD,
            background=BTN_BG,
            foreground=FG,
            bordercolor=BORDER,
            lightcolor=CARD,
            darkcolor=CARD,
            arrowcolor=SUB,
            padding=4,
        )
        style.map(
            "Xiaohei.TCombobox",
            fieldbackground=[("readonly", CARD)],
            selectbackground=[("readonly", CARD)],
            selectforeground=[("readonly", FG)],
        )

        # 记录提问卡片的默认高度：拖动窗口上边缘时由它吸收高度变化
        self.root.update_idletasks()
        self.ask_h = max(60, ask_wrap.winfo_reqheight())
        self.ask_default_h = self.ask_h  # 初版提问框高度：向上拉伸到此为止
        sel_inner.master.pack_configure(fill="both", expand=True)
        ask_wrap.pack_propagate(False)
        ask_wrap.configure(height=self.ask_h)
        self.ask_min_h = max(56, int(self.txt_sel.winfo_reqheight() * 0.6))
        self._last_h = None
        self.root.bind("<Configure>", self._on_root_configure)

    def _on_root_configure(self, event) -> None:
        """按拖动方向分配高度：下边缘改 AI 解答区，上边缘改提问内容区。"""
        if event.widget is not self.root:
            return
        try:
            if self.root.state() == "iconic":
                return
        except Exception:
            pass
        h = event.height
        lh = self._last_h
        self._last_h = h
        try:
            if not self.footer_hidden and h <= FOOTER_HIDE_H:
                self.footer_hidden = True
                self.footer.pack_forget()
            elif self.footer_hidden and h >= FOOTER_SHOW_H:
                self.footer_hidden = False
                self.footer.pack(
                    side="bottom", fill="x", before=self.body
                )
        except Exception:
            log("底部操作栏折叠失败\n" + traceback.format_exc())

        # 识别拖的是哪条边：上边缘优先伸缩提问框，下边缘只动解答区。
        try:
            if lh is not None and h != lh and self.ask_h > self.ask_default_h:
                if h < lh:
                    # 缩小窗口时先把临时加高的部分逐步收回来，再按标准逻辑继续缩
                    extra = self.ask_h - self.ask_default_h
                    take = min(extra, lh - h)
                    self._set_ask_h(self.ask_h - take, h, allow_expand=True)
                    if take >= lh - h:
                        return
                    lh -= take  # 剩余压缩量按标准逻辑处理
                else:
                    return  # 放大窗口时保留手动加高的提问框
            if lh is None or h == lh or not self.std_h:
                return
            if self._resize_is_top():
                # 窗口在标准高度以上时提问框保持初版大小；
                # 低于标准高度时，只有超出部分才压缩/恢复提问框。
                change = max(0, self.std_h - lh) - max(0, self.std_h - h)
                self._set_ask_h(self.ask_h + change, h)
            elif h < lh:
                self._clamp_ask_h(h)
        except Exception:
            log("提问区缩放失败\n" + traceback.format_exc())

    def _resize_is_top(self) -> bool:
        """根据鼠标是否停在窗口上边缘判断当前是拖上边还是下边。"""
        try:
            r = wintypes.RECT()
            p = wintypes.POINT()
            hwnd = self._hwnd(self.root)
            if hwnd and ctypes.windll.user32.GetWindowRect(hwnd, ctypes.byref(r)):
                ctypes.windll.user32.GetCursorPos(ctypes.byref(p))
                top_d = abs(p.y - r.top)
                bottom_d = abs(p.y - r.bottom)
                if min(top_d, bottom_d) <= 24:
                    return top_d < bottom_d
        except Exception:
            pass
        return False

    def _set_ask_h(self, value: int, total_h: int = 0, allow_expand: bool = False) -> None:
        """设置提问内容框高度（像素）：默认最大回到初版高度，手动拖动可临时加高。"""
        value = int(value)
        if allow_expand and total_h:
            limit = max(self.ask_default_h, int(total_h) - 340)
        else:
            limit = self.ask_default_h
            if total_h and int(total_h) < self.std_h:
                # 窗口比标准尺寸小时，给解答区留出最低可读空间
                limit = min(limit, max(self.ask_min_h, int(total_h) - 320))
        value = max(self.ask_min_h, min(value, limit))
        if value == self.ask_h:
            return
        self.ask_h = value
        try:
            self.ask_wrap.configure(height=value)
        except Exception:
            pass

    def _clamp_ask_h(self, total_h: int) -> None:
        """下边缘缩小时，提问区若过高则让出空间给解答区。"""
        limit = min(self.ask_default_h, max(self.ask_min_h, int(total_h) - 320))
        if self.ask_h > limit:
            self._set_ask_h(limit)

    def _setup_tags(self) -> None:
        self.txt_ans.tag_configure("h", font=(FONT, 11, "bold"), foreground=GOLD, spacing1=6, spacing3=4)
        self.txt_ans.tag_configure("b", font=(FONT, 10, "bold"), foreground=FG)
        self.txt_ans.tag_configure("code", font=(MONO, 9), background=CODE_BG, foreground=SKY)
        self.txt_ans.tag_configure("quote", foreground=SUB, lmargin1=10, lmargin2=10)
        self.txt_ans.tag_configure("li", lmargin1=14, lmargin2=24)
        self.txt_ans.configure(state="disabled")
        # 答案区划词可继续追问（提问内容框保持可编辑，不绑定）
        self.txt_ans.bind("<ButtonRelease-1>", self._on_inner_select)

    # ------------------------------------------------------------ 文档上下文
    def choose_doc(self) -> None:
        paths = filedialog.askopenfilenames(
            parent=self.root,
            title="选择要作为参考的文档（可多选）",
            filetypes=[
                ("支持的文档", "*.pdf *.docx *.txt *.md *.markdown"),
                ("PDF", "*.pdf"),
                ("Word", "*.docx"),
                (
                    "文本 / 代码",
                    "*.txt *.md *.markdown *.csv *.json *.py *.js *.ts *.java "
                    "*.c *.cpp *.h *.go *.rs *.sql *.html *.xml *.yaml *.yml",
                ),
                ("所有文件", "*.*"),
            ],
        )
        if paths:
            self.load_documents([Path(p) for p in paths])

    def _autoload_doc(self) -> None:
        raw_list = self.cfg.get("last_doc_paths")
        candidates = []
        if isinstance(raw_list, list) and raw_list:
            candidates = [Path(str(p).strip()) for p in raw_list if str(p).strip()]
        else:
            raw = (self.cfg.get("last_doc_path") or "").strip()
            if raw:
                candidates = [Path(raw)]
        if not candidates:
            return
        valid = [p for p in candidates if p.is_file()]
        if valid:
            if len(valid) != len(candidates):
                self.cfg["last_doc_paths"] = [str(p) for p in valid]
                self.cfg["last_doc_path"] = str(valid[0])
                save_config(self.cfg)
            self.load_documents(valid, quiet=True)
        else:
            self.cfg["last_doc_paths"] = []
            self.cfg["last_doc_path"] = ""
            save_config(self.cfg)

    def _rebuild_doc_index(self) -> None:
        """根据 self.docs 重建扁平检索索引（调用方需持有 self.doc_lock）。"""
        chunks = []
        sources = []
        grams = []
        total_chars = 0
        for d in self.docs:
            total_chars += len(d["text"])
            chunks.extend(d["chunks"])
            sources.extend([d["name"]] * len(d["chunks"]))
            grams.extend(d["grams"])
        self.doc_chunks = tuple(chunks)
        self.doc_sources = tuple(sources)
        self.doc_grams = tuple(grams)
        self.doc_total_chars = total_chars
        if self.docs:
            self.doc_path = self.docs[0]["path"]
            self.doc_mtime = self.docs[0]["mtime"]
            self.doc_text = self.docs[0]["text"] if len(self.docs) == 1 else ""
        else:
            self.doc_path = None
            self.doc_mtime = 0.0
            self.doc_text = ""

    def load_document(self, path: Path, quiet: bool = False) -> None:
        self.load_documents([path], quiet=quiet)

    def load_documents(self, paths: list, quiet: bool = False) -> None:
        unique = []
        seen = set()
        for p in paths:
            p = Path(p)
            key = str(p.resolve()) if p.exists() else str(p)
            if key not in seen:
                seen.add(key)
                unique.append(p)
        if not unique:
            return
        self.doc_gen += 1
        dgen = self.doc_gen
        if len(unique) == 1:
            name = unique[0].name
            self.lbl_doc.config(text=f"正在解析 {name[:12]}…", fg=SUB)
            if not quiet:
                self.status.config(text=f"正在解析文档：{name}")
        else:
            self.lbl_doc.config(text=f"正在解析 {len(unique)} 个文档…", fg=SUB)
            if not quiet:
                self.status.config(text=f"正在解析 {len(unique)} 个文档…")
        try:
            self.btn_doc.config(state="disabled")
        except Exception:
            log("禁用文档按钮异常\n" + traceback.format_exc())

        def work():
            try:
                docs = []
                failed = []
                for path in unique:
                    name = path.name
                    try:
                        text = normalize_text(read_document(path))
                    except Exception as e:
                        failed.append(f"{name}（{e}）")
                        continue
                    if not text.strip():
                        failed.append(f"{name}（未提取到文字）")
                        continue
                    try:
                        chunks = tuple(split_chunks(text))
                        gram_list = []
                        for ci, c in enumerate(chunks):
                            gram_list.append(_bigrams(c))
                            # 定期让出 GIL，避免大文档建索引期间阻塞全局鼠标钩子回调
                            if (ci & 31) == 31:
                                time.sleep(0)
                        grams = tuple(gram_list)
                        mtime = path.stat().st_mtime
                    except Exception as e:
                        failed.append(f"{name}（{e}）")
                        continue
                    docs.append(
                        {
                            "path": path,
                            "name": name,
                            "text": text,
                            "chunks": chunks,
                            "grams": grams,
                            "mtime": mtime,
                        }
                    )
                if not docs:
                    msg = "；".join(failed) if failed else "未选择有效文档"
                    self.msg_q.put(("doc_error", dgen, msg))
                    return
                self.msg_q.put(
                    (
                        "doc",
                        dgen,
                        {
                            "docs": docs,
                            "failed": failed,
                            "quiet": quiet,
                        },
                    )
                )
            except BaseException as exc:
                log("文档后台解析异常\n" + traceback.format_exc())
                self.msg_q.put(("doc_error", dgen, f"解析失败：{exc}"))

        threading.Thread(target=work, daemon=True).start()

    def _on_doc_loaded(self, info: dict, dgen: int = 0) -> None:
        if dgen and dgen != self.doc_gen:
            return
        docs = info["docs"]
        failed = info.get("failed") or []
        with self.doc_lock:
            self.docs = list(docs)
            self._rebuild_doc_index()
        self.cfg["last_doc_paths"] = [str(d["path"]) for d in docs]
        self.cfg["last_doc_path"] = str(docs[0]["path"])
        save_config(self.cfg)
        self.btn_doc.config(state="normal", text="换文档")
        if not self.btn_doc_clear.winfo_manager():
            self.btn_doc_clear.pack(side="right", padx=(0, 4), before=self.lbl_doc)
        self._update_doc_label()
        if failed:
            log("部分文档加载跳过：" + "；".join(failed))
        if not info.get("quiet"):
            if len(docs) == 1:
                tip = f"已加载 {docs[0]['name'][:16]} · 回答优先依据文档"
            else:
                tip = f"已加载 {len(docs)} 个文档 · 回答优先依据文档"
            if failed:
                tip += f"（跳过 {len(failed)} 个）"
            self.status.config(text=tip)

    def _on_doc_error(self, msg: str, dgen: int = 0) -> None:
        if dgen and dgen != self.doc_gen:
            return
        self.btn_doc.config(state="normal")
        if self.docs:
            self.btn_doc.config(text="换文档")
            self._update_doc_label()
        else:
            self.btn_doc.config(text="加载文档")
            self.lbl_doc.config(text="文档加载失败", fg=WARN)
        self.status.config(text=msg[:120])
        log(msg)

    def remove_doc(self) -> None:
        self.doc_gen += 1
        with self.doc_lock:
            self.docs = []
            self._rebuild_doc_index()
        self.cfg["last_doc_paths"] = []
        self.cfg["last_doc_path"] = ""
        save_config(self.cfg)
        self.btn_doc.config(text="加载文档")
        self.btn_doc_clear.pack_forget()
        self._update_doc_label()
        self.status.config(text="已移除文档，回答将基于通用知识")

    def _update_doc_label(self) -> None:
        with self.doc_lock:
            n_docs = len(self.docs)
            first_name = self.docs[0]["name"] if self.docs else ""
            total = self.doc_total_chars
            count = len(self.doc_chunks)
        if not n_docs:
            self.lbl_doc.config(text="未加载文档 · 回答基于通用知识", fg=SUB)
            return
        if n_docs == 1:
            name = first_name if len(first_name) <= 10 else first_name[:9] + "…"
            self.lbl_doc.config(text=f"{name} · {total:,} 字 · {count} 段", fg=TEXT_SOFT)
        else:
            self.lbl_doc.config(text=f"已加载 {n_docs} 个文档 · {total:,} 字 · {count} 段", fg=TEXT_SOFT)

    def _refresh_doc_if_needed(self) -> None:
        """文档被外部修改保存后，提问时自动重新解析（在后台线程调用）。"""
        with self.doc_lock:
            snap = [(i, d["path"], d["mtime"]) for i, d in enumerate(self.docs)]
        if not snap:
            return
        changed = []
        for idx, path, old_mtime in snap:
            try:
                mtime = path.stat().st_mtime
            except Exception:
                continue
            if abs(mtime - old_mtime) < 1e-6:
                continue
            try:
                text = normalize_text(read_document(path))
                if not text.strip():
                    continue
                chunks = tuple(split_chunks(text))
                grams = tuple(_bigrams(c) for c in chunks)
                changed.append((idx, path, text, chunks, grams, mtime))
            except Exception:
                log(f"文档自动重新解析失败（{path.name}）\n" + traceback.format_exc())
        if not changed:
            return
        with self.doc_lock:
            for idx, path, text, chunks, grams, mtime in changed:
                if idx < len(self.docs) and self.docs[idx]["path"] == path:
                    self.docs[idx]["text"] = text
                    self.docs[idx]["chunks"] = chunks
                    self.docs[idx]["grams"] = grams
                    self.docs[idx]["mtime"] = mtime
                    log(f"文档已变化，自动重新解析：{path.name}")
            self._rebuild_doc_index()

    def _pick_doc_chunks(self, query: str) -> tuple:
        try:
            budget = int(self.cfg.get("doc_context_chars", DOC_BUDGET))
        except Exception:
            budget = DOC_BUDGET
        if budget <= 0:
            return [], (), False
        # 引用片段数随预算放大，避免调大字数后仍只取 4 段
        top_k = max(DOC_TOP_K, budget // DOC_CHUNK + 2)
        with self.doc_lock:
            chunks = self.doc_chunks
            sources = self.doc_sources
            grams = self.doc_grams
            doc_names = tuple(d["name"] for d in self.docs)
        relevant = doc_query_relevant(query, chunks, grams)
        indices = retrieve_chunk_indices(query, chunks, grams, top_k, budget)
        if len(doc_names) > 1:
            picked = [f"【{sources[i]}】\n{chunks[i]}" for i in indices]
        else:
            picked = [chunks[i] for i in indices]
        return picked, doc_names, relevant

    # ------------------------------------------------------------ 监听状态
    def toggle_listen(self) -> None:
        self._resume_listen_on_restore = False
        self.press = None
        self.listening = not self.listening
        if self.listening:
            self._ensure_mouse_listener(refresh=True)
            self.dot.config(fg=OK)
            self.btn_listen.config(text="暂停", bg=CARD, activebackground=CARD_HOVER,
                                  fg=FG, activeforeground=FG,
                                  highlightbackground="#8eaf90")
            self.status.config(text="监听中 · Ctrl+Alt+Q 暂停")
            self.root.attributes("-topmost", self.var_top.get())
        else:
            self.dot.config(fg=SUB)
            self.btn_listen.config(text="开始检测", bg=ACCENT, activebackground=ACCENT_HOVER,
                                   fg="#ffffff", activeforeground="#ffffff",
                                   highlightbackground=ACCENT)
            self.status.config(text="已暂停 · 点「开始检测」生效")

    def _restore_listen_if_needed(self) -> None:
        """从任务栏/托盘恢复时，自动恢复最小化前开启的划词监听并刷新鼠标钩子。"""
        if self._resume_listen_on_restore:
            self._resume_listen_on_restore = False
            if not self.listening:
                self.toggle_listen()
                return
        if self.listening:
            self._ensure_mouse_listener(refresh=True)

    def _on_minimize(self, event=None) -> None:
        """窗口最小化时自动暂停检测，并显示悬浮的罗小黑桌宠。"""
        if event is not None and event.widget is not self.root:
            return
        try:
            if self.root.state() == "iconic":
                if self.listening:
                    self.toggle_listen()
                    self._resume_listen_on_restore = True
                    self.status.config(text="窗口已最小化 · 检测已暂停")
                if self.cfg.get("pet_enabled") and not self.pet_exited:
                    self._show_pet()
                    if self.pet_anim is not None:
                        self.pet_anim.set_active(True)
                self._sync_pet_base()
        except Exception:
            log("最小化处理失败\n" + traceback.format_exc())

    # ------------------------------------------------------------ 桌宠与多屏边界适配
    PET_MIN = 48
    PET_MAX = 320
    PET_STEP = 16

    def _all_monitor_rects(self) -> list:
        """枚举 Windows 全部已连接显示器（含外接副屏、左/上方负坐标扩展屏）矩形列表。"""
        rects = []
        try:
            u = ctypes.windll.user32
            MONITORENUMPROC = ctypes.WINFUNCTYPE(
                ctypes.c_int,
                ctypes.c_void_p,
                ctypes.c_void_p,
                ctypes.POINTER(wintypes.RECT),
                ctypes.c_ssize_t,
            )

            def _cb(_hmon, _hdc, lprc, _data):
                r = lprc.contents
                rects.append((int(r.left), int(r.top), int(r.right), int(r.bottom)))
                return 1

            u.EnumDisplayMonitors(None, None, MONITORENUMPROC(_cb), 0)
        except Exception:
            pass
        if not rects:
            sw = max(320, int(self.root.winfo_screenwidth()))
            sh = max(240, int(self.root.winfo_screenheight()))
            rects.append((0, 0, sw, sh))
        return rects

    def _monitor_for_point(self, cx: int, cy: int) -> tuple:
        """返回距 (cx, cy) 最近的显示器矩形 (left, top, right, bottom)。"""
        rects = self._all_monitor_rects()
        best = rects[0]
        best_d2 = None
        for ml, mt, mr, mb in rects:
            px = max(ml, min(cx, mr))
            py = max(mt, min(cy, mb))
            d2 = (cx - px) * (cx - px) + (cy - py) * (cy - py)
            if best_d2 is None or d2 < best_d2:
                best_d2 = d2
                best = (ml, mt, mr, mb)
        return best

    def _clamp_pet_pos(self, x: float, y: float, size: int) -> tuple:
        """支持外接显示器（副屏）：根据桌宠中心自动吸附当前/目标显示器，并允许平滑跨屏拖拽。

        返回姿态图左上角坐标；窗口原点需再减去 pet_layout 的边距。
        """
        try:
            w, h, lm, tm = pet_layout(size)
        except Exception:
            w = h = size
            lm = tm = 0
        rects = self._all_monitor_rects()
        ix, iy = int(x), int(y)
        cx, cy = ix + size // 2, iy + size // 2
        ml, mt, mr, mb = self._monitor_for_point(cx, cy)

        # 检查该显示器四边是否紧邻其他副屏，若相邻则允许流畅跨过接缝不被回弹挡住
        has_left = any(r2 <= ml + 2 and not (b2 <= mt or t2 >= mb) and (ml - r2) <= 48 for _, t2, r2, b2 in rects if (t2, b2) != (mt, mb) or r2 != mr)
        has_right = any(l2 >= mr - 2 and not (b2 <= mt or t2 >= mb) and (l2 - mr) <= 48 for l2, t2, _, b2 in rects if (t2, b2) != (mt, mb) or l2 != ml)
        has_top = any(b2 <= mt + 2 and not (r2 <= ml or l2 >= mr) and (mt - b2) <= 48 for l2, _, r2, b2 in rects if (l2, r2) != (ml, mr) or b2 != mb)
        has_bot = any(t2 >= mb - 2 and not (r2 <= ml or l2 >= mr) and (t2 - mb) <= 48 for l2, t2, r2, _ in rects if (l2, r2) != (ml, mr) or t2 != mt)

        seam = max(16, size // 2)
        min_x = (ml - seam) if has_left else (ml + lm)
        max_x = (mr + seam - size) if has_right else max(ml + lm, mr - w + lm - 8)
        min_y = (mt - seam) if has_top else (mt + tm)
        max_y = (mb + seam - size) if has_bot else max(mt + tm, mb - h + tm - 8)

        x_out = max(min_x, min(ix, max(min_x, max_x)))
        y_out = max(min_y, min(iy, max(min_y, max_y)))
        return x_out, y_out

    def _pet_loader(self, name: str):
        """桌宠姿态图：pet/<状态>.png；某个姿态图缺失时由引擎回退到顶栏形象图。"""
        from PIL import Image

        if name == "fallback":
            return Image.open(resource_path("app_mascot.png"))
        return Image.open(resource_path(f"pet/{name}.png"))

    def _pet_trigger(self, state: str, hold: float = None) -> None:
        """触发桌宠的一个临时形态（受惊变小猫 / 眼冒金星），到时通过 1 秒动作平滑回原形态。"""
        if self.pet_anim is not None:
            self.pet_anim.trigger(state, hold)

    def _show_pet_talk(self, text: str, stay_ms: int = 2600, cooldown: float = 0.0) -> None:
        """不抢余额展示的非侵入式桌宠对话冒泡。"""
        if (
            self.pet is None
            or self.balance_loading
            or (self._bubble_kind == "balance" and self.balance_bubble is not None)
        ):
            return
        now_m = time.monotonic()
        if cooldown > 0.0 and (now_m - self._last_work_bubble_at) < cooldown:
            return
        self._last_work_bubble_at = now_m
        self._show_balance_bubble(text, stay_ms=stay_ms, kind="idle")

    # ------------------------------------------------------------ 发呆与工作语料、自然节奏
    IDLE_CORPUS = (
        "好无聊啊…",
        "好饿啊…",
        "变回小黑猫省点妖力，呼噜呼噜…",
        "再不充点灵力，黑发又要褪成白毛啦…",
        "尾巴摇一摇～今天的桌面好安静呀…",
        "（团成一团小黑球，假装自己是一枚黑煤球）",
        "唔…想咬一口热乎乎的烤小鱼串…",
        "要是能再来一个香喷喷的酱油肉包就好了…",
        "好想啃酥脆流汁的大鸡腿和草莓小蛋糕…",
        "师父去哪儿忙了呀…留小黑自己看桌面…",
        "比丢别乱跑，不许偷吃我的小鱼干！",
        "呜…妖力快耗光了，让我趴桌上眯三秒钟…",
        "白发状态有点费神，先用黑猫形态节能中…",
        "呼啊…黑眼睛放空中（盯——）",
        "趴在任务栏边缘晒太阳，好惬意呀…",
        "哼哼…（晃着绿色大耳朵打节拍）",
        "刚才是不是有鼠标在蹭我耳朵？…好像没有",
        "把放大镜摆在爪边，随时准备破案！",
        "换件白T恤干饭心情都变好啦～",
        "认真学习的话，妖力可是会悄悄涨起来的哦",
        "看累了记得眨眨眼、喝口水歇一歇呀～",
        "遇到看不懂的句子，随时划词叫醒小黑呀！",
        "坐太久啦，要不要伸个懒腰学小黑猫弓弓背？",
        "偷偷瞄你一眼…嗯，继续加油！",
        "小黑的灵质搜索随时待命，点一下我就变身啦",
        "要是点太重吓到我，可是会“嘭”地炸毛变回小黑猫的！",
        "记得去“设置”顺手瞄瞄余额～（眼冒金星）",
        "桌面风好轻呀…耳朵尖都软绵绵的…",
        "一点点积累起来，已经很厉害啦！",
        "一只黑猫、两只黑猫…（数着数着犯困了）",
        "放大镜里亮晶晶的，好像藏着今天的好运！",
        "外面的云飘得好慢…像白发模式蓬蓬的卷毛",
        "小黑不挑食，烤鱼包子奶茶全都要！",
        "要是我睡着了，左键戳一戳就把我吓醒吧～",
        "嘿咻，换个坐姿继续帮主人守住桌面！",
        "今天也要元气满满哦，喵呜～",
    )

    IDLE_FOLLOWUPS = {
        "好无聊啊…": ("没人理小黑的话，我就缩成黑猫球打盹啦…", "咕噜…咕噜…（自言自语晃尾巴中）"),
        "好饿啊…": ("好想吃香喷喷的烤鱼串和酱油大肉包…", "听说认真学习就能解锁宵夜能量补给！"),
        "再不充点灵力，黑发又要褪成白毛啦…": ("不过白发看着也挺酷的，对吧？", "快去让我吸口高浓度灵气（比如提问几道题）～"),
        "呜…妖力快耗光了，让我趴桌上眯三秒钟…": ("就眯三秒…不许笑话本喵…",),
    }

    QA_START_CORPUS = (
        "收到！架起放大镜仔细端详中…",
        "嗡——灵力解析发动，马上看清这段内容！",
        "别急呀，小黑正在动用妖力速查！",
        "让我凑近看看里面藏了什么门道～",
        "全力分析中！白发模式也要稳稳拿捏！",
        "正在翻找关联线索，马上给你整理出来～",
    )

    QA_DONE_CORPUS = (
        "搞定啦！快从最上面开始瞧瞧吧～",
        "解析完成！小黑厉害吧，夸夸我～",
        "呼～查清楚了！有疑问再划词叫我！",
        "完美交卷！奖励小黑一串小烤鱼吧！",
    )

    PET_PAT_CAT_CORPUS = (
        "喵～",
        "喵～（呼噜呼噜…顺毛好舒服～）",
        "喵～（眯起眼睛享受地蹭蹭～）",
    )

    PET_PAT_HUMAN_CORPUS = (
        "嘿嘿，别老揉我脑袋啦，会长不高的！",
        "哼哼～看在烤鱼的份上让你摸一下！",
        "好啦好啦，蓬蓬头发都要揉乱啦～",
        "满血复活！随时帮师父查资料！",
    )

    MARTIAL_SHOUT_CORPUS = (
        "嘿～",
        "哈～",
        "嚯～！",
        "嘿呀～",
        "嘿～哈～！",
    )

    WHITE_MARTIAL_STATES = frozenset((
        "idle_depleted", "idle_wushu_2", "idle_wushu_3",
        "idle_white_tee", "idle_white_tee_2",
        "idle_white_hoodie", "idle_white_hoodie_2",
    ))

    def _pick_martial_shout(self) -> str:
        last = getattr(self, "_last_martial_shout", "")
        choices = [s for s in self.MARTIAL_SHOUT_CORPUS if s != last] or list(self.MARTIAL_SHOUT_CORPUS)
        pick = random.choice(choices)
        self._last_martial_shout = pick
        return pick

    def _tick_martial_bubble(self) -> None:
        """白发人形态打拳练功时，配合动作节奏自然冒出「嘿～」「哈～」武术气泡。"""
        if (
            self.pet is None
            or self.pet_anim is None
            or self.root.state() not in ("iconic", "withdrawn")
            or self.balance_loading
            or self.pet_drag is not None
            or self.pet_anim.working
            or self.pet_anim.hovering
            or self.pet_anim.overlay is not None
        ):
            self._martial_active_state = None
            return
        try:
            vis = self.pet_anim.active_visual_state()
        except Exception:
            return
        now_m = time.monotonic()
        if vis not in self.WHITE_MARTIAL_STATES:
            self._martial_active_state = None
            return
        # 切换进白发练拳态后先无聊约 3.4s，正式开始出招后约 0.5s 呼喝第一声，随后每隔 4.6~6.8s 呼喝一声
        base_group = "wushu" if vis in ("idle_depleted", "idle_wushu_2", "idle_wushu_3") else vis.replace("_2", "")
        if getattr(self, "_martial_active_state", None) != base_group:
            self._martial_active_state = base_group
            self._next_martial_shout_at = now_m + 3.9
            return
        if now_m >= getattr(self, "_next_martial_shout_at", 0.0) and self.balance_bubble is None:
            self._next_martial_shout_at = now_m + random.uniform(4.6, 6.8)
            self._show_balance_bubble(self._pick_martial_shout(), stay_ms=1750, kind="idle")

    def _pick_idle_line(self) -> str:
        """从发呆语料库抽取不连续重复的台词，白发打拳态优先配武术呼喝，其余按时段混入问候。"""
        if self.pet_anim is not None:
            try:
                if self.pet_anim.active_visual_state() in self.WHITE_MARTIAL_STATES:
                    return self._pick_martial_shout()
            except Exception:
                pass
        if self._idle_followup:
            line = self._idle_followup
            self._idle_followup = None
            self._last_idle_text = line
            return line

        if not self._idle_bag:
            pool = list(self.IDLE_CORPUS)
            h = datetime.now().hour
            if 6 <= h < 11:
                pool.extend(("早安～今天也要元气满满呀", "早上好！有没有乖乖吃早饭呀？"))
            elif 11 <= h < 14:
                pool.extend(("到午饭时间啦，好饿啊，先去吃饭吧～", "中午吃完饭小憩一会儿也不错呢"))
            elif 14 <= h < 17:
                pool.extend(("下午有点犯困了…喝口水提提神吧", "下午茶时间到，好想吃小甜点…"))
            elif h >= 22 or h < 5:
                pool.extend(("夜深啦，早点休息不要熬太晚哦", "好困…星星都要睡着了，你也早点睡吧"))
            random.shuffle(pool)
            if len(pool) > 1 and pool[-1] == self._last_idle_text:
                pool[0], pool[-1] = pool[-1], pool[0]
            self._idle_bag = pool

        line = self._idle_bag.pop()
        self._last_idle_text = line
        choices = self.IDLE_FOLLOWUPS.get(line)
        if choices and random.random() < 0.35:
            self._idle_followup = random.choice(choices)
        return line

    def _sync_pet_base(self) -> None:
        """桌宠的基础形态跟随主窗口：最小化或托盘隐藏时进入黑猫/干饭发呆，否则进入认真观察。"""
        idle = self.root.state() in ("iconic", "withdrawn")
        if self.pet_anim is not None:
            if idle:
                self.pet_anim.set_working(False)
            self.pet_anim.set_base("idle" if idle else "observe")
        if idle:
            self._idle_first = True
            self._schedule_egg()
        else:
            self._cancel_egg()
            if self._bubble_kind == "idle":
                self._hide_balance_bubble()

    def _schedule_egg(self, delay_s: float = None) -> None:
        """模拟真人发呆节奏：首次进入发呆后较快冒话，后续在长短不等的随机间隔间自然触发。"""
        self._cancel_egg()
        if (
            self.pet is None
            or self.pet_anim is None
            or self.root.state() not in ("iconic", "withdrawn")
        ):
            return
        if delay_s is None:
            if self._idle_first:
                delay_s = random.uniform(12.0, 30.0)
            elif self._idle_followup:
                delay_s = random.uniform(14.0, 26.0)
            else:
                r = random.random()
                if r < 0.22:
                    delay_s = random.uniform(22.0, 42.0)   # 偶尔连着碎碎念两句
                elif r < 0.82:
                    delay_s = random.uniform(50.0, 145.0)  # 常态自然放空间隔
                else:
                    delay_s = random.uniform(160.0, 320.0) # 偶尔安静久一点再冒泡
        self._egg_after = self.root.after(int(delay_s * 1000), self._egg_fire)

    def _cancel_egg(self) -> None:
        if self._egg_after is not None:
            try:
                self.root.after_cancel(self._egg_after)
            except Exception:
                pass
            self._egg_after = None

    def _egg_fire(self) -> None:
        self._egg_after = None
        if (
            self.pet is None
            or self.pet_anim is None
            or self.root.state() not in ("iconic", "withdrawn")
        ):
            return
        # 正在拖放、悬停互动或查询/显示余额时不打断，稍后再试
        if (
            self.balance_loading
            or self.balance_bubble is not None
            or self.pet_drag is not None
            or self.pet_anim.hovering
        ):
            self._schedule_egg(delay_s=random.uniform(12.0, 24.0))
            return
        self._idle_first = False
        line = self._pick_idle_line()
        stay_ms = max(3400, min(5000, 2800 + len(line) * 95))
        self._show_balance_bubble(line, stay_ms=stay_ms, kind="idle")
        self._schedule_egg()

    def _pet_motion(self, event) -> None:
        """鼠标在桌宠身上移动（未按下）：盯着鼠标方向看。"""
        if self.pet_anim is None or self.pet_drag:
            return
        if self.pet_anim.alpha_at(event.x, event.y) < 24:
            self.pet_anim.hover(False)
            return
        self.pet_anim.hover(True, event.x, event.y)

    def _pet_leave(self, event) -> None:
        if self.pet_anim is not None:
            self.pet_anim.hover(False)

    def _start_async_pet_boot(self) -> None:
        """后台低优先级逐张预载桌宠贴图，解码完成后通过消息队列在主线程 <5ms 无感挂载桌宠窗口。"""
        if self.pet is not None or self._pet_preloading:
            return
        if self._pet_preloaded is not None:
            self.root.after(10, self._show_pet)
            return
        if PetAnimator is None or not hasattr(PetAnimator, "preload_masters"):
            self.root.after(60, self._show_pet)
            return
        self._pet_preloading = True

        def _worker():
            try:
                pre = PetAnimator.preload_masters(self._pet_loader, yield_s=0.006)
                self._pet_preloaded = pre
            except Exception:
                log("后台预加载桌宠贴图失败\n" + traceback.format_exc())
            finally:
                self._pet_preloading = False
                self.msg_q.put(("pet_ready", 0, None))

        threading.Thread(target=_worker, daemon=True).start()

    def _show_pet(self) -> None:
        """最小化后显示桌宠：可拖动换位置、滚轮改大小，单击恢复主窗口。"""
        if self.pet is not None:
            try:
                self.pet.attributes("-topmost", False)
                self.pet.deiconify()
                self.pet.lower()
                if self.pet_anim is not None:
                    self.pet_anim.set_active(self.root.state() in ("iconic", "withdrawn"))
                return
            except Exception:
                self.pet = None
                self._pet_hwnd = 0
        if PetAnimator is None or pet_layout is None:
            log("桌宠动画引擎不可用，桌宠不显示")
            return
        try:
            self.pet_size = max(
                self.PET_MIN, min(self.PET_MAX, int(self.cfg.get("pet_size") or 128))
            )
        except Exception:
            self.pet_size = 128
        size = self.pet_size
        w, h, lm, tm = pet_layout(size)

        win = tk.Toplevel(self.root)
        win.withdraw()  # 先隐藏，等画面与位置就绪后再显示，避免闪动
        win.overrideredirect(True)
        win.attributes("-topmost", False)  # 桌宠只待在桌面层，不压住视频等窗口
        try:
            self.pet_anim = PetAnimator(
                win,
                self._pet_loader,
                log=lambda: log("桌宠动画帧渲染失败\n" + traceback.format_exc()),
                preloaded=self._pet_preloaded,
            )
            if self._pet_preloaded is None and self.pet_anim.masters:
                self._pet_preloaded = (dict(self.pet_anim.masters), dict(self.pet_anim._bboxes))
            self.pet_anim.set_size(size, fast=True)
        except Exception:
            self.pet_anim = None
            win.destroy()
            log("桌宠图片加载失败\n" + traceback.format_exc())
            return

        win.bind("<ButtonPress-1>", self._pet_press)
        win.bind("<B1-Motion>", self._pet_move)
        win.bind("<ButtonRelease-1>", self._pet_release)
        win.bind("<MouseWheel>", self._pet_wheel)
        win.bind("<Button-3>", self._pet_menu)
        win.bind("<Motion>", self._pet_motion)
        win.bind("<Leave>", self._pet_leave)

        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        pos = self.cfg.get("pet_pos")
        if isinstance(pos, list) and len(pos) == 2:
            x, y = self._clamp_pet_pos(pos[0], pos[1], size)
        else:
            x, y = self._clamp_pet_pos(sw - size - 36, sh - size - 90, size)
        # 窗口比姿态图大一圈（上方留给跳跃），所以窗口原点要往上、往左挪
        win.geometry(f"{w}x{h}+{x - lm}+{y - tm}")

        win.update_idletasks()
        self.pet = win
        self._sync_pet_base()
        self.pet_anim.set_active(self.root.state() in ("iconic", "withdrawn"))
        self.pet_anim.start()  # 第一帧先画好，再显示窗口
        # 解除与主窗口的 owner 关系，避免主窗口最小化时桌宠被系统一并隐藏
        try:
            hwnd = self._hwnd(win)
            self._pet_hwnd = hwnd
            if hwnd:
                ctypes.windll.user32.SetWindowLongPtrW(hwnd, -8, 0)
        except Exception:
            pass
        win.deiconify()
        win.lower()  # 沉到普通窗口之下，回到桌面时仍然可见

    def _pet_rect(self) -> tuple:
        """桌宠姿态图所在方块的实际外框（物理像素），避免 Tk 位置滞后。
        窗口比姿态图大一圈，这里换算回姿态图的左上角：拖动、位置记忆、气泡定位都按它算。"""
        size = self.pet_size
        _, _, lm, tm = pet_layout(size)
        try:
            r = wintypes.RECT()
            hwnd = self._hwnd(self.pet)
            if hwnd and ctypes.windll.user32.GetWindowRect(hwnd, ctypes.byref(r)):
                return r.left + lm, r.top + tm, r.left + lm + size, r.top + tm + size
        except Exception:
            pass
        x, y = self.pet.winfo_x(), self.pet.winfo_y()
        return x + lm, y + tm, x + lm + size, y + tm + size

    def _pet_press(self, event) -> None:
        rx, ry, _, _ = self._pet_rect()
        self.pet_drag = {
            "x": event.x_root,
            "y": event.y_root,
            "wx": rx,
            "wy": ry,
            "moved": False,
        }
        if self.pet_anim is not None:
            self.pet_anim.hover(False)
        try:
            event.widget.grab_set()  # 拖动时持续捕获鼠标，快速拖动也不丢事件
        except Exception:
            pass

    def _pet_move(self, event) -> None:
        d = self.pet_drag
        if not d or self.pet is None:
            return
        dx, dy = event.x_root - d["x"], event.y_root - d["y"]
        if abs(dx) + abs(dy) <= 3:
            return
        d["moved"] = True
        x, y = self._clamp_pet_pos(d["wx"] + dx, d["wy"] + dy, self.pet_size)
        try:
            _, _, lm, tm = pet_layout(self.pet_size)
            self.pet.geometry(f"+{x - lm}+{y - tm}")
            self._move_balance_bubble(x, y)
        except Exception:
            pass

    def _pet_release(self, event) -> None:
        d = self.pet_drag
        self.pet_drag = None
        try:
            event.widget.grab_release()
        except Exception:
            pass
        if not d:
            return
        if not d["moved"]:
            # 人形被左键点击时触发约 1 秒非渐变人→兽变成“受惊小猫”，后续若回答/查余额立刻再 1 秒兽→人
            self._pet_trigger("startle", hold=2.35)
            self._restore_from_pet()
            return
        try:
            rx, ry, _, _ = self._pet_rect()
            self.cfg["pet_pos"] = [rx, ry]
            save_config(self.cfg)
        except Exception:
            pass

    def _pet_wheel(self, event) -> None:
        if self.pet is None or not event.delta:
            return
        step = self.PET_STEP if event.delta > 0 else -self.PET_STEP
        new_size = max(self.PET_MIN, min(self.PET_MAX, self.pet_size + step))
        if new_size != self.pet_size:
            self._resize_pet(new_size)

    def _save_pet_size_debounced(self) -> None:
        self._resize_save_after = None
        save_config(self.cfg)

    def _resize_pet(self, new_size: int) -> None:
        """滚轮缩放桌宠：即时缩放当前帧零卡顿，以中心为锚点并保持在屏幕内，停止滚动后再保存配置。"""
        if self.pet is None or self.pet_anim is None or pet_layout is None:
            return
        try:
            rx, ry, rr, rb = self._pet_rect()
            cx, cy = (rx + rr) // 2, (ry + rb) // 2
            x, y = self._clamp_pet_pos(cx - new_size // 2, cy - new_size // 2, new_size)
            w, h, lm, tm = pet_layout(new_size)
            self.pet_size = new_size
            self.pet_anim.set_size(new_size, fast=True)
            self.pet.geometry(f"{w}x{h}+{x - lm}+{y - tm}")
            self.pet.update_idletasks()
            self.pet_anim._push(self.pet_anim.render_once())
            self._move_balance_bubble(x, y)
        except Exception:
            log("桌宠缩放失败\n" + traceback.format_exc())
            return
        self.cfg["pet_size"] = new_size
        self.cfg["pet_pos"] = [x, y]
        old_after = getattr(self, "_resize_save_after", None)
        if old_after is not None:
            try:
                self.root.after_cancel(old_after)
            except Exception:
                pass
        self._resize_save_after = self.root.after(320, self._save_pet_size_debounced)

    # ------------------------------------------------------------ 余额
    def _pet_menu(self, event) -> None:
        """右键桌宠弹出的菜单：先快照此刻屏幕实际显示的形态，保证摸摸反应精确匹配当前随机态。"""
        if self.pet is None:
            return
        self._pat_target_state = None
        if self.pet_anim is not None:
            try:
                self._pat_target_state = self.pet_anim.active_visual_state()
                self.pet_anim.hover(False)
            except Exception:
                pass
        menu = None
        try:
            menu = tk.Menu(
                self.root,
                tearoff=0,
                bg=CARD,
                fg=FG,
                activebackground=SEL,
                activeforeground=FG,
                font=(FONT, 9),
                bd=0,
            )
            menu.add_command(label="摸摸小黑", command=self._pat_pet)
            menu.add_command(label="显示余额", command=self._start_balance_query)
            menu.add_command(label="退出", command=self._exit_pet)
            self._pet_menu_obj = menu
            menu.tk_popup(event.x_root, event.y_root)
        except Exception:
            log("桌宠菜单显示失败\n" + traceback.format_exc())
        finally:
            if menu is not None:
                try:
                    menu.grab_release()
                except Exception:
                    pass

    def _pat_pet(self) -> None:
        """右键互动摸摸小黑：无论当前处于人态还是兽态，统一变成兽形态小黑猫享受抚摸并喵～。"""
        cur_st = getattr(self, "_pat_target_state", None)
        self._pat_target_state = None
        if self.pet_anim is not None:
            self.pet_anim.hover(False)
            if not cur_st:
                if hasattr(self.pet_anim, "active_visual_state"):
                    cur_st = self.pet_anim.active_visual_state()
                else:
                    cur_st = getattr(self.pet_anim, "cur", "idle")
        cur_st = cur_st or "idle"
        is_loaf = cur_st in ("idle", "idle_yawn_1", "idle_yawn_2", "pat_cat_loaf")
        is_cat = is_loaf or cur_st in ("idle_sit", "idle_sit_yawn", "startle", "pat_cat")
        pat_state = "pat_cat_loaf" if is_loaf else "pat_cat"
        line = "喵～" if is_loaf else random.choice(self.PET_PAT_CAT_CORPUS)
        if self.pet_anim is not None:
            # 人形态点摸摸会先演约 1.0s 人变猫烟云特效，再保留约 2.65s 享受被摸小猫态
            self.pet_anim.trigger(pat_state, hold=2.65 if is_cat else 3.65)
        self._show_pet_talk(line, stay_ms=2600 if is_cat else 3400)

    def _start_balance_query(self) -> None:
        """查询 DeepSeek 账户余额，在桌宠左上角用气泡显示。"""
        if self.balance_loading:
            return
        self._pet_trigger("money")
        key = (self.cfg.get("api_key") or "").strip()
        if not key:
            self._show_balance_bubble("请先在设置中填写 API Key", kind="balance")
            return
        if "api.deepseek.com" not in str(self.cfg.get("base_url") or ""):
            self._show_balance_bubble("当前接口无法查询余额\n仅支持 DeepSeek 官方接口", kind="balance")
            return
        self.balance_loading = True
        self._show_balance_bubble("正在查询余额…", kind="balance")

        def work() -> None:
            msg = ""
            try:
                resp = requests.get(
                    "https://api.deepseek.com/user/balance",
                    headers={
                        "Accept": "application/json",
                        "Authorization": f"Bearer {key}",
                    },
                    timeout=12,
                )
                if resp.status_code == 401:
                    msg = "查询失败：API Key 无效"
                elif resp.status_code != 200:
                    msg = f"查询失败（HTTP {resp.status_code}）"
                else:
                    data = resp.json()
                    parts = []
                    order = {"CNY": 0, "USD": 1}
                    infos = sorted(
                        data.get("balance_infos") or [],
                        key=lambda it: order.get(
                            str(it.get("currency") or "").upper(), 9
                        ),
                    )
                    for item in infos:
                        cur = str(item.get("currency") or "").upper()
                        sym = {"CNY": "¥", "USD": "$"}.get(cur, f"{cur} ")
                        parts.append(f"{sym}{item.get('total_balance', '0')}")
                    if not parts:
                        msg = "余额信息为空"
                    else:
                        msg = "余额：" + "   ".join(parts)
                        if not data.get("is_available", True):
                            msg += "\n余额不足，API 调用可能失败"
            except requests.Timeout:
                msg = "查询失败：请求超时"
            except Exception as exc:
                msg = f"查询失败：{str(exc)[:80]}"
            self.msg_q.put(("balance", 0, msg))

        threading.Thread(target=work, daemon=True).start()

    def _finish_balance(self, msg: str) -> None:
        self.balance_loading = False
        self._pet_trigger("money")
        if self.pet is None:
            return
        self._show_balance_bubble(msg, stay_ms=3800, kind="balance")

    @staticmethod
    def _bubble_win32():
        """独立的 Win32 LayeredWindow API 句柄，避免修改全局 windll 签名。"""
        u = ctypes.WinDLL("user32")
        g = ctypes.WinDLL("gdi32")

        class BIH(ctypes.Structure):
            _fields_ = [
                ("biSize", wintypes.DWORD), ("biWidth", ctypes.c_long), ("biHeight", ctypes.c_long),
                ("biPlanes", wintypes.WORD), ("biBitCount", wintypes.WORD),
                ("biCompression", wintypes.DWORD), ("biSizeImage", wintypes.DWORD),
                ("biXPelsPerMeter", ctypes.c_long), ("biYPelsPerMeter", ctypes.c_long),
                ("biClrUsed", wintypes.DWORD), ("biClrImportant", wintypes.DWORD),
            ]

        class BI(ctypes.Structure):
            _fields_ = [("bmiHeader", BIH), ("bmiColors", wintypes.DWORD * 1)]

        class BLEND(ctypes.Structure):
            _fields_ = [
                ("BlendOp", ctypes.c_byte), ("BlendFlags", ctypes.c_byte),
                ("SourceConstantAlpha", ctypes.c_byte), ("AlphaFormat", ctypes.c_byte),
            ]

        u.GetWindowLongPtrW.restype = ctypes.c_ssize_t
        u.GetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int]
        u.SetWindowLongPtrW.restype = ctypes.c_ssize_t
        u.SetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_ssize_t]
        u.GetDC.restype = ctypes.c_void_p
        u.GetDC.argtypes = [wintypes.HWND]
        u.ReleaseDC.argtypes = [wintypes.HWND, ctypes.c_void_p]
        u.UpdateLayeredWindow.restype = wintypes.BOOL
        u.UpdateLayeredWindow.argtypes = [
            wintypes.HWND, ctypes.c_void_p, ctypes.POINTER(wintypes.POINT),
            ctypes.POINTER(wintypes.SIZE), ctypes.c_void_p, ctypes.POINTER(wintypes.POINT),
            wintypes.COLORREF, ctypes.POINTER(BLEND), wintypes.DWORD,
        ]
        g.CreateCompatibleDC.restype = ctypes.c_void_p
        g.CreateCompatibleDC.argtypes = [ctypes.c_void_p]
        g.CreateDIBSection.restype = ctypes.c_void_p
        g.CreateDIBSection.argtypes = [
            ctypes.c_void_p, ctypes.POINTER(BI), wintypes.UINT,
            ctypes.POINTER(ctypes.c_void_p), ctypes.c_void_p, wintypes.DWORD,
        ]
        g.SelectObject.restype = ctypes.c_void_p
        g.SelectObject.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        g.DeleteObject.argtypes = [ctypes.c_void_p]
        g.DeleteDC.argtypes = [ctypes.c_void_p]
        return u, g, BIH, BI, BLEND

    def _render_bubble_image(self, text: str, kind: str = "balance"):
        """用 4 倍超采样绘制与人猫变身同款的「妖力化形烟云风」文字气泡（带位图缓存，避免重复超采样卡顿）。"""
        cache_key = (text, kind, round(self.ui, 2))
        hit = self._bubble_img_cache.get(cache_key)
        if hit is not None:
            return hit
        from PIL import Image, ImageDraw, ImageFilter, ImageFont

        sc = self.ui
        font_px = max(12, int(round(13 * sc)))
        font_name = "msyhbd.ttc" if kind == "balance" else "msyh.ttc"
        f_key = (font_name, font_px)
        font = self._bubble_font_cache.get(f_key)
        if font is None:
            try:
                font = ImageFont.truetype(font_name, font_px)
            except Exception:
                try:
                    font = ImageFont.truetype("msyh.ttc", font_px)
                except Exception:
                    font = ImageFont.load_default()
            self._bubble_font_cache[f_key] = font

        lines = text.split("\n")
        tmp_draw = ImageDraw.Draw(Image.new("RGBA", (8, 8)))
        line_boxes = [tmp_draw.textbbox((0, 0), ln or " ", font=font) for ln in lines]
        line_ws = [b[2] - b[0] for b in line_boxes]
        ascent_pad = max(2, int(round(font_px * 1.42)))
        tw = max(line_ws) if line_ws else int(30 * sc)
        th = ascent_pad * len(lines)

        badge_sz = max(16, int(round(18 * sc)))
        badge_gap = max(6, int(round(7 * sc)))
        pad_l = max(14, int(round(15 * sc)))
        pad_r = max(16, int(round(17 * sc)))
        pad_v = max(10, int(round(11 * sc)))
        bw = pad_l + badge_sz + badge_gap + tw + pad_r
        bh = max(badge_sz + int(round(14 * sc)), th + pad_v * 2)

        puff_out = max(3, int(round(3.0 * sc)))   # 微幅柔顺云弧起伏（仅约 2~2.5px 平滑绵柔起伏，无尖角波浪）
        ring_extra = max(11, int(round(12 * sc))) # 左右翡翠灵力双光环安全边距
        tail_h = max(14, int(round(15 * sc)))     # 右下角两粒圆润飘散小云泡高度
        mx = puff_out + ring_extra
        my_top = puff_out + max(7, int(round(8 * sc)))
        cw = bw + mx * 2
        ch = bh + my_top + puff_out + tail_h + max(5, int(round(6 * sc)))

        S = 4
        W, H = cw * S, ch * S
        x0, y0 = mx * S, my_top * S
        x1, y1 = (mx + bw) * S, (my_top + bh) * S
        rad = (y1 - y0) // 2

        # 与 pet_anim._poof_cloud_frame 完全同源的变身烟云赛璐珞配色
        smoke_rim = (40, 68, 50)
        smoke_fill = (253, 252, 246)
        if kind == "balance":
            smoke_sh = (232, 241, 204)
            ring_col_1 = (152, 208, 76)
            ring_col_2 = (238, 206, 72)
        else:
            smoke_sh = (218, 239, 210)
            ring_col_1 = (96, 194, 96)
            ring_col_2 = (168, 228, 112)

        # 1. 背景层：左右两端环抱云团的双层半透明翡翠/竹青妖力灵环弧（呼应人猫变身光环）
        fx_bg = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        fd = ImageDraw.Draw(fx_bg)
        cy_mid = 0.5 * (y0 + y1)
        r_arc1 = rad + 3.6 * sc * S
        r_arc2 = r_arc1 + 4.6 * sc * S
        lcx = x0 + rad
        rcx = x1 - rad
        w_r1 = max(4, int(round(2.0 * sc * S)))
        w_r2 = max(3, int(round(1.25 * sc * S)))
        fd.arc([lcx - r_arc1, cy_mid - r_arc1, lcx + r_arc1, cy_mid + r_arc1],
               start=124, end=236, fill=ring_col_1 + (210,), width=w_r1)
        fd.arc([lcx - r_arc2, cy_mid - r_arc2, lcx + r_arc2, cy_mid + r_arc2],
               start=138, end=222, fill=ring_col_2 + (155,), width=w_r2)
        fd.arc([rcx - r_arc1, cy_mid - r_arc1, rcx + r_arc1, cy_mid + r_arc1],
               start=-56, end=56, fill=ring_col_1 + (210,), width=w_r1)
        fd.arc([rcx - r_arc2, cy_mid - r_arc2, rcx + r_arc2, cy_mid + r_arc2],
               start=-42, end=42, fill=ring_col_2 + (155,), width=w_r2)

        # 2. 构造平滑柔顺的微起伏云朵胶囊轮廓（上下仅 2~3 段极缓正弦柔弧，左右圆滑半圆，零尖锐波谷）
        cloud_mask = Image.new("L", (W, H), 0)
        md = ImageDraw.Draw(cloud_mask)
        span_x = max(1.0, float(rcx - lcx))
        # 短句仅 2 段轻柔微拱，长句最多 3 段舒展微拱，首尾导数为 0 与左右圆弧无缝相切
        n_waves = 2 if span_x < 150 * sc * S else 3
        wave_amp = 2.1 * sc * S
        poly_pts = []
        n_seg = 96
        # 上沿：从左到右舒展微拱
        for i in range(n_seg + 1):
            u = i / n_seg
            px = lcx + u * (rcx - lcx)
            env = math.sin(math.pi * u) ** 0.85
            swell = wave_amp * 0.5 * (1.0 - math.cos(2.0 * math.pi * n_waves * u)) * env
            poly_pts.append((px, y0 - swell))
        # 右端圆润半圆弧 (-90° -> +90°)
        for i in range(1, 48):
            ar = math.radians(-90.0 + 180.0 * i / 48.0)
            s_cap = 1.1 * sc * S * (math.cos(ar) ** 2)
            poly_pts.append((rcx + (rad + s_cap) * math.cos(ar), cy_mid + rad * math.sin(ar)))
        # 下沿：从右到左舒展微拱
        for i in range(n_seg + 1):
            u = i / n_seg
            px = rcx - u * (rcx - lcx)
            env = math.sin(math.pi * u) ** 0.85
            swell = wave_amp * 0.5 * (1.0 - math.cos(2.0 * math.pi * n_waves * u)) * env
            poly_pts.append((px, y1 + swell))
        # 左端圆润半圆弧 (+90° -> +270°)
        for i in range(1, 48):
            ar = math.radians(90.0 + 180.0 * i / 48.0)
            s_cap = 1.1 * sc * S * (math.cos(ar) ** 2)
            poly_pts.append((lcx + (rad + s_cap) * math.cos(ar), cy_mid + rad * math.sin(ar)))

        md.polygon(poly_pts, fill=255)

        # 右下角两粒独立饱满圆润小烟云泡泡尾（轻微悬离底边，避免出现细窄连接缺口）
        t1x = x1 - max(20, int(round(22 * sc))) * S
        t1y = y1 + int(round(6.6 * sc)) * S
        t1r = int(round(4.4 * sc)) * S
        t2x = t1x + int(round(8.6 * sc)) * S
        t2y = t1y + int(round(6.0 * sc)) * S
        t2r = int(round(2.7 * sc)) * S
        tip_x, tip_y = t2x + t2r, t2y + t2r
        for tx_c, ty_c, tr_c in ((t1x, t1y, t1r), (t2x, t2y, t2r)):
            md.ellipse([tx_c - tr_c, ty_c - tr_c, tx_c + tr_c, ty_c + tr_c], fill=255)

        # 轻柔竹青环境底影
        shadow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        sh_alpha = cloud_mask.point(lambda v: int(v * 0.17))
        sh_layer = Image.new("RGBA", (W, H), (30, 58, 40, 255))
        sh_layer.putalpha(sh_alpha)
        shadow.paste(sh_layer, (0, int(round(2.4 * sc)) * S))
        shadow = shadow.filter(ImageFilter.GaussianBlur(radius=2.5 * sc * S))

        # 3. 三层变身烟云赛璐珞上色：外层森墨实线边 -> 中层浅竹青立体内影 -> 内层暖玉白蓬松云心
        lw = max(5, int(round(1.55 * sc * S)))
        sh_mask = cloud_mask.filter(ImageFilter.MinFilter(lw * 2 + 1))

        # 云心向上微移并内缩，在每朵云瓣下沿自然留出与变身特效一致的浅竹青月牙云影！
        sh_thick = max(5, int(round(2.1 * sc * S)))
        core_eroded = sh_mask.filter(ImageFilter.MinFilter(sh_thick * 2 + 1))
        core_shifted = Image.new("L", (W, H), 0)
        core_shifted.paste(core_eroded, (0, -int(round(1.35 * sc * S))))
        # 用 ImageChops.darker 保证上移后绝不越过 sh_mask 顶边描边
        from PIL import ImageChops
        core_mask = ImageChops.darker(sh_mask, core_shifted)

        rim_layer = Image.new("RGBA", (W, H), smoke_rim + (255,))
        rim_layer.putalpha(cloud_mask)

        cel_sh_layer = Image.new("RGBA", (W, H), smoke_sh + (255,))
        cel_sh_layer.putalpha(sh_mask)

        core_layer = Image.new("RGBA", (W, H), smoke_fill + (255,))
        # 在云心左侧画变身同款双色四角灵力星徽（竹青星 + 暖金星）
        cd = ImageDraw.Draw(core_layer)
        bcx = (mx + pad_l + badge_sz * 0.48) * S
        bcy = 0.5 * (y0 + y1)

        def draw_4star(draw_obj, sx, sy, sr, fill_rgba, outline_rgba=None):
            sk = sr * 0.34
            pts = [
                (sx, sy - sr), (sx + sk, sy - sk), (sx + sr, sy), (sx + sk, sy + sk),
                (sx, sy + sr), (sx - sk, sy + sk), (sx - sr, sy), (sx - sk, sy - sk),
            ]
            draw_obj.polygon(pts, fill=fill_rgba, outline=outline_rgba)

        glow_r = badge_sz * 0.48 * S
        cd.ellipse(
            [bcx - glow_r, bcy - glow_r, bcx + glow_r, bcy + glow_r],
            fill=(248, 241, 206, 255) if kind == "balance" else (228, 244, 216, 255),
        )
        main_star_col = (242, 192, 42, 255) if kind == "balance" else (128, 198, 64, 255)
        sub_star_col = (138, 206, 70, 255) if kind == "balance" else (246, 204, 56, 255)
        draw_4star(cd, bcx - badge_sz * 0.06 * S, bcy + badge_sz * 0.04 * S, badge_sz * 0.36 * S, main_star_col)
        draw_4star(cd, bcx + badge_sz * 0.28 * S, bcy - badge_sz * 0.24 * S, badge_sz * 0.19 * S, sub_star_col)
        core_layer.putalpha(core_mask)

        # 4. 云朵外沿点缀 3 颗与变身烟雾完全同款的竹青/暖金四角星花（带细深绿描边，深浅壁纸皆醒目）
        sp_layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        spd = ImageDraw.Draw(sp_layer)
        star_spots = (
            (x0 + rad * 0.30, y0 - puff_out * S * 0.35, 3.6 * sc * S, (248, 210, 64, 250)),
            (x1 - rad * 0.22, y0 - puff_out * S * 0.28, 4.0 * sc * S, (144, 210, 74, 250)),
            (x1 + puff_out * S * 0.42, y1 - rad * 0.32, 3.1 * sc * S, (248, 210, 64, 245)),
        )
        for sx, sy, sr, scol in star_spots:
            draw_4star(spd, sx, sy, sr + 1.1 * sc * S, smoke_rim + (235,))
            draw_4star(spd, sx, sy, sr, scol)

        comp = Image.alpha_composite(shadow, fx_bg)
        comp = Image.alpha_composite(comp, rim_layer)
        comp = Image.alpha_composite(comp, cel_sh_layer)
        comp = Image.alpha_composite(comp, core_layer)
        comp = Image.alpha_composite(comp, sp_layer)
        final_img = comp.convert("RGBa").resize((cw, ch), Image.LANCZOS).convert("RGBA")

        # 5. 1x 原生分辨率绘制护眼深森墨字
        td = ImageDraw.Draw(final_img)
        tx_start = mx + pad_l + badge_sz + badge_gap
        ty_start = my_top + (bh - th) // 2
        ink = (26, 46, 34, 255)
        for i, (ln, lb) in enumerate(zip(lines, line_boxes)):
            lh = lb[3] - lb[1]
            y_off = ty_start + i * ascent_pad + (ascent_pad - lh) // 2 - lb[1]
            td.text((tx_start - lb[0], y_off), ln, font=font, fill=ink)

        tail_anchor_1x = (int(round(tip_x / S)), int(round(tip_y / S)))
        res = (final_img, (cw, ch), tail_anchor_1x)
        if len(self._bubble_img_cache) > 48:
            self._bubble_img_cache.clear()
        self._bubble_img_cache[cache_key] = res
        return res

    def _free_bubble_dib(self) -> None:
        if self._bubble_dib is None:
            return
        try:
            _, g, _, _, _ = self._bubble_win32()
            _, hbmp, mdc, _ = self._bubble_dib
            g.DeleteDC(mdc)
            g.DeleteObject(hbmp)
        except Exception:
            pass
        self._bubble_dib = None

    def _push_bubble_alpha(self, alpha_byte: int) -> None:
        """通过 UpdateLayeredWindow 以逐像素透明 + 整体 alpha 刷新气泡，无洋红锯齿边。"""
        if not self._bubble_hwnd or self._bubble_dib is None:
            return
        try:
            u, _, _, _, BLEND = self._bubble_win32()
            (cw, ch), _, mdc, _ = self._bubble_dib
            size = wintypes.SIZE(cw, ch)
            src = wintypes.POINT(0, 0)
            blend = BLEND(0, 0, max(0, min(255, int(alpha_byte))), 1)
            u.UpdateLayeredWindow(
                self._bubble_hwnd, None, None, ctypes.byref(size), mdc,
                ctypes.byref(src), 0, ctypes.byref(blend), 0x02,
            )
            self._bubble_alpha = alpha_byte
        except Exception:
            pass

    def _bubble_target_xy(self, px: int, py: int, ax: int, ay: int) -> tuple:
        """按当前展示形态的真实身高与头部边界，把气泡贴着桌宠左上角（留一点柔和间距）定位。"""
        ax_f, ay_f = (0.24, 0.12)
        if self.pet_anim is not None and hasattr(self.pet_anim, "bubble_anchor_frac"):
            try:
                ax_f, ay_f = self.pet_anim.bubble_anchor_frac()
            except Exception:
                pass
        gap_x = max(3, int(round(self.pet_size * 0.02)))
        bx = px + int(round(self.pet_size * ax_f)) - ax - gap_x
        by = py + int(round(self.pet_size * ay_f)) - ay
        return bx, by

    def _show_balance_bubble(self, text: str, stay_ms: int = 3000, kind: str = "balance") -> None:
        """罗小黑精致对话气泡：逐像素抗锯齿分层窗口，支持余额展示与发呆/工作冒泡。"""
        self._hide_balance_bubble()
        if self.pet is None:
            return
        try:
            img, (cw, ch), (ax, ay) = self._render_bubble_image(text, kind=kind)
            win = tk.Toplevel(self.root)
            win.withdraw()
            win.overrideredirect(True)
            win.attributes("-topmost", False)

            px, py, _, _ = self._pet_rect()
            bx, by = self._bubble_target_xy(px, py, ax, ay)
            ml, mt, mr, mb = self._monitor_for_point(px + self.pet_size // 2, py + self.pet_size // 2)
            bx = max(ml + 4, min(bx, mr - cw - 4))
            by = max(mt + 4, min(by, mb - ch - 4))
            win.geometry(f"{cw}x{ch}+{bx}+{by}")
            win.update_idletasks()

            hwnd = self._hwnd(win)
            u, g, BIH, BI, _ = self._bubble_win32()
            st_ex = u.GetWindowLongPtrW(hwnd, -20)
            u.SetWindowLongPtrW(hwnd, -20, st_ex | 0x00080000)  # WS_EX_LAYERED

            hdc = u.GetDC(None)
            bmi = BI()
            bmi.bmiHeader.biSize = ctypes.sizeof(BIH)
            bmi.bmiHeader.biWidth = cw
            bmi.bmiHeader.biHeight = -ch
            bmi.bmiHeader.biPlanes = 1
            bmi.bmiHeader.biBitCount = 32
            bits = ctypes.c_void_p()
            hbmp = g.CreateDIBSection(hdc, ctypes.byref(bmi), 0, ctypes.byref(bits), None, 0)
            u.ReleaseDC(None, hdc)
            if not hbmp or not bits.value:
                raise OSError("CreateDIBSection failed for bubble")
            mdc = g.CreateCompatibleDC(None)
            g.SelectObject(mdc, hbmp)
            pm = img.convert("RGBa")
            r_ch, g_ch, b_ch, a_ch = pm.split()
            from PIL import Image
            raw = Image.merge("RGBa", (b_ch, g_ch, r_ch, a_ch)).tobytes()
            ctypes.memmove(bits, raw, len(raw))

            self.balance_bubble = win
            self._bubble_size = (cw, ch)
            self._bubble_anchor = (ax, ay)
            self._bubble_kind = kind
            self._bubble_hwnd = hwnd
            self._bubble_dib = ((cw, ch), hbmp, mdc, bits)
            if self.pet_anim is not None:
                self.pet_anim.has_speech_bubble = True
                try:
                    self._bubble_vis_state = self.pet_anim.active_visual_state()
                except Exception:
                    self._bubble_vis_state = None

            win.bind("<Button-1>", lambda e: self._hide_balance_bubble())
            self._push_bubble_alpha(0)
            win.deiconify()
            if kind == "balance":
                win.lift()
            else:
                try:
                    win.lower()
                    win.lift(self.pet)
                except Exception:
                    pass
            self._bubble_stay_ms = max(1200, int(stay_ms))
            self._fade_mode = "in"
            self._fade_start = time.monotonic()
            self._fade_balance_bubble()
        except Exception:
            self._free_bubble_dib()
            log("气泡显示失败\n" + traceback.format_exc())

    def _begin_bubble_fade(self) -> None:
        self._fade_mode = "out"
        self._fade_start = time.monotonic()
        self._fade_balance_bubble()

    def _fade_balance_bubble(self) -> None:
        """按真实时间约 60fps 柔和淡入 / 淡出，并在桌宠切换形态时实时贴合最新左上角高度。"""
        win = self.balance_bubble
        if win is None:
            return
        if self.pet_anim is not None:
            try:
                cur_vis = self.pet_anim.active_visual_state()
                if cur_vis != getattr(self, "_bubble_vis_state", None):
                    self._bubble_vis_state = cur_vis
                    self._move_balance_bubble()
            except Exception:
                pass
        start = self._fade_start if self._fade_start is not None else time.monotonic()
        elapsed = time.monotonic() - start
        if self._fade_mode == "in":
            t = min(1.0, max(0.0, elapsed / 0.18))
            smooth = t * t * (3.0 - 2.0 * t)
            self._push_bubble_alpha(int(255 * smooth))
            if t < 1.0:
                self._bubble_after = self.root.after(50, self._fade_balance_bubble)
            else:
                self._bubble_after = self.root.after(
                    max(400, getattr(self, "_bubble_stay_ms", 3000) - 900),
                    self._begin_bubble_fade,
                )
            return

        t = min(1.0, max(0.0, elapsed / 0.90))
        smooth = t * t * (3.0 - 2.0 * t)
        self._push_bubble_alpha(int(255 * max(0.0, 1.0 - smooth)))
        if t < 1.0:
            self._bubble_after = self.root.after(50, self._fade_balance_bubble)
        else:
            self._bubble_after = None
            self._hide_balance_bubble()

    def _move_balance_bubble(self, px: int = None, py: int = None) -> None:
        """让气泡跟随桌宠移动，始终保持在桌宠左上角。"""
        win = self.balance_bubble
        cw, ch = self._bubble_size
        if win is None or cw <= 0 or ch <= 0:
            return
        try:
            if px is None or py is None:
                px, py, _, _ = self._pet_rect()
            ax, ay = self._bubble_anchor
            bx, by = self._bubble_target_xy(px, py, ax, ay)
            ml, mt, mr, mb = self._monitor_for_point(px + self.pet_size // 2, py + self.pet_size // 2)
            bx = max(ml + 4, min(bx, mr - cw - 4))
            by = max(mt + 4, min(by, mb - ch - 4))
            win.geometry(f"+{bx}+{by}")
        except Exception:
            pass

    def _hide_balance_bubble(self) -> None:
        self._fade_start = None
        if self._bubble_after is not None:
            try:
                self.root.after_cancel(self._bubble_after)
            except Exception:
                pass
            self._bubble_after = None
        self._free_bubble_dib()
        self._bubble_hwnd = 0
        if self.pet_anim is not None:
            self.pet_anim.has_speech_bubble = False
        if self.balance_bubble is not None:
            try:
                self.balance_bubble.destroy()
            except Exception:
                pass
            self.balance_bubble = None

    def _hide_pet(self) -> None:
        self._cancel_egg()
        if self.pet_anim is not None:
            self.pet_anim.destroy()
            self.pet_anim = None
        self._hide_balance_bubble()
        if self.pet is not None:
            try:
                self.pet.grab_release()
            except Exception:
                pass
            try:
                self.pet.destroy()
            except Exception:
                pass
        self.pet = None
        self._pet_hwnd = 0
        self.pet_photo = None
        self.pet_drag = None

    def _restore_from_pet(self) -> None:
        """点击桌宠或托盘恢复：先完成绘制再显示，避免首帧闪黑。"""
        try:
            self.root.update_idletasks()
            try:
                if self.root.state() == "iconic":
                    self.root.state("normal")
            except Exception:
                pass
            self.root.deiconify()
            self.root.update_idletasks()
            self.root.lift()
            self.root.focus_force()
            self._sync_root_rect()
            self._restore_listen_if_needed()
        except Exception:
            log("恢复主窗口失败\n" + traceback.format_exc())

    def _on_restore(self, event=None) -> None:
        """主窗口从最小化恢复：立刻同步刷新界面、窗口矩形与监听状态。"""
        if event is not None and event.widget is not self.root:
            return
        if self.root.state() == "iconic":
            return
        try:
            self.root.update_idletasks()
        except Exception:
            pass
        self._sync_root_rect()
        self.pet_exited = False
        if self.pet_anim is not None:
            self.pet_anim.set_active(False)
        if self.cfg.get("pet_enabled"):
            self.root.after(15, self._show_pet)
        else:
            self._hide_pet()
        self._sync_pet_base()
        self._restore_listen_if_needed()

    def _exit_pet(self) -> None:
        """右键菜单「退出」：本次会话先隐藏桌宠，主窗口恢复时再出现。"""
        self.pet_exited = True
        self._hide_pet()

    def _on_topmost(self) -> None:
        v = bool(self.var_top.get())
        self.root.attributes("-topmost", v)
        self.cfg["topmost"] = v
        save_config(self.cfg)

    # ------------------------------------------------------------ 选词检测
    def _ensure_mouse_listener(self, refresh: bool = False) -> None:
        """确保全局鼠标钩子存活；必要时重建，防止被系统超时摘除或挂起后划词失效。"""
        cur = getattr(self, "mouse_listener", None)
        if not refresh and cur is not None and cur.is_alive():
            return
        if cur is not None:
            try:
                cur.stop()
            except Exception:
                pass
        try:
            nl = mouse.Listener(on_click=self._on_click)
            nl.daemon = True
            nl.start()
            self.mouse_listener = nl
            self._last_hook_check = time.monotonic()
        except Exception:
            log("启动全局鼠标监听失败\n" + traceback.format_exc())

    @staticmethod
    def _hwnd_rect(hwnd: int):
        if not hwnd:
            return None
        try:
            rect = wintypes.RECT()
            if ctypes.windll.user32.GetWindowRect(hwnd, ctypes.byref(rect)):
                return (rect.left, rect.top, rect.right, rect.bottom)
        except Exception:
            pass
        return None

    def _sync_root_rect(self) -> None:
        if not self._root_hwnd:
            self._root_hwnd = self._hwnd(self.root)
        r = self._hwnd_rect(self._root_hwnd)
        if r is not None:
            self.win_rect = r

    def _point_inside(self, x, y) -> bool:
        # 直接通过缓存 HWND 查询实时矩形（纯 Win32 调用，线程安全、无 400ms 滞后）
        r_rect = self._hwnd_rect(self._root_hwnd) or self.win_rect
        l, t, r, b = r_rect
        if r - l > 0 and b - t > 0 and l - 2 <= x <= r + 2 and t - 2 <= y <= b + 2:
            return True
        if self.pet is not None and self._pet_hwnd:
            p_rect = self._hwnd_rect(self._pet_hwnd)
            if p_rect is not None:
                pl, pt, pr, pb = p_rect
                if pr - pl > 0 and pb - pt > 0 and pl <= x <= pr and pt <= y <= pb:
                    return True
        return False

    def _update_win_rect(self) -> None:
        self._sync_root_rect()
        try:
            self.root.after(400, self._update_win_rect)
        except Exception:
            pass

    def _on_click(self, x, y, button, pressed) -> None:
        try:
            if button != mouse.Button.left:
                return
            if pressed:
                self.press = (x, y, time.time())
                self.press_inside = self._point_inside(x, y)
                return
            if self.press is None:
                return
            px, py, _ = self.press
            self.press = None
            if self.press_inside or not self.listening:
                return
            now = time.time()
            moved = ((x - px) ** 2 + (y - py) ** 2) ** 0.5
            lx, ly, lt = self.last_click
            is_double = (now - lt) < 0.45 and ((x - lx) ** 2 + (y - ly) ** 2) ** 0.5 < 8
            self.last_click = (x, y, now)
            if ctrl_or_alt_down():
                return
            if not (moved >= 5 or is_double):
                return
            self._capture_seq += 1
            cap_seq = self._capture_seq
            threading.Thread(target=self._capture, args=(cap_seq,), daemon=True).start()
        except Exception:
            log("鼠标回调异常\n" + traceback.format_exc())

    def _foreground_is_self(self) -> bool:
        try:
            fg = ctypes.windll.user32.GetForegroundWindow()
            if not fg:
                return False
            own = self._root_hwnd
            if not own:
                return False
            top = ctypes.windll.user32.GetAncestor(fg, 2)
            return top == own or (bool(self._pet_hwnd) and top == self._pet_hwnd)
        except Exception:
            return False

    def _ask_grip_press(self, event):
        """按住提问框下边缘时，进入临时加高模式。"""
        w = event.widget
        try:
            near_bottom = event.y >= w.winfo_height() - 8
        except Exception:
            near_bottom = False
        if not near_bottom:
            return None
        self.ask_grip = {"y": event.y_root, "h": self.ask_h, "grab": w}
        try:
            w.grab_set()  # 拖出边缘也能持续收到移动/松开事件
        except Exception:
            pass
        return "break"

    def _ask_grip_move(self, event):
        if not self.ask_grip:
            return None
        new_h = self.ask_grip["h"] + (event.y_root - self.ask_grip["y"])
        self._set_ask_h(new_h, self.root.winfo_height(), allow_expand=True)
        return "break"

    def _ask_grip_release(self, event):
        g = self.ask_grip
        if not g:
            return None
        self.ask_grip = None
        try:
            g["grab"].grab_release()
        except Exception:
            pass
        return "break"

    def _ask_grip_cursor(self, event):
        w = event.widget
        try:
            near_bottom = event.y >= w.winfo_height() - 8
        except Exception:
            near_bottom = False
        try:
            if self.ask_grip or near_bottom:
                w.configure(cursor="sb_v_double_arrow")
            else:
                w.configure(cursor="xterm" if isinstance(w, tk.Text) else "")
        except Exception:
            pass

    def _ask_grip_leave(self, event):
        if self.ask_grip:
            return
        try:
            event.widget.configure(cursor="xterm" if isinstance(event.widget, tk.Text) else "")
        except Exception:
            pass

    def _ask_wheel(self, event):
        """提问框内容超出可视区域时，用滚轮上下查看。"""
        try:
            self.txt_sel.yview_scroll(-3 if event.delta > 0 else 3, "units")
        except Exception:
            pass
        return "break"

    def _ask_from_input(self, event=None):
        """在提问内容框里输入问题后按 Enter 直接发送。"""
        text = self.txt_sel.get("1.0", "end-1c").strip()
        if not text:
            self.status.config(text="请先划词，或在「提问内容」里输入问题")
            return "break"
        if text == self.last_text and time.time() - self.last_text_at < 3:
            return "break"
        self.last_text = text
        self.last_text_at = time.time()
        self.gen += 1
        gen = self.gen
        self.msg_q.put(("selection", gen, text))
        threading.Thread(target=self._ask, args=(text, gen), daemon=True).start()
        return "break"

    def _on_inner_select(self, event) -> None:
        """在答案区划词时，直接对选中的文字继续提问（若设置中勾选了禁止应用内检测则跳过）。"""
        if not self.listening or self.cfg.get("block_inner_select"):
            return
        try:
            text = event.widget.get("sel.first", "sel.last")
        except tk.TclError:
            return  # 只是单击或拖动滚动条，没有文字选区
        text = (text or "").replace("\r\n", "\n").replace("\r", "\n")
        text = re.sub(r"[ \t]+", " ", text)
        text = re.sub(r"\n{3,}", "\n\n", text).strip()
        if not text:
            return
        if text == self.last_text and time.time() - self.last_text_at < 3:
            return
        self.last_text = text
        self.last_text_at = time.time()
        self.gen += 1
        gen = self.gen
        self.msg_q.put(("selection", gen, text))
        threading.Thread(target=self._ask, args=(text, gen), daemon=True).start()

    def _capture(self, cap_seq: int = 0) -> None:
        try:
            time.sleep(0.08)  # 等选区稳定
            if not self.listening or (cap_seq and cap_seq != self._capture_seq):
                return
            if self._foreground_is_self():
                return
            if ctrl_or_alt_down():
                return  # 用户正按着 Ctrl/Alt（多半要复制），不抢占剪贴板
            with self._capture_lock:
                if not self.listening or (cap_seq and cap_seq != self._capture_seq):
                    return
                if self._foreground_is_self() or ctrl_or_alt_down():
                    return
                old = clip_get()
                seq0 = clipboard_seq()
                kc = keyboard.Controller()
                kc.press(keyboard.Key.ctrl)
                try:
                    kc.press("c")
                    kc.release("c")
                finally:
                    kc.release(keyboard.Key.ctrl)
                seq1 = seq0
                if seq0:
                    deadline = time.monotonic() + 0.28
                    while time.monotonic() < deadline:
                        time.sleep(0.02)
                        seq1 = clipboard_seq()
                        if seq1 != seq0:
                            break
                    if seq1 == seq0:
                        return  # Ctrl+C 没生效：不是文字选区（比如拖动了滚动条）
                else:
                    time.sleep(0.16)
                text = clip_get()
                if text == old:
                    return
                # 抓取期间若用户又复制了新内容（序号变化）或正按着 Ctrl，就保留用户剪贴板，
                # 避免把用户刚复制的文字覆盖回旧内容。
                if not (seq1 and clipboard_seq() != seq1) and not ctrl_or_alt_down():
                    clip_set(old)  # 还原用户原剪贴板
            text = text.replace("\r\n", "\n").replace("\r", "\n")
            text = re.sub(r"[ \t]+", " ", text)
            text = re.sub(r"\n{3,}", "\n\n", text).strip()
            if not text:
                return
            if text == self.last_text and time.time() - self.last_text_at < 3:
                return
            self.last_text = text
            self.last_text_at = time.time()
            self.gen += 1
            gen = self.gen
            self.msg_q.put(("selection", gen, text))
            self._ask(text, gen)
        except Exception:
            log("抓取选区异常\n" + traceback.format_exc())

    # ------------------------------------------------------------ AI 请求
    def _ask(self, text: str, gen: int) -> None:
        cfg = self.cfg
        key = (cfg.get("api_key") or "").strip()
        if not key:
            self.msg_q.put(
                (
                    "error",
                    gen,
                    "还没有配置 API Key。\n点右上角「设置」，填入 DeepSeek / 通义 / 智谱等任意 OpenAI 兼容接口的 Key，保存后重新选词即可。",
                )
            )
            return

        base = (cfg.get("base_url") or "").strip().rstrip("/")
        if not base:
            self.msg_q.put(("error", gen, "还没有配置接口地址。\n点右上角「设置」，选择服务商或手动填写 OpenAI 兼容接口地址。"))
            return
        # 允许直接粘贴完整接口地址，也允许只填到 /v1
        url = base if base.endswith("/chat/completions") else base + "/chat/completions"
        limit = int(cfg.get("max_chars") or 2000)
        cut = text if len(text) <= limit else text[:limit] + "…"
        # 检索文档中最相关的片段，让回答优先依据文档内容
        self._refresh_doc_if_needed()
        doc_chunks, doc_names, doc_relevant = self._pick_doc_chunks(text)
        with self.doc_lock:
            docs_loaded = bool(self.docs)

        # 联网搜索：仅 DeepSeek 官方接口支持 deepseek_web_search 服务端工具
        web = bool(cfg.get("web_search")) and "api.deepseek.com" in base
        # 已加载文档但检索不到相关内容时，自动联网搜索兜底
        auto_web = docs_loaded and not doc_relevant and "api.deepseek.com" in base
        if auto_web:
            web = True
            doc_chunks = []  # 文档未命中时不附送无关片段，直接按问题联网搜索

        now = datetime.now()
        week = "星期" + "一二三四五六日"[now.weekday()]

        def build_payload(chunks):
            user_content = (
                "用户的问题或选中的文字：\n" if web else "选中文本：\n"
            ) + cut + "\n\n"
            if chunks:
                if len(doc_names) <= 1:
                    doc_desc = f"参考文档《{doc_names[0] if doc_names else '参考文档'}》"
                else:
                    listed = "、".join(f"《{n}》" for n in doc_names[:6])
                    if len(doc_names) > 6:
                        listed += f" 等 {len(doc_names)} 份文档"
                    doc_desc = f"参考文档（{listed}）"
                user_content += (
                    f"{doc_desc}中的相关片段（按原文顺序）：\n<<<\n"
                    + "\n\n……\n\n".join(chunks)
                    + "\n>>>\n\n"
                    "请优先依据上面的文档片段解释选中文本；"
                    + (
                        "如果文档片段没有覆盖相关内容，请使用联网搜索查找相关资料后再回答。\n\n"
                        if web
                        else "如果文档片段没有覆盖相关内容，可以用通用知识补充，但要说明“文档中未涉及”。\n\n"
                    )
                )
            user_content += (
                "请直接回答；若这段文字本身需要解释，就解释它。"
                if web
                else "请解释这段内容。"
            )

            system_prompt = cfg.get("system_prompt") or DEFAULT_CONFIG["system_prompt"]
            if web:
                system_prompt += (
                    f"\n\n已开启联网搜索。当前本机时间：{now:%Y-%m-%d %H:%M:%S}（{week}，北京时间）。"
                    "涉及时间或实时信息时，以此时间为准，搜索结果的发布时间只用于判断信息新旧；"
                    "如果用户是在提问，请直接回答，不要只解释问题本身。"
                )
            messages = [{"role": "system", "content": system_prompt}]
            if web:
                # DeepSeek 用户元信息标记：让模型知道今天的日期与所在地
                messages.append(
                    {
                        "role": "latest_reminder",
                        "content": f"{now:%Y-%m-%d},{week},中国,Web,中文",
                    }
                )
            messages.append({"role": "user", "content": user_content})
            payload = {
                "model": cfg.get("model") or "deepseek-flash",
                "messages": messages,
                "stream": True,
                "temperature": 0.3,
            }
            # DeepSeek 新模型默认开启思考模式；未加载文档时划词解释求快，显式关闭；
            # 加载文档后开启深度思考，让回答更充分（耗时与 token 消耗会相应增加）
            if "api.deepseek.com" in base:
                payload["thinking"] = {
                    "type": "enabled" if docs_loaded else "disabled"
                }
            if web:
                payload["tools"] = [{"type": "deepseek_web_search"}]
            return payload

        headers = {
            "Authorization": "Bearer " + key,
            "Content-Type": "application/json",
            "Accept": "text/event-stream",
        }
        started = time.time()
        attempts = 0
        chunks = doc_chunks
        while True:
            payload = build_payload(chunks)
            if chunks:
                suffix = " · 深度思考中" if docs_loaded and "api.deepseek.com" in base else ""
                self.msg_q.put(
                    ("status", gen, f"识别 {len(text)} 字 · 引用文档 {len(chunks)} 段{suffix}")
                )
            elif auto_web:
                self.msg_q.put(
                    ("status", gen, f"识别 {len(text)} 字 · 文档未命中，联网搜索中")
                )
            buf = []
            try:
                with requests.post(
                    url, headers=headers, json=payload, stream=True, timeout=(10, 120)
                ) as r:
                    if r.status_code != 200:
                        detail = r.text[:300].replace("\n", " ")
                        if (
                            r.status_code == 400
                            and chunks
                            and attempts < 2
                            and context_too_long(r.text)
                        ):
                            chunks = shrink_doc_chunks(chunks)
                            attempts += 1
                            reduced = sum(len(c) for c in chunks)
                            self.msg_q.put(
                                ("status", gen, f"上下文过长，文档已缩减至 {reduced} 字后重试…")
                            )
                            continue
                        self.msg_q.put(
                            ("error", gen, f"请求失败 HTTP {r.status_code}\n{detail}")
                        )
                        return
                    r.encoding = "utf-8"
                    ctype = (r.headers.get("Content-Type") or "").lower()
                    if "text/event-stream" not in ctype:
                        # 兼容不支持流式的服务商：按普通 JSON 响应解析
                        try:
                            obj = r.json()
                            msg = (obj.get("choices") or [{}])[0].get("message") or {}
                            piece = msg.get("content") or ""
                            if isinstance(piece, list):
                                piece = "".join(
                                    p.get("text", "") for p in piece if isinstance(p, dict)
                                )
                        except Exception:
                            piece = ""
                        if not piece:
                            self.msg_q.put(("error", gen, "接口返回了无法识别的响应格式。"))
                            return
                        buf.append(piece)
                        self.msg_q.put(("delta", gen, piece))
                    else:
                        for raw in r.iter_lines(decode_unicode=True):
                            if self.gen != gen:
                                return
                            if not raw or not raw.startswith("data:"):
                                continue
                            data = raw[5:].strip()
                            if data == "[DONE]":
                                break
                            try:
                                obj = json.loads(data)
                            except Exception:
                                continue
                            if isinstance(obj, dict) and obj.get("error"):
                                err = obj["error"]
                                msg = err.get("message") if isinstance(err, dict) else err
                                self.msg_q.put(("error", gen, f"接口返回错误：{msg}"))
                                return
                            try:
                                delta = obj["choices"][0].get("delta") or {}
                                piece = delta.get("content") or ""
                            except Exception:
                                continue
                            if isinstance(piece, list):
                                piece = "".join(
                                    p.get("text", "") for p in piece if isinstance(p, dict)
                                )
                            if piece:
                                buf.append(piece)
                                self.msg_q.put(("delta", gen, piece))
                if self.gen != gen:
                    return
                if not buf:
                    self.msg_q.put(
                        ("error", gen, "接口没有返回内容，请检查模型名与接口地址是否匹配。")
                    )
                    return
                cost = time.time() - started
                self.msg_q.put(("done", gen, "".join(buf)))
                retry_note = (
                    f" · 文档已自动缩减至 {sum(len(c) for c in chunks)} 字"
                    if attempts
                    else ""
                )
                self.msg_q.put(
                    ("status", gen, f"完成 · {cost:.1f}s{retry_note}")
                )
                return
            except requests.exceptions.Timeout:
                self.msg_q.put(("error", gen, "请求超时，请检查网络或接口地址。"))
                return
            except Exception as e:
                self.msg_q.put(("error", gen, f"网络错误：{e}"))
                return

    # ------------------------------------------------------------ UI 更新
    def _pump(self) -> None:
        delta_buf = []
        try:
            while True:
                kind, gen, data = self.msg_q.get_nowait()
                if kind == "delta":
                    if gen == self.gen and data:
                        delta_buf.append(data)
                    continue
                if delta_buf:
                    self._append_answer("".join(delta_buf))
                    delta_buf.clear()
                if kind == "pet_ready":
                    if self.cfg.get("pet_enabled") and not self.pet_exited and self.pet is None:
                        self._show_pet()
                elif kind == "doc":
                    self._on_doc_loaded(data, gen)
                elif kind == "doc_error":
                    self._on_doc_error(data, gen)
                elif kind == "toggle":
                    self.toggle_listen()
                elif kind == "selection" and gen == self.gen:
                    self._show_selection(data)
                elif kind == "done" and gen == self.gen:
                    self._render_answer(data)
                elif kind == "error" and gen == self.gen:
                    self._show_error(data)
                elif kind == "status" and gen == self.gen:
                    self.lbl_meta.config(text=data)
                elif kind == "balance":
                    self._finish_balance(data)
                elif kind == "tray":
                    if data == "show":
                        self._restore_from_pet()
                    elif data == "quit":
                        self.quit_app()
        except queue.Empty:
            pass
        except Exception:
            log("界面刷新异常\n" + traceback.format_exc())
        if delta_buf:
            try:
                self._append_answer("".join(delta_buf))
            except Exception:
                pass
        if self.listening:
            now_m = time.monotonic()
            if now_m - self._last_hook_check >= 2.0:
                self._last_hook_check = now_m
                self._ensure_mouse_listener(refresh=False)
        self._tick_martial_bubble()
        try:
            self.root.after(40, self._pump)
        except Exception:
            pass

    def _show_selection(self, text: str) -> None:
        self.current_question = text
        self.txt_sel.delete("1.0", "end")
        self.txt_sel.insert("1.0", text[:800] + ("…" if len(text) > 800 else ""))
        self.txt_sel.see("1.0")
        self.answer_text = ""
        self.txt_ans.configure(state="normal")
        self.txt_ans.delete("1.0", "end")
        self.txt_ans.configure(state="disabled")
        self.txt_ans.yview_moveto(0.0)
        self.lbl_meta.config(text=f"识别 {len(text)} 字 · 生成中…")
        self.status.config(text="已识别选中文字，正在请求解答…")
        # 切换桌宠进入认真工作状态（保持正面端正举放大镜细看，不突兀侧身；若处于受惊小猫态则演 1 秒兽→人变身）
        if self.pet_anim is not None:
            self.pet_anim.set_working(True, style="observe")
            self._show_pet_talk(random.choice(self.QA_START_CORPUS), stay_ms=2300, cooldown=8.0)

    def _append_answer(self, piece: str) -> None:
        self.answer_text += piece
        self.txt_ans.configure(state="normal")
        self.txt_ans.insert("end", piece)
        self.txt_ans.configure(state="disabled")
        # 生成过程中不自动滚动到底部，始终保持用户当前视角（默认从顶部开始阅读）

    def _render_answer(self, full: str) -> None:
        if not full.strip():
            if self.pet_anim is not None:
                self.pet_anim.set_working(False)
            return
        self.answer_text = full
        self.txt_ans.configure(state="normal")
        self.txt_ans.delete("1.0", "end")
        for line in full.split("\n"):
            self._insert_md_line(line)
        self.txt_ans.configure(state="disabled")
        # 生成结束后锁定回到最顶部，方便从头开始阅读
        self.txt_ans.see("1.0")
        self.txt_ans.yview_moveto(0.0)
        self._add_history(self.current_question, full)
        self.status.config(text="解答完成 · 可复制或继续选词")
        if self.pet_anim is not None:
            self.pet_anim.set_working(False)
            self.pet_anim.trigger_happy(1.15)
            self._show_pet_talk(random.choice(self.QA_DONE_CORPUS), stay_ms=2500, cooldown=5.0)

    # ------------------------------------------------------------ 历史问答
    def _load_history(self) -> list:
        try:
            if HISTORY_PATH.exists():
                data = json.loads(HISTORY_PATH.read_text(encoding="utf-8"))
                if isinstance(data, list):
                    items = [x for x in data if isinstance(x, dict) and x.get("q")]
                    return items[-HISTORY_MAX:]
        except Exception:
            log("读取历史记录失败\n" + traceback.format_exc())
        return []

    def _save_history(self) -> None:
        try:
            HISTORY_PATH.write_text(
                json.dumps(self.history[-HISTORY_MAX:], ensure_ascii=False, indent=1),
                encoding="utf-8",
            )
        except Exception:
            log("保存历史记录失败\n" + traceback.format_exc())

    def _add_history(self, question: str, answer: str) -> None:
        q = (question or "").strip()
        a = (answer or "").strip()
        if not q or not a:
            return
        with self.doc_lock:
            doc_names = [d["name"] for d in self.docs]
        if not doc_names:
            doc_label = ""
        elif len(doc_names) <= 3:
            doc_label = "、".join(doc_names)
        else:
            doc_label = f"{doc_names[0]} 等 {len(doc_names)} 个文档"
        self.history.append(
            {
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "q": q,
                "a": a,
                "doc": doc_label,
            }
        )
        self.history = self.history[-HISTORY_MAX:]
        self._save_history()

    def _build_subwin_glass_header(self, win, title: str, right_btn_specs=()):
        """为子窗口（设置 / 历史问答）构建与主界面完全一致的一体式无接缝液态玻璃顶栏。
        right_btn_specs: 从右到左排列的 [(text, cmd, primary), ...] 列表，返回对应按钮列表。"""
        head_main_h = int(42 * self.ui)
        fade_h = max(15, int(15 * self.ui))
        total_h = head_main_h + fade_h
        cv = tk.Canvas(win, height=total_h, bg=HEADER_L, bd=0, highlightthickness=0)
        cv.pack(fill="x")
        self._attach_glass_crop(cv)

        btns = []
        win_ids = []
        for b_txt, b_cmd, is_pri in right_btn_specs:
            b = self._mkbtn(cv, b_txt, b_cmd, primary=is_pri, font_size=9, in_header=not is_pri)
            wid = cv.create_window(0, 0, window=b, anchor="nw")
            btns.append(b)
            win_ids.append(wid)

        st = {"size": None, "photo": None}

        def layout(_e=None):
            w = cv.winfo_width()
            h = total_h
            if w < 40:
                return
            if st["size"] != (w, h):
                st["size"] = (w, h)
                try:
                    import numpy as np
                    from PIL import Image, ImageTk

                    hr = self._hex_rgb(HEADER_L)
                    bg_c = self._hex_rgb(BG)
                    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
                    xn = xx / max(1.0, float(w - 1))
                    arr = np.zeros((h, w, 3), dtype=np.float32)
                    top_m = yy < head_main_h
                    yt = np.clip(yy / max(1.0, float(head_main_h - 1)), 0.0, 1.0)
                    sheen = ((1.0 - yt) ** 2.0) * 0.34 + np.exp(-((xn * 0.7 + yt * 0.5 - 0.28) / 0.32) ** 2) * 0.16
                    for c in range(3):
                        arr[:, :, c] = hr[c] + (255.0 - hr[c]) * sheen

                    yf = np.clip((yy - head_main_h) / max(1.0, float(fade_h - 1)), 0.0, 1.0)
                    wave_u = np.clip(yf + np.sin(yf * math.pi) * np.sin(xn * 2.0 * math.pi + 0.4) * 0.055, 0.0, 1.0)
                    t_s = wave_u * wave_u * wave_u * (wave_u * (6.0 * wave_u - 15.0) + 10.0)
                    lip = np.exp(-((yf - 0.14) / 0.16) ** 2) * (0.48 * (0.65 + 0.35 * np.sin(math.pi * xn)))
                    for c in range(3):
                        f_col = hr[c] + (bg_c[c] - hr[c]) * t_s
                        f_col = f_col + (255.0 - f_col) * lip
                        arr[:, :, c] = np.where(top_m, arr[:, :, c], f_col)

                    pil_im = Image.fromarray(np.clip(arr + 0.5, 0, 255).astype(np.uint8), "RGB")
                    cv._glass_pil = pil_im
                    st["photo"] = ImageTk.PhotoImage(pil_im)
                    cv.delete("shbg")
                    cv.create_image(0, 0, image=st["photo"], anchor="nw", tags="shbg")
                    cv.tag_lower("shbg")
                except Exception:
                    pass

            cv.delete("stitle")
            cy = head_main_h // 2
            bx = int(16 * self.ui)
            cv.create_rectangle(bx, cy - int(7 * self.ui), bx + 3, cy + int(7 * self.ui), fill=GOLD_STAR, outline="", tags="stitle")
            cv.create_text(bx + int(11 * self.ui), cy, text=title, fill=HEADER_FG, font=(FONT, 11, "bold"), anchor="w", tags="stitle")

            cur_x = w - int(14 * self.ui)
            for b, wid in zip(btns, win_ids):
                bw_i, bh_i = int(b.cget("width")), int(b.cget("height"))
                cur_x -= bw_i
                by_i = (head_main_h - bh_i) // 2
                cv.coords(wid, cur_x, by_i)
                cv._child_coords[b] = (cur_x, by_i)
                b._force_redraw()
                cur_x -= int(7 * self.ui)

        cv.bind("<Configure>", layout)
        return cv, btns

    def _build_subwin_glass_footer(self, win, left_text: str = "", right_btn_specs=()):
        """为子窗口（设置 / 历史问答）构建与主界面完全一致的一体式无接缝液态玻璃底栏。
        返回 (tip_proxy_or_None, btns_list)。"""
        import tkinter.font as tkfont

        fnt = tkfont.Font(family=FONT, size=8)
        top_fade = max(9, int(9 * self.ui))
        if right_btn_specs:
            probe = self._mkbtn(win, right_btn_specs[0][0], None, primary=right_btn_specs[0][2])
            bh_ref = int(probe.cget("height"))
            probe.destroy()
            foot_h = top_fade + bh_ref + int(13 * self.ui)
        else:
            foot_h = top_fade + int(28 * self.ui)

        cv = tk.Canvas(win, height=foot_h, bg=FOOT_BG, bd=0, highlightthickness=0)
        cv.pack(fill="x", side="bottom")
        self._attach_glass_crop(cv)

        btns = []
        win_ids = []
        for b_txt, b_cmd, is_pri in right_btn_specs:
            b = self._mkbtn(cv, b_txt, b_cmd, primary=is_pri)
            wid = cv.create_window(0, 0, window=b, anchor="nw")
            btns.append(b)
            win_ids.append(wid)

        tip_proxy = None
        if left_text:
            cy = top_fade + (foot_h - top_fade) // 2 - 1
            cv.create_text(int(16 * self.ui), cy, text="●", fill=SKY, font=fnt, anchor="w")
            tid = cv.create_text(int(30 * self.ui), cy, text=left_text, fill=TEXT_SOFT, font=fnt, anchor="w")

            class _TipProxy:
                def config(_s, **kw):
                    if "text" in kw:
                        cv.itemconfigure(tid, text=str(kw["text"]))
                    if "fg" in kw:
                        cv.itemconfigure(tid, fill=kw["fg"])
                configure = config

            tip_proxy = _TipProxy()

        st = {"size": None, "photo": None}

        def layout(_e=None):
            w = cv.winfo_width()
            h = foot_h
            if w < 40:
                return
            if st["size"] != (w, h):
                st["size"] = (w, h)
                try:
                    import numpy as np
                    from PIL import Image, ImageTk

                    bg_c = self._hex_rgb(BG)
                    fb_c = self._hex_rgb(FOOT_BG)
                    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
                    xn = xx / max(1.0, float(w - 1))
                    arr = np.zeros((h, w, 3), dtype=np.float32)
                    top_band = yy < top_fade
                    ut = np.clip(yy / max(1.0, float(top_fade - 1)), 0.0, 1.0)
                    ts = ut * ut * (3.0 - 2.0 * ut)
                    ub = np.clip((yy - top_fade) / max(1.0, float(h - top_fade - 1)), 0.0, 1.0)
                    deck_sheen = ((1.0 - ub) ** 1.8) * 0.56 + ((np.clip((ub - 0.72) / 0.28, 0.0, 1.0)) ** 1.4) * 0.22
                    lip = np.exp(-((yy - top_fade) / max(1.2, 1.5 * self.ui)) ** 2) * (0.78 * (0.6 + 0.4 * np.sin(math.pi * xn)))
                    for c in range(3):
                        top_col = bg_c[c] + (fb_c[c] * 0.96 - bg_c[c]) * ts
                        bot_col = fb_c[c] + (255.0 - fb_c[c]) * deck_sheen
                        val = np.where(top_band, top_col, bot_col)
                        arr[:, :, c] = val + (255.0 - val) * lip

                    pil_im = Image.fromarray(np.clip(arr + 0.5, 0, 255).astype(np.uint8), "RGB")
                    cv._glass_pil = pil_im
                    st["photo"] = ImageTk.PhotoImage(pil_im)
                    cv.delete("sfbg")
                    cv.create_image(0, 0, image=st["photo"], anchor="nw", tags="sfbg")
                    cv.tag_lower("sfbg")
                except Exception:
                    pass

            cur_x = w - int(16 * self.ui)
            for b, wid in zip(btns, win_ids):
                bw_i, bh_i = int(b.cget("width")), int(b.cget("height"))
                cur_x -= bw_i
                by_i = top_fade + (h - top_fade - bh_i) // 2
                cv.coords(wid, cur_x, by_i)
                cv._child_coords[b] = (cur_x, by_i)
                b._force_redraw()
                cur_x -= int(8 * self.ui)

        cv.bind("<Configure>", layout)
        return tip_proxy, btns

    def open_history(self) -> None:
        """历史问答窗口：查看历史 Q&A，并可导出为 Markdown。"""
        if self.history_win is not None and self.history_win.winfo_exists():
            self.history_win.lift()
            self.history_win.focus_force()
            return

        win = tk.Toplevel(self.root)
        win.withdraw()  # 先隐藏，等内容与尺寸就绪后再显示，避免开场闪黑框
        self.history_win = win
        win.title("历史问答")
        win.configure(bg=BG)
        win.transient(self.root)
        self._apply_icon(win)
        win.minsize(480, 380)
        try:
            win.attributes("-alpha", 0.97)
        except Exception:
            pass

        def on_close() -> None:
            self.history_win = None
            win.destroy()

        win.protocol("WM_DELETE_WINDOW", on_close)

        # 顶栏：与主界面完全一致的一体式无接缝液态玻璃顶舱 + 无缝液态玻璃胶囊按钮
        _, h_btns = self._build_subwin_glass_header(
            win, "历史问答",
            right_btn_specs=(("关闭", on_close, False), ("导出", None, True)),
        )
        btn_export = h_btns[1]
        win.after(150, lambda: self._titlebar(win))

        body = tk.Frame(win, bg=BG)
        body.pack(fill="both", expand=True, padx=12, pady=(2, 0))
        inner, _ = self._card(body, BG, fill="both", expand=True)
        txt = tk.Text(
            inner,
            width=1,
            height=13,
            bg=CARD,
            fg=FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=(FONT, 9),
            wrap="word",
            padx=10,
            pady=8,
            spacing1=2,
            spacing3=3,
            selectbackground=SEL,
            selectforeground=FG,
            inactiveselectbackground=SEL,
        )
        sb = ttk.Scrollbar(
            inner,
            orient="vertical",
            command=txt.yview,
            style="Xiaohei.Vertical.TScrollbar",
        )
        txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y", padx=(2, 5), pady=6)
        txt.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=4)
        txt.tag_configure("t", foreground=SUB, font=(FONT, 8))
        txt.tag_configure("q", foreground=SKY, font=(FONT, 10, "bold"), spacing1=8)
        txt.tag_configure("a", foreground=FG, font=(FONT, 9))
        txt.tag_configure("sep", foreground=BORDER)

        if not self.history:
            txt.insert(
                "end",
                "还没有历史记录。\n\n划词或输入问题并得到解答后，记录会自动保存在这里。",
                "t",
            )
        else:
            for item in reversed(self.history):
                t = str(item.get("time", ""))
                q = str(item.get("q", "")).strip()
                a = str(item.get("a", "")).strip()
                doc = str(item.get("doc", "") or "")
                txt.insert("end", t + (f" · 参考：{doc}" if doc else "") + "\n", "t")
                if len(q) > 240:
                    q = q[:240] + "…"
                if len(a) > 1200:
                    a = a[:1200] + "…"
                txt.insert("end", "问题：" + q + "\n", "q")
                txt.insert("end", "回答：\n" + a + "\n", "a")
                txt.insert("end", "—" * 40 + "\n\n", "sep")
        txt.configure(state="disabled")
        txt.see("1.0")

        tip, _ = self._build_subwin_glass_footer(
            win,
            left_text=f"共 {len(self.history)} 条记录 · 支持导出为 Markdown / Word / TXT",
        )
        btn_export.configure(command=lambda: self.export_history(win, tip))

        win.update_idletasks()
        px, py = self.root.winfo_rootx(), self.root.winfo_rooty()
        pw, ph = self.root.winfo_width(), self.root.winfo_height()
        ml, mt, mr, mb = self._monitor_for_point(px + pw // 2, py + ph // 2)
        w = min(640, mr - ml - 80)
        h = min(max(win.winfo_reqheight(), 520), mb - mt - 100)
        x = max(ml + 20, min(px + (pw - w) // 2, mr - w - 20))
        y = max(mt + 20, min(py + (ph - h) // 2, mb - h - 60))
        win.geometry(f"{w}x{h}+{x}+{y}")
        win.update()  # 先把内容绘制完成再显示，避免首帧深色底一闪
        win.deiconify()
        win.lift()

    def export_history(self, parent, tip_label) -> None:
        if not self.history:
            tip_label.config(text="还没有历史记录，无法导出")
            return
        default = f"划词问答历史_{datetime.now():%Y%m%d_%H%M}.md"
        path = filedialog.asksaveasfilename(
            parent=parent,
            title="导出历史记录",
            defaultextension=".md",
            initialfile=default,
            filetypes=[
                ("Markdown 文档", "*.md"),
                ("Word 文档", "*.docx"),
                ("文本文件", "*.txt"),
            ],
        )
        if not path:
            return
        try:
            out = Path(path)
            if out.suffix.lower() == ".docx":
                self._export_docx(out)
            else:
                out.write_text(self._history_markdown(), encoding="utf-8")
            tip_label.config(text=f"已导出：{out.name}")
            self.status.config(text="历史记录已导出")
        except Exception as exc:
            tip_label.config(text=f"导出失败：{exc}")
            log("导出历史记录失败\n" + traceback.format_exc())

    def _export_docx(self, path: Path) -> None:
        """把历史问答导出为 Word 文档。"""
        from docx import Document
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor

        doc = Document()
        normal = doc.styles["Normal"]
        normal.font.name = "Microsoft YaHei"
        normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        normal.font.size = Pt(10.5)

        def cn(run) -> None:
            run.font.name = "Microsoft YaHei"
            run._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")

        def gray(p, size=9):
            for run in p.runs:
                cn(run)
                run.font.size = Pt(size)
                run.font.color.rgb = RGBColor(0x5B, 0x7B, 0xA6)

        p = doc.add_paragraph()
        r = p.add_run("划词问答历史记录")
        cn(r)
        r.bold = True
        r.font.size = Pt(18)
        r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x63)

        p = doc.add_paragraph()
        p.add_run(f"导出时间：{datetime.now():%Y-%m-%d %H:%M:%S}")
        gray(p)

        for i, item in enumerate(reversed(self.history), 1):
            p = doc.add_paragraph()
            r = p.add_run(f"{i}. {item.get('time', '')}")
            cn(r)
            r.bold = True
            r.font.size = Pt(11)
            r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x63)

            doc_name = str(item.get("doc", "") or "")
            if doc_name:
                p = doc.add_paragraph()
                p.add_run(f"参考文档：{doc_name}")
                gray(p)

            p = doc.add_paragraph()
            r = p.add_run("问题：")
            cn(r)
            r.bold = True
            r2 = p.add_run(str(item.get("q", "")).strip())
            cn(r2)

            p = doc.add_paragraph()
            r = p.add_run("回答：")
            cn(r)
            r.bold = True
            for line in str(item.get("a", "")).split("\n"):
                if line.strip().startswith("```"):
                    continue
                para = doc.add_paragraph(line.rstrip())
                for run in para.runs:
                    cn(run)

        doc.save(str(path))

    def _history_markdown(self) -> str:
        lines = [
            "# 划词问答历史记录",
            "",
            f"导出时间：{datetime.now():%Y-%m-%d %H:%M:%S}",
            "",
        ]
        for i, item in enumerate(reversed(self.history), 1):
            lines.append(f"## {i}. {item.get('time', '')}")
            lines.append("")
            doc = str(item.get("doc", "") or "")
            if doc:
                lines.append(f"参考文档：{doc}")
                lines.append("")
            lines.append("**问题：**")
            lines.append("")
            lines.append(str(item.get("q", "")).strip())
            lines.append("")
            lines.append("**回答：**")
            lines.append("")
            lines.append(str(item.get("a", "")).strip())
            lines.append("")
            lines.append("---")
            lines.append("")
        return "\n".join(lines)

    def _insert_md_line(self, line: str) -> None:
        s = line.rstrip()
        if s.strip().startswith("```"):
            return
        m = re.match(r"^#{1,4}\s+(.*)$", s)
        if m:
            self._insert_inline(m.group(1), ("h",))
            self.txt_ans.insert("end", "\n")
            return
        if s.startswith(("- ", "* ")):
            self._insert_inline("• " + s[2:], ("li",))
            self.txt_ans.insert("end", "\n")
            return
        if s.startswith(">"):
            self._insert_inline(s.lstrip("> ").strip(), ("quote",))
            self.txt_ans.insert("end", "\n")
            return
        self._insert_inline(s, ())
        self.txt_ans.insert("end", "\n")

    def _insert_inline(self, s: str, base: tuple) -> None:
        pattern = re.compile(r"(\*\*.+?\*\*|`[^`]+`)")
        pos = 0
        for m in pattern.finditer(s):
            if m.start() > pos:
                self.txt_ans.insert("end", s[pos : m.start()], base)
            seg = m.group(0)
            if seg.startswith("**"):
                self.txt_ans.insert("end", seg[2:-2], base + ("b",))
            else:
                self.txt_ans.insert("end", seg[1:-1], base + ("code",))
            pos = m.end()
        if pos < len(s):
            self.txt_ans.insert("end", s[pos:], base)

    def _show_error(self, msg: str) -> None:
        self.answer_text = msg
        self.txt_ans.configure(state="normal")
        self.txt_ans.delete("1.0", "end")
        self.txt_ans.insert("1.0", msg)
        self.txt_ans.configure(state="disabled")
        self.txt_ans.see("1.0")
        self.txt_ans.yview_moveto(0.0)
        self.lbl_meta.config(text="出错")
        self.status.config(text="请求失败，详见窗口内提示")
        if self.pet_anim is not None:
            self.pet_anim.set_working(False)
            self.pet_anim.trigger("startle", hold=2.0)

    def copy_answer(self) -> None:
        if self.answer_text.strip():
            clip_set(self.answer_text)
            self.status.config(text="已复制回答到剪贴板")

    def clear_answer(self) -> None:
        self.answer_text = ""
        self.txt_ans.configure(state="normal")
        self.txt_ans.delete("1.0", "end")
        self.txt_ans.configure(state="disabled")
        self.lbl_meta.config(text="")
        self.status.config(text="已清空")

    # ------------------------------------------------------------ 设置
    def open_settings(self) -> None:
        win = tk.Toplevel(self.root)
        win.withdraw()  # 先隐藏，等内容与尺寸就绪后再显示，避免开场闪黑框
        win.title("设置")
        win.configure(bg=BG)
        win.transient(self.root)
        win.resizable(False, False)
        self._apply_icon(win)
        try:
            win.attributes("-alpha", 0.97)
        except Exception:
            pass

        # 设置窗口顶栏：与主界面完全一致的一体式无接缝液态玻璃顶舱
        self._build_subwin_glass_header(win, "设置")
        win.after(150, lambda: self._titlebar(win))

        s_body = tk.Frame(win, bg=BG)
        s_body.pack(fill="both", expand=True, padx=14, pady=(0, 4))

        # 卡片 1：模型接口与提示词设置（与主界面一致的雾面磨砂阅读底）
        api_hd = tk.Frame(s_body, bg=BG)
        api_hd.pack(fill="x")
        self._section_label(api_hd, "模型与接口设置", bar_color=SKY)
        c_api, _ = self._card(s_body, BG, pad=8, radius=14, fill_color=CARD, glass=False, fill="x", pady=(3, 8))

        def field(label, value, show=None):
            tk.Label(c_api, text=label, fg=TEXT_SOFT, bg=CARD, font=(FONT, 9)).pack(
                anchor="w", padx=2, pady=(5, 2)
            )
            box, set_ol = self._card(c_api, CARD, pad=3, radius=11, fill_color=GLASS, glass=False, fill="x", padx=1)
            e = tk.Entry(
                box,
                bg=GLASS,
                fg=FG,
                insertbackground=FG,
                relief="flat",
                bd=0,
                highlightthickness=0,
                font=(FONT, 9),
                show=show,
            )
            e.pack(fill="x", padx=4, ipady=2)
            e.insert(0, value or "")
            e.bind("<FocusIn>", lambda _ev: set_ol(ACCENT))
            e.bind("<FocusOut>", lambda _ev: set_ol(BORDER))
            return e

        tk.Label(c_api, text="服务商（选择后自动填入地址与模型）", fg=TEXT_SOFT, bg=CARD, font=(FONT, 9)).pack(
            anchor="w", padx=2, pady=(2, 3)
        )
        v_prov = tk.StringVar(value=provider_of(self.cfg.get("base_url", "")))
        combo_prov = ttk.Combobox(
            c_api,
            textvariable=v_prov,
            values=list(PROVIDERS) + ["自定义"],
            state="readonly",
            font=(FONT, 9),
            style="Xiaohei.TCombobox",
        )
        combo_prov.pack(anchor="w", padx=2)

        e_url = field("接口地址（OpenAI 兼容，通常以 /v1 结尾）", self.cfg.get("base_url", ""))
        e_model = field("模型名", self.cfg.get("model", ""))
        e_key = field("API Key", self.cfg.get("api_key", ""), show="•")

        def on_provider(*_):
            name = v_prov.get()
            if name in PROVIDERS:
                base, model = PROVIDERS[name]
                e_url.delete(0, "end")
                e_url.insert(0, base)
                e_model.delete(0, "end")
                e_model.insert(0, model)

        combo_prov.bind("<<ComboboxSelected>>", on_provider)

        tk.Label(c_api, text="提示词（决定回答风格）", fg=TEXT_SOFT, bg=CARD, font=(FONT, 9)).pack(
            anchor="w", padx=2, pady=(5, 2)
        )
        p_box, set_p_ol = self._card(c_api, CARD, pad=3, radius=11, fill_color=GLASS, glass=False, fill="x", padx=1, pady=(0, 2))
        t_prompt = tk.Text(
            p_box,
            height=3,
            width=1,  # 宽度交给窗口自适应，避免把设置窗口撑得过宽
            bg=GLASS,
            fg=FG,
            insertbackground=FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=(FONT, 9),
            wrap="word",
            padx=5,
            pady=3,
        )
        t_prompt.pack(fill="x")
        t_prompt.insert("1.0", self.cfg.get("system_prompt", ""))
        t_prompt.bind("<FocusIn>", lambda _ev: set_p_ol(ACCENT))
        t_prompt.bind("<FocusOut>", lambda _ev: set_p_ol(BORDER))

        # 卡片 2：文档上下文与桌宠偏好
        pref_hd = tk.Frame(s_body, bg=BG)
        pref_hd.pack(fill="x")
        self._section_label(pref_hd, "阅读与桌宠偏好", bar_color=GOLD)
        c_pref, _ = self._card(s_body, BG, pad=8, radius=14, fill_color=CARD, glass=False, fill="x", pady=(3, 4))

        row = tk.Frame(c_pref, bg=CARD)
        row.pack(fill="x", padx=2, pady=(2, 0))
        tk.Label(row, text="单次最多发送字数", fg=TEXT_SOFT, bg=CARD, font=(FONT, 9)).pack(side="left")
        max_box, set_max_ol = self._card(row, CARD, pad=3, radius=10, fill_color=GLASS, glass=False, side="right")
        e_max = tk.Entry(
            max_box,
            width=8,
            bg=GLASS,
            fg=FG,
            insertbackground=FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=(FONT, 9),
        )
        e_max.pack(padx=3, ipady=1)
        e_max.insert(0, str(self.cfg.get("max_chars", 2000)))
        e_max.bind("<FocusIn>", lambda _ev: set_max_ol(ACCENT))
        e_max.bind("<FocusOut>", lambda _ev: set_max_ol(BORDER))

        row2 = tk.Frame(c_pref, bg=CARD)
        row2.pack(fill="x", padx=2, pady=(5, 0))
        tk.Label(
            row2,
            text="每次附带的文档参考字数（0 = 不引用文档）",
            fg=TEXT_SOFT,
            bg=CARD,
            font=(FONT, 9),
        ).pack(side="left")
        doc_box, set_doc_ol = self._card(row2, CARD, pad=3, radius=10, fill_color=GLASS, glass=False, side="right")
        e_doc = tk.Entry(
            doc_box,
            width=8,
            bg=GLASS,
            fg=FG,
            insertbackground=FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=(FONT, 9),
        )
        e_doc.pack(padx=3, ipady=1)
        e_doc.insert(0, str(self.cfg.get("doc_context_chars", DOC_BUDGET)))
        e_doc.bind("<FocusIn>", lambda _ev: set_doc_ol(ACCENT))
        e_doc.bind("<FocusOut>", lambda _ev: set_doc_ol(BORDER))

        v_web = tk.BooleanVar(value=bool(self.cfg.get("web_search")))
        tk.Checkbutton(
            c_pref,
            text="联网搜索（实时信息，DeepSeek 官方接口，额外消耗 token）",
            variable=v_web,
            bg=CARD,
            fg=TEXT_SOFT,
            activebackground=CARD,
            activeforeground=FG,
            selectcolor=GLASS,
            font=(FONT, 9),
            bd=0,
            highlightthickness=0,
            wraplength=420,
            justify="left",
        ).pack(anchor="w", padx=0, pady=(7, 0))

        v_pet = tk.BooleanVar(value=bool(self.cfg.get("pet_enabled")))
        tk.Checkbutton(
            c_pref,
            text="开启罗小黑桌宠（支持外接副屏自由拖拽、右键互动、滚轮缩放）",
            variable=v_pet,
            bg=CARD,
            fg=TEXT_SOFT,
            activebackground=CARD,
            activeforeground=FG,
            selectcolor=GLASS,
            font=(FONT, 9),
            bd=0,
            highlightthickness=0,
        ).pack(anchor="w", padx=0, pady=(4, 0))

        v_block_inner = tk.BooleanVar(value=bool(self.cfg.get("block_inner_select")))
        tk.Checkbutton(
            c_pref,
            text="不允许应用界面内的文字被检测（方便自由选中复制回答）",
            variable=v_block_inner,
            bg=CARD,
            fg=TEXT_SOFT,
            activebackground=CARD,
            activeforeground=FG,
            selectcolor=GLASS,
            font=(FONT, 9),
            bd=0,
            highlightthickness=0,
        ).pack(anchor="w", padx=0, pady=(4, 0))

        # 提示栏：与主界面文档栏一致的清爽雾面磨砂提示卡
        c_tip, _ = self._card(s_body, BG, pad=8, radius=13, fill_color=GLASS, glass=False, fill="x", pady=(8, 4))
        tip_hd = tk.Frame(c_tip, bg=GLASS)
        tip_hd.pack(fill="x", padx=4, pady=(0, 3))
        tk.Label(tip_hd, text="◈ 使用小贴士", fg=SKY, bg=GLASS, font=(FONT, 8, "bold")).pack(side="left")
        tip_items = (
            "• 选择服务商可自动填入地址与模型；手动添加 DeepSeek 时，模型名请填入 deepseek-flash",
            "• 「联网搜索」目前仅适配 DeepSeek 官方接口",
            "• 文档参考字数日常建议设为 10000–30000，兼顾回答深度与 token 消耗",
        )
        for line_txt in tip_items:
            tk.Label(
                c_tip, text=line_txt, fg=SUB, bg=GLASS, font=(FONT, 8),
                justify="left", anchor="w", wraplength=476,
            ).pack(fill="x", padx=6, pady=2)

        # 底栏：与主界面完全一致的一体式无接缝液态玻璃底舱 + 液态玻璃果冻按钮
        self._build_subwin_glass_footer(
            win,
            right_btn_specs=(("保存", lambda: on_save(), True), ("取消", win.destroy, False)),
        )

        # 按内容计算宽高，确保在任意显示器与 DPI 下勾选框与「保存/取消」都不会被挤掉
        win.update_idletasks()
        px, py = self.root.winfo_rootx(), self.root.winfo_rooty()
        pw, ph = self.root.winfo_width(), self.root.winfo_height()
        ml, mt, mr, mb = self._monitor_for_point(px + pw // 2, py + ph // 2)
        w = max(532, min(win.winfo_reqwidth() + 12, mr - ml - 40))
        h = min(win.winfo_reqheight() + 4, mb - mt - 60)
        x = max(ml + 20, min(px + (pw - w) // 2, mr - w - 20))
        y = max(mt + 20, min(py + (ph - h) // 2, mb - h - 40))
        win.geometry(f"{w}x{h}+{x}+{y}")
        win.update()  # 先把内容绘制完成再显示，避免首帧深色底一闪
        win.deiconify()
        win.lift()
        win.grab_set()

        def on_save():
            self.cfg["base_url"] = e_url.get().strip()
            self.cfg["model"] = e_model.get().strip()
            self.cfg["api_key"] = e_key.get().strip()
            self.cfg["system_prompt"] = t_prompt.get("1.0", "end").strip()
            try:
                self.cfg["max_chars"] = max(100, int(e_max.get().strip()))
            except Exception:
                self.cfg["max_chars"] = 2000
            try:
                self.cfg["doc_context_chars"] = max(0, int(e_doc.get().strip()))
            except Exception:
                self.cfg["doc_context_chars"] = DOC_BUDGET
            self.cfg["web_search"] = bool(v_web.get())
            self.cfg["pet_enabled"] = bool(v_pet.get())
            self.cfg["block_inner_select"] = bool(v_block_inner.get())
            self.pet_exited = False
            if self.cfg["pet_enabled"]:
                self.root.after(120, self._show_pet)
            else:
                self._hide_pet()
            save_config(self.cfg)
            win.destroy()
            self.status.config(text="设置已保存 · 选词试试")

    # ------------------------------------------------------------ 托盘 / 退出
    def hide_to_tray(self) -> None:
        """点右上角关闭：隐藏到系统托盘，只有托盘菜单的「退出」才真正结束程序。"""
        try:
            self.cfg["window_pos"] = [self.root.winfo_x(), self.root.winfo_y()]
            save_config(self.cfg)
        except Exception:
            pass
        if not self._ensure_tray():
            # 托盘不可用时退回最小化，避免点关闭直接把程序结束
            try:
                self.root.iconify()
            except Exception:
                self.quit_app()
            return
        try:
            if self.listening:
                self.toggle_listen()
                self._resume_listen_on_restore = True
            self.status.config(text="已隐藏到托盘 · 点托盘图标恢复")
            self.root.withdraw()
            if self.cfg.get("pet_enabled") and not self.pet_exited:
                self._show_pet()
            self._sync_pet_base()
        except Exception:
            log("隐藏到托盘失败\n" + traceback.format_exc())
            self.quit_app()

    def _ensure_tray(self) -> bool:
        """首次隐藏时创建托盘图标；创建失败返回 False。"""
        if self.tray is not None:
            return True
        if TrayIcon is None:
            log("系统托盘模块不可用")
            return False
        try:
            self.tray = TrayIcon(
                icon_path=str(self._icon_file()),
                tip="划词问答",
                on_show=lambda: self.msg_q.put(("tray", 0, "show")),
                on_quit=lambda: self.msg_q.put(("tray", 0, "quit")),
                log=log,
            )
            self.tray.start()
            return True
        except Exception:
            self.tray = None
            log("系统托盘初始化失败\n" + traceback.format_exc())
            return False

    def quit_app(self) -> None:
        if self.tray is not None:
            try:
                self.tray.stop()
            except Exception:
                pass
            self.tray = None
        try:
            self.cfg["window_pos"] = [self.root.winfo_x(), self.root.winfo_y()]
            save_config(self.cfg)
        except Exception:
            pass
        try:
            if self.mouse_listener:
                self.mouse_listener.stop()
        except Exception:
            pass
        try:
            if self.hotkeys:
                self.hotkeys.stop()
        except Exception:
            pass
        try:
            self._hide_pet()
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass
        try:
            self.root.quit()
        except Exception:
            pass

    def run(self) -> None:
        self.root.mainloop()


def main() -> None:
    enable_dpi_awareness()
    # 更细的 GIL 切换粒度：让全局鼠标钩子线程及时响应，避免拖拽发黏
    try:
        sys.setswitchinterval(0.001)
    except Exception:
        pass
    # 独立的应用标识：让任务栏 / Alt+Tab 立即刷新显示 Q 版右手放大镜图标，击穿旧版任务栏缓存
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("SelectAI.HuaCiWenDa.v112")
    except Exception:
        pass
    try:
        App().run()
    except Exception:
        log("启动失败\n" + traceback.format_exc())
        raise


if __name__ == "__main__":
    main()
