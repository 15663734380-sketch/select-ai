# -*- coding: utf-8 -*-
"""罗小黑桌宠动画引擎（负责全姿态动作、工作/发呆多形态轮换，以及约 1 秒非渐变人变猫/猫变人妖力化形）。

设计要点：
  1. 兽形态（BEAST_STATES：趴窝黑猫 idle / 坐姿大眼猫 idle_sit / 受惊炸毛猫 startle）与
     猫耳人形（HUMAN_STATES：observe / watch / money / idle_snack / idle_depleted / work_hoodie / work_white）共 10 态。
  2. 人 ↔ 兽切换（如左键吓成受惊小猫，或兽态下触发划词问答/查看余额回到人形）采用约 1.0 秒非透明渐变的
     三段式卡通烟云 + 灵力旋涡变身：前段蓄力收缩（保持 100% 不透明）→ 中段纯实心云雾与竹叶灵光遮罩切换
     → 后段弹性跃出与烟雾散去，杜绝半透明重影（“非渐变”）。
  3. 同为人形或同为兽形态之间的细微切换使用亚像素平滑网格形变 + 预乘交叉淡入。
  4. set_size() 阶段一次性预生成全部形态缩放图、网格查找表与特效帧缓存，运行时零惰性卡顿（目标 ~60fps）。
"""
import ctypes
import math
import random
import threading
import time
from ctypes import wintypes

try:
    import numpy as _np
except Exception:
    _np = None

from PIL import Image, ImageDraw, ImageFilter

user32 = ctypes.windll.user32
gdi32 = ctypes.windll.gdi32
user32.GetAncestor.restype = wintypes.HWND
user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
user32.GetWindowLongPtrW.restype = ctypes.c_ssize_t
user32.GetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int]
user32.SetWindowLongPtrW.restype = ctypes.c_ssize_t
user32.SetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_ssize_t]
user32.GetClientRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
user32.GetDC.restype = wintypes.HDC
user32.GetDC.argtypes = [wintypes.HWND]
user32.ReleaseDC.argtypes = [wintypes.HWND, wintypes.HDC]
gdi32.CreateCompatibleDC.restype = wintypes.HDC
gdi32.CreateCompatibleDC.argtypes = [wintypes.HDC]
gdi32.SelectObject.restype = wintypes.HGDIOBJ
gdi32.SelectObject.argtypes = [wintypes.HDC, wintypes.HGDIOBJ]
gdi32.DeleteObject.argtypes = [wintypes.HGDIOBJ]
gdi32.DeleteDC.argtypes = [wintypes.HDC]

WS_EX_LAYERED = 0x00080000
GWL_EXSTYLE = -20
ULW_ALPHA = 0x02
TWO_PI = 2.0 * math.pi

# 罗小黑（Luo Xiaohei）设定图主题气泡/特效配色（宣纸玉白 + 竹叶青 + 森墨边框）
CARD = "#fbfaf4"
BORDER = "#78a472"
FG = "#1c2b22"
DOT_OFF = "#d2dfd0"
GOLD = "#e5b62b"
MINT = "#88c244"
JADE = "#2d6a4f"


class BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [
        ("biSize", wintypes.DWORD), ("biWidth", wintypes.LONG), ("biHeight", wintypes.LONG),
        ("biPlanes", wintypes.WORD), ("biBitCount", wintypes.WORD),
        ("biCompression", wintypes.DWORD), ("biSizeImage", wintypes.DWORD),
        ("biXPelsPerMeter", wintypes.LONG), ("biYPelsPerMeter", wintypes.LONG),
        ("biClrUsed", wintypes.DWORD), ("biClrImportant", wintypes.DWORD),
    ]


class BITMAPINFO(ctypes.Structure):
    _fields_ = [("bmiHeader", BITMAPINFOHEADER), ("bmiColors", wintypes.DWORD * 1)]


class BLENDFUNCTION(ctypes.Structure):
    _fields_ = [
        ("BlendOp", ctypes.c_byte), ("BlendFlags", ctypes.c_byte),
        ("SourceConstantAlpha", ctypes.c_byte), ("AlphaFormat", ctypes.c_byte),
    ]


user32.UpdateLayeredWindow.restype = wintypes.BOOL
user32.UpdateLayeredWindow.argtypes = [
    wintypes.HWND, wintypes.HDC, ctypes.POINTER(wintypes.POINT),
    ctypes.POINTER(wintypes.SIZE), wintypes.HDC, ctypes.POINTER(wintypes.POINT),
    wintypes.COLORREF, ctypes.POINTER(BLENDFUNCTION), wintypes.DWORD,
]
gdi32.CreateDIBSection.restype = wintypes.HBITMAP
gdi32.CreateDIBSection.argtypes = [
    wintypes.HDC, ctypes.POINTER(BITMAPINFO), wintypes.UINT,
    ctypes.POINTER(ctypes.c_void_p), wintypes.HANDLE, wintypes.DWORD,
]


def layout(size: int):
    """窗口画布布局：返回 (窗口宽, 窗口高, 左边距, 上边距)。"""
    side = int(round(size * 0.12))
    top = int(round(size * 0.50))
    bottom = int(round(size * 0.04))
    return size + 2 * side, size + top + bottom, side, top


def _alpha_resize(im, size):
    return im.convert("RGBa").resize(size, Image.LANCZOS).convert("RGBA")


def _bleed(im):
    alpha = im.getchannel("A")
    out = im
    for radius in (2, 6, 14):
        soft = out.convert("RGBa").filter(ImageFilter.GaussianBlur(radius)).convert("RGBA")
        holes = out.getchannel("A").point(lambda v: 255 if v == 0 else 0)
        rgb = Image.composite(soft.convert("RGB"), out.convert("RGB"), holes)
        out = Image.merge("RGBA", (*rgb.split(), out.getchannel("A")))
    return Image.merge("RGBA", (*out.convert("RGB").split(), alpha))


def _fade(im, k):
    if k >= 0.999:
        return im
    if k <= 0.001:
        return Image.new("RGBA", im.size, (0, 0, 0, 0))
    a = im.getchannel("A").point(lambda v: int(v * k))
    return Image.merge("RGBA", (*im.convert("RGB").split(), a))


def _hex(c):
    c = c.lstrip("#")
    return tuple(int(c[i:i + 2], 16) for i in (0, 2, 4))


def _star(radius, colour, core=True):
    k = radius * 0.30
    pts = [(0, -radius), (k, -k), (radius, 0), (k, k), (0, radius), (-k, k), (-radius, 0), (-k, -k)]
    side = max(8, int(radius * 2.2) * 4)
    c = side / 2.0
    big = Image.new("RGBA", (side, side), (0, 0, 0, 0))
    d = ImageDraw.Draw(big)
    d.polygon([(c + x * 4, c + y * 4) for x, y in pts], fill=_hex(colour) + (255,))
    if core:
        rc = radius * 0.22 * 4
        d.ellipse([c - rc, c - rc, c + rc, c + rc], fill=(255, 255, 255, 255))
    return _alpha_resize(big, (max(4, side // 4), max(4, side // 4)))


def _leaf_spark(radius):
    """小竹叶形灵力光点（用于变身和工作时环绕飘舞）。"""
    side = max(12, int(radius * 2.6) * 4)
    c = side / 2.0
    r = radius * 4
    big = Image.new("RGBA", (side, side), (0, 0, 0, 0))
    d = ImageDraw.Draw(big)
    pts = [(0, -r), (r * 0.55, -r * 0.25), (0, r), (-r * 0.55, -r * 0.25)]
    d.polygon([(c + x, c + y) for x, y in pts], fill=(146, 208, 72, 245))
    d.line([(c, c - r * 0.7), (c, c + r * 0.7)], fill=(238, 252, 206, 230), width=max(2, int(r * 0.16)))
    return _alpha_resize(big, (max(4, side // 4), max(4, side // 4)))


def _thought_bubble(w, h, active, fade):
    big = Image.new("RGBA", (w * 4, h * 4), (0, 0, 0, 0))
    d = ImageDraw.Draw(big)
    d.rounded_rectangle(
        [2, 2, w * 4 - 3, h * 4 - 3], radius=int(h * 4 * 0.5),
        fill=_hex(CARD) + (255,), outline=_hex(BORDER) + (255,), width=4,
    )
    r = h * 0.19 * 4
    cy = h * 0.5 * 4
    for i in range(3):
        cx = w * (i + 1) / 4.0 * 4
        on = i == active
        d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=_hex(FG if on else DOT_OFF) + (255,))
    return _fade(_alpha_resize(big, (w, h)), fade)


def _sleep_badge(w, h, step_t, fade):
    """发呆间歇飘出的小音符 / 犯困 "z" 小气泡。"""
    big = Image.new("RGBA", (w * 4, h * 4), (0, 0, 0, 0))
    d = ImageDraw.Draw(big)
    d.rounded_rectangle(
        [2, 2, w * 4 - 3, h * 4 - 3], radius=int(h * 4 * 0.45),
        fill=(248, 253, 249, 255), outline=_hex(BORDER) + (255,), width=4,
    )
    cx, cy = w * 2.0, h * 2.0
    col = (44, 134, 88, 255)
    # 简笔小鱼/小肉包发呆简徽 + 波浪
    rw, rh = w * 0.65, h * 0.55
    d.ellipse([cx - rw, cy - rh * 0.75, cx + rw * 0.75, cy + rh * 0.75], fill=col)
    d.polygon([
        (cx + rw * 0.5, cy),
        (cx + rw * 1.25, cy - rh * 0.75),
        (cx + rw * 1.25, cy + rh * 0.75),
    ], fill=col)
    d.ellipse([cx - rw * 0.45, cy - rh * 0.25, cx - rw * 0.2, cy], fill=(248, 253, 249, 255))
    return _fade(_alpha_resize(big, (w, h)), fade)


def _poof_cloud_frame(w_px, p_progress, to_beast=True):
    """生成丝滑《罗小黑战记》动画风非渐变妖力变身云雾 + 双层翡翠灵环 + 闪烁星辉帧（2 倍超采样）。

    严格互斥，绝不叠影渐变或发灰：
      - p ∈ [0.00, 0.38]：原形态敏捷弹性压缩，双翡翠灵环与奶白蓬松云朵聚拢包裹；
      - p ∈ [0.38, 0.50]：原形态彻底消失，纯白实心立体云团短暂蓬开完成人↔兽置换；
      - p ∈ [0.50, 0.90]：云团分裂成向外飘散的小云瓣与八颗竹金星花，新形态 100% 锐利弹跳登场。
    """
    S = 2
    cw, ch = w_px * S, w_px * S
    big = Image.new("RGBA", (cw, ch), (0, 0, 0, 0))
    d = ImageDraw.Draw(big)

    if p_progress < 0.10 or p_progress > 0.92:
        return Image.new("RGBA", (w_px, w_px), (0, 0, 0, 0))

    cx, cy = cw * 0.5, ch * 0.62

    # 1. 双层竹青 / 翡翠灵力聚形光环（一快一慢错峰扩散）
    ring_col_1 = (138, 202, 72) if to_beast else (58, 174, 114)
    ring_col_2 = (182, 232, 112) if to_beast else (126, 214, 152)
    if 0.10 <= p_progress <= 0.78:
        rp = math.sin(math.pi * (p_progress - 0.10) / 0.68)
        rr = cw * (0.18 + 0.25 * rp)
        d.ellipse([cx - rr, cy - rr, cx + rr, cy + rr],
                  outline=ring_col_1 + (int(225 * rp),), width=max(3, int(cw * 0.025)))
    if 0.20 <= p_progress <= 0.86:
        rp2 = math.sin(math.pi * (p_progress - 0.20) / 0.66)
        rr2 = cw * (0.14 + 0.31 * (p_progress - 0.20) / 0.66)
        d.ellipse([cx - rr2, cy - rr2, cx + rr2, cy + rr2],
                  outline=ring_col_2 + (int(170 * rp2),), width=max(2, int(cw * 0.015)))

    # 2. 干净明亮白玉十瓣卡通云团（实色快速缩散，零灰污）
    if p_progress < 0.44:
        u = (p_progress - 0.10) / 0.34
        u_s = u * u * (3.0 - 2.0 * u)
        rad_scale = 0.22 + 0.96 * u_s
        drift = 0.0
        petal_scale = 1.0
        ca = 252
    else:
        u = (p_progress - 0.44) / 0.48
        u_s = u * u * (3.0 - 2.0 * u)
        rad_scale = 1.18 - 0.34 * u_s
        drift = u_s * 0.96
        petal_scale = max(0.0, 1.0 - (u ** 0.82))
        ca = 250 if u < 0.72 else int(250 * max(0.0, (1.0 - u) / 0.28))

    base_r = cw * 0.275 * rad_scale
    smoke_fill = (253, 252, 246, ca)
    smoke_sh = (222, 239, 214, ca)
    smoke_rim = (40, 68, 50, ca)

    blobs = []
    n_outer = 10
    for i in range(n_outer):
        ang = TWO_PI * i / n_outer + p_progress * 1.25
        dist = base_r * (0.50 + drift * 1.42)
        bx = cx + math.cos(ang) * dist
        by = cy + math.sin(ang) * dist * 0.84
        br = base_r * (0.50 + 0.09 * math.sin(i * 2.3)) * petal_scale
        if br > 3.0:
            blobs.append((bx, by, br))

    if p_progress < 0.51:
        center_k = 1.0 if p_progress < 0.47 else max(0.0, 1.0 - (p_progress - 0.47) / 0.04)
        cr = base_r * 1.05 * center_k
        if cr > 2.0:
            blobs.append((cx, cy, cr))

    lw = max(2, int(cw * 0.013))
    if ca > 12:
        for bx, by, br in blobs:
            d.ellipse([bx - br - lw, by - br - lw, bx + br + lw, by + br + lw], fill=smoke_rim)
        for bx, by, br in blobs:
            d.ellipse([bx - br, by - br, bx + br, by + br], fill=smoke_sh)
        for bx, by, br in blobs:
            d.ellipse([bx - br * 0.88, by - br * 0.90, bx + br * 0.88, by + br * 0.82], fill=smoke_fill)

    if 0.22 <= p_progress <= 0.90:
        sp = (p_progress - 0.22) / 0.68
        sa = int(252 * math.sin(math.pi * sp))
        for k in range(8):
            ang = TWO_PI * k / 8.0 - 0.35 + sp * 0.95
            dist = cw * (0.18 + 0.29 * sp)
            sx = cx + math.cos(ang) * dist
            sy = cy + math.sin(ang) * dist * 0.86 - cw * 0.09 * sp
            sr = cw * (0.046 - 0.016 * sp)
            sk = sr * 0.34
            pts = [
                (sx, sy - sr), (sx + sk, sy - sk), (sx + sr, sy), (sx + sk, sy + sk),
                (sx, sy + sr), (sx - sk, sy + sk), (sx - sr, sy), (sx - sk, sy - sk),
            ]
            d.polygon(pts, fill=(144, 210, 74, sa) if k % 2 == 0 else (248, 210, 64, sa))

    return big.convert("RGBa").resize((w_px, w_px), Image.LANCZOS).convert("RGBA")


def _bang_badge(h_px: int):
    """Ref 23 受惊感叹号（2 倍超采样）。"""
    S = 2
    w = max(14, int(round(h_px * 0.45)))
    big = Image.new("RGBA", (w * S, h_px * S), (0, 0, 0, 0))
    d = ImageDraw.Draw(big)
    cx = w * S * 0.5
    top_y = h_px * S * 0.06
    bar_bot = h_px * S * 0.66
    dot_cy = h_px * S * 0.84
    bw_top = w * S * 0.26
    bw_bot = w * S * 0.14
    outline = (36, 40, 34, 255)
    fill = (248, 212, 54, 255)
    pts = [
        (cx - bw_top, top_y), (cx + bw_top, top_y),
        (cx + bw_bot, bar_bot), (cx - bw_bot, bar_bot),
    ]
    d.polygon(pts, fill=fill, outline=outline, width=max(3, int(w * S * 0.10)))
    dr = w * S * 0.17
    d.ellipse([cx - dr, dot_cy - dr, cx + dr, dot_cy + dr],
              fill=fill, outline=outline, width=max(3, int(w * S * 0.10)))
    return big.convert("RGBa").resize((w, h_px), Image.LANCZOS).convert("RGBA")


def _smoothstep(p):
    p = min(1.0, max(0.0, p))
    return p * p * (3.0 - 2.0 * p)


def _smooth_range(v, edge0, edge1):
    span = edge1 - edge0
    if span == 0.0:
        return 0.0
    return _smoothstep((v - edge0) / span)


class PetAnimator:
    """把罗小黑全姿态、多样式上半身动态帧与 1 秒人兽变身渲染成分层窗口的连续帧。"""

    STATES = (
        "idle", "idle_sit",
        "idle_black_casual", "idle_hoodie", "idle_snack",
        "idle_depleted", "idle_white_tee", "idle_white_hoodie",
        "observe", "work_hoodie", "work_white",
        "startle", "watch", "money",
    )
    PAT_STATES = (
        "pat_cat_loaf", "pat_cat",
        "pat_black", "pat_hoodie", "pat_snack", "pat_robe",
        "pat_white", "pat_white_tee", "pat_white_hoodie",
    )
    OPTIONAL_FRAMES = (
        "idle_yawn_1", "idle_yawn_2", "idle_sit_yawn",
        "idle_black_casual_2", "idle_hoodie_2", "idle_snack_2",
        "idle_wushu_2", "idle_wushu_3",
        "idle_white_tee_2", "idle_white_hoodie_2",
        "observe_2", "work_hoodie_2", "watch_2", "money_2",
    ) + PAT_STATES
    BEAST_STATES = frozenset((
        "idle", "idle_sit", "startle",
        "idle_yawn_1", "idle_yawn_2", "idle_sit_yawn",
        "pat_cat_loaf", "pat_cat",
    ))
    IDLE_CYCLE = (
        "idle", "idle_sit",
        "idle_black_casual", "idle_hoodie", "idle_snack",
        "idle_depleted", "idle_white_tee", "idle_white_hoodie",
    )
    WORK_CYCLE = ("observe", "work_hoodie")
    HOLD = {
        "startle": 2.35, "money": 4.6,
        "pat_cat_loaf": 2.65, "pat_cat": 2.65,
        "pat_black": 2.65, "pat_hoodie": 2.65, "pat_snack": 2.65, "pat_robe": 2.65,
        "pat_white": 2.65, "pat_white_tee": 2.65, "pat_white_hoodie": 2.65,
    }
    FRAME_MS = 33          # 动态场景 ~30fps，鼠标优先
    IDLE_SWITCH_MS = 42    # 挂机形态切换平滑过渡 ~24fps，避免突发抢占 GIL 卡顿鼠标
    IDLE_FRAME_MS = 50     # 静态待机 ~20fps，进一步降低主线程与 GIL 占用
    LOW_FRAME_MS = 100     # 主窗口在前台时 ~10fps，避免拖慢鼠标与窗口拖动
    MESH_COLS = 8
    MESH_ROWS = 11
    CX = 0.50
    FEET_Y = 0.947
    NECK_Y = 0.44
    POOF_STEPS = 18
    BORED_LEAD_S = 3.8     # 每个待机形态切换后先舒缓无聊约 3.8s，再开始做动作

    def __init__(self, win, loader, log=None, preloaded=None):
        self.win = win
        self.loader = loader
        self.log = log
        self.size = 128
        self.masters = {}
        self._bboxes = {}
        self.small = {}
        self.fx = {}
        self._uv_grid = []
        self._uv_basis = None
        self._quad_boxes = []
        self._poof_frames = {}
        self._switch_from_rgba = None
        self.base = "idle"
        self.working = False
        self.work_style = "observe"
        self._idle_idx = 0
        self._cur_idle_state = "idle"
        self._idle_next_switch = time.monotonic() + 18.0
        self._happy_until = 0.0
        self.cur = "idle"
        self.prev = None
        self.t_switch = time.monotonic()
        self.dur = 0.0
        self.entered = {"idle": self.t_switch}
        self.overlay = None
        self.overlay_until = 0.0
        self.has_speech_bubble = False
        self.hovering = False
        self.active = True
        self._state_lock = threading.RLock()
        self._frame_lock = threading.Lock()
        self._pending = None
        self._render_thread = None
        self._render_stop = None
        self._hover_enter_t = 0.0
        self.gaze = (0.0, 0.0)
        self.gaze_vel = (0.0, 0.0)
        self.gaze_target = (0.0, 0.0)
        self.last = None
        self.last_alpha = None
        self._after = None
        self._prewarm_after = None
        self._prewarm_queue = []
        self._prewarm_fx = []
        self._resize_gen = 0
        self._last_t = self.t_switch
        self._err = 0
        self.hwnd = 0
        self._dib = None
        if preloaded is not None and preloaded[0]:
            self.masters = dict(preloaded[0])
            self._bboxes = dict(preloaded[1])
        else:
            self._load_masters()

    @classmethod
    def preload_masters(cls, loader, yield_s: float = 0.006):
        """后台低优先级逐张加载贴图并主动让出 GIL，使主窗口弹出与桌宠出现全程零鼠标卡顿。"""
        try:
            k32 = ctypes.windll.kernel32
            k32.SetThreadPriority(k32.GetCurrentThread(), -1)  # THREAD_PRIORITY_BELOW_NORMAL
        except Exception:
            pass
        masters = {}
        bboxes = {}
        core = ("idle", "observe", "startle", "watch", "money")
        for name in cls.STATES + cls.OPTIONAL_FRAMES:
            img = None
            try:
                img = loader(name)
                img = img.convert("RGBA") if img is not None else None
            except Exception:
                img = None
            if img is None and name in core:
                try:
                    img = loader("fallback")
                    img = img.convert("RGBA") if img is not None else None
                except Exception:
                    img = None
            if img is None:
                continue
            try:
                if img.size != (512, 512):
                    img = _alpha_resize(img, (512, 512))
                bb = img.getchannel("A").point(lambda v: 255 if v > 48 else 0).getbbox()
                if bb:
                    bboxes[name] = (bb[0] / 512.0, bb[1] / 512.0, bb[2] / 512.0, bb[3] / 512.0)
                p00 = img.getpixel((0, 0))
                masters[name] = img if (p00[3] == 0 and (p00[0] or p00[1] or p00[2])) else _bleed(img)
            except Exception:
                masters.pop(name, None)
            if yield_s > 0:
                time.sleep(yield_s)
        return masters, bboxes

    # ------------------------------------------------------------ 资源与预热
    def _load_masters(self):
        # 核心 5 态必加载，其余细分样式与子动作帧按需加载（保持与轻量 mock 兼容）
        core = ("idle", "observe", "startle", "watch", "money")
        for name in self.STATES + self.OPTIONAL_FRAMES:
            img = None
            try:
                img = self.loader(name)
                img = img.convert("RGBA") if img is not None else None
            except Exception:
                img = None
            if img is None and name in core:
                try:
                    img = self.loader("fallback")
                    img = img.convert("RGBA") if img is not None else None
                except Exception:
                    img = None
            if img is None:
                continue
            try:
                if img.size != (512, 512):
                    img = _alpha_resize(img, (512, 512))
                bb = img.getchannel("A").point(lambda v: 255 if v > 48 else 0).getbbox()
                if bb:
                    self._bboxes[name] = (bb[0] / 512.0, bb[1] / 512.0, bb[2] / 512.0, bb[3] / 512.0)
                # 贴图已在构建阶段完成边缘预扩色，若四角透明像素已有预扩色则跳过耗时的高斯模糊，秒速启动桌宠
                p00 = img.getpixel((0, 0))
                self.masters[name] = img if (p00[3] == 0 and (p00[0] or p00[1] or p00[2])) else _bleed(img)
            except Exception:
                self.masters.pop(name, None)
        if not self.masters:
            raise RuntimeError("no pet sprite available")

    def _resolve(self, state):
        if state in self.masters:
            return state
        if state == "pat_cat_loaf" and "pat_cat" in self.masters:
            return "pat_cat"
        if state in self.PAT_STATES:
            if "cat" in state and "pat_cat" in self.masters:
                return "pat_cat"
            fallback_p = "pat_white" if "white" in state else "pat_black"
            if fallback_p in self.masters:
                return fallback_p
        if state in self.IDLE_CYCLE and "idle" in self.masters:
            return "idle"
        if state in self.WORK_CYCLE and "observe" in self.masters:
            return "observe"
        return next(iter(self.masters))

    def _is_beast(self, state):
        return self._resolve(state) in self.BEAST_STATES

    def _cancel_prewarm(self):
        if self._prewarm_after is not None:
            try:
                self.win.after_cancel(self._prewarm_after)
            except Exception:
                pass
            self._prewarm_after = None
        self._prewarm_queue = []
        self._prewarm_fx = []

    def _make_small(self, name, resample=Image.LANCZOS):
        im = self.masters.get(name)
        if im is None:
            return None
        size = self.size
        rs = im.convert("RGBa").resize((size, size), resample)
        padded = Image.new("RGBa", (size + 4, size + 4), (0, 0, 0, 0))
        padded.paste(rs, (2, 2))
        self.small[name] = padded
        return padded

    def _get_small(self, name):
        hit = self.small.get(name)
        if hit is not None:
            return hit
        return self._make_small(name, Image.LANCZOS)

    def _run_prewarm_slice(self, gen):
        with self._state_lock:
            self._run_prewarm_slice_locked(gen)

    def _run_prewarm_slice_locked(self, gen):
        self._prewarm_after = None
        if gen != self._resize_gen:
            return
        # 每次仅在空闲时预热 1 张贴图（间隔 35ms），且不在主线程批量构建烟云特效，彻底杜绝鼠标卡顿
        if self._prewarm_queue:
            name = self._prewarm_queue.pop(0)
            self._make_small(name, Image.LANCZOS)
            if self._prewarm_queue:
                try:
                    self._prewarm_after = self.win.after(35, lambda g=gen: self._run_prewarm_slice(g))
                except Exception:
                    pass
            return

    def set_size(self, size, fast: bool = False):
        with self._state_lock:
            self._set_size_locked(size, fast)

    def _build_uv_basis(self, size):
        w, h, lm, tm = layout(size)
        nx, ny = self.MESH_COLS, self.MESH_ROWS
        inv_s = 1.0 / size
        self._uv_grid = [
            [((i * w / nx - lm) * inv_s, (j * h / ny - tm) * inv_s) for i in range(nx + 1)]
            for j in range(ny + 1)
        ]
        self._quad_boxes = [
            (int(i * w / nx), int(j * h / ny), int((i + 1) * w / nx), int((j + 1) * h / ny))
            for j in range(ny) for i in range(nx)
        ]
        if _np is not None:
            u = _np.array([[p[0] for p in row] for row in self._uv_grid], dtype=_np.float32)
            v = _np.array([[p[1] for p in row] for row in self._uv_grid], dtype=_np.float32)

            def _sr(val, e0, e1):
                t = _np.clip((val - e0) / (e1 - e0), 0.0, 1.0)
                return t * t * (3.0 - 2.0 * t)

            h_up = _np.clip((0.95 - v) / 0.90, 0.0, 1.0)
            w_spine = _sr(v, 0.95, 0.14)
            w_head = _sr(v, 0.44, 0.24)
            w_sh = _sr(v, 0.72, 0.34)
            du = u - self.CX
            dv_c = v - 0.50
            w_chest = _np.exp(-(du * du / 0.08 + dv_c * dv_c / 0.035))
            ny_neck = v - self.NECK_Y
            dv_f = v - 0.23
            w_face = _np.exp(-(du * du / 0.15 + dv_f * dv_f / 0.10))
            w_gaze = 0.55 * w_face + 0.45 * w_head
            self._uv_basis = (u, v, h_up, w_spine, w_head, w_sh, du, dv_c, w_chest, ny_neck, w_gaze)
        else:
            self._uv_basis = None

    def _set_size_locked(self, size, fast: bool = False):
        """缩放桌宠尺寸：按需单帧轻量预热，避免批量生成特效抢占 GIL。"""
        size = int(size)
        self._cancel_prewarm()
        self._resize_gen += 1
        gen = self._resize_gen
        self.size = size
        self.small = {}
        self.fx = {}
        self._poof_frames = {}
        self._switch_from_rgba = None

        self._build_uv_basis(size)
        self._free_dib()

        if fast:
            now = time.monotonic()
            active_names = []
            for st in (self.cur, self.prev, self.overlay):
                if st:
                    rs_st = self._resolve(st)
                    sub = self._pick_subframe(rs_st, max(0.0, now - self.entered.get(st, now)))
                    for nm in (sub, rs_st):
                        if nm in self.masters and nm not in active_names:
                            active_names.append(nm)
            for nm in active_names:
                self._make_small(nm, Image.BILINEAR)
            self._prewarm_queue = active_names + [n for n in self.masters if n not in active_names]
            self._prewarm_fx = []
            try:
                self._prewarm_after = self.win.after(220, lambda g=gen: self._run_prewarm_slice(g))
            except Exception:
                pass
            return

        for name in self.masters:
            self._make_small(name, Image.LANCZOS)

    def layout(self):
        return layout(self.size)

    # ------------------------------------------------------------ 状态控制
    def set_base(self, state):
        if state not in self.STATES and state not in self.PAT_STATES:
            return
        if state == "idle" and self.base != "idle":
            self._idle_idx = 0
            self._cur_idle_state = "idle"
            self._idle_next_switch = time.monotonic() + random.uniform(14.0, 20.0)
        self.base = state

    def set_working(self, active: bool, style: str = None):
        """划词问答工作中：从发呆或受惊猫态立即以 1 秒非渐变变身进入黑发放大镜工作形态，并展示灵力动效。"""
        self.working = bool(active)
        if active:
            if style and style in self.masters:
                self.work_style = style
            elif style in self.WORK_CYCLE:
                self.work_style = self._resolve(style)
            # 若刚巧处于受惊猫/摸摸临时状态，收到划词问答任务立刻取消停留，立刻演“兽变人”回工作态
            if self.overlay == "startle" or self.overlay in self.PAT_STATES:
                self.overlay = None
        else:
            self.work_style = "observe"

    def _hover_ready(self, now=None):
        if not self.hovering:
            return False
        t = time.monotonic() if now is None else now
        return (t - self._hover_enter_t) >= 0.72

    def active_visual_state(self, now=None):
        """返回桌宠此刻屏幕上实际可见的形态名称（区分兽态小猫、黑发各样式、白发各样式）。"""
        t = time.monotonic() if now is None else now
        if self.overlay is not None:
            return self._resolve(self.overlay)
        if self.prev is not None and self.dur > 0:
            if (t - self.t_switch) < 0.45 * self.dur:
                return self._resolve(self.prev)
            return self._resolve(self.cur)
        if self.working:
            return self._resolve(self.work_style)
        if self._hover_ready(t) or self.cur == "watch":
            return "watch"
        if self.cur != "idle" and self.cur not in self.PAT_STATES:
            return self._resolve(self.cur)
        if self.base == "idle":
            return self._resolve(self._cur_idle_state)
        return self._resolve(self.base)

    def bubble_anchor_frac(self, now=None):
        """按当前实际展示形态的真实身高与头部边界，把左上角文字气泡贴近角色头部左上方附近（不飘得太高）。"""
        vis = self.active_visual_state(now)
        bb = self._bboxes.get(vis) or self._bboxes.get(self._resolve(vis))
        if not bb:
            return (0.20, 0.14)
        x0, y0, x1, _y1 = bb
        # 下调到角色头部左上方附近并留出约 8~10px 清爽间距：既不飘得太高，也绝不压到耳朵
        ax_f = max(-0.04, x0 - 0.04)
        ay_f = min(0.62, y0 + 0.05)
        return (ax_f, ay_f)

    def trigger(self, state, hold=None):
        if state not in self.STATES and state not in self.PAT_STATES and state not in self.OPTIONAL_FRAMES:
            return
        state = self._resolve(state)
        self.overlay = state
        self.overlay_until = time.monotonic() + float(hold or self.HOLD.get(state, 1.4))

    def trigger_happy(self, hold: float = 1.15):
        """解答完成或开心互动时触发柔和开心弹跳与竹叶星光。"""
        self._happy_until = max(self._happy_until, time.monotonic() + hold)

    def hover(self, active, x=None, y=None):
        was = self.hovering
        self.hovering = bool(active)
        if active:
            if not was:
                self._hover_enter_t = time.monotonic()
            if x is not None and y is not None:
                w, h, lm, tm = layout(self.size)
                s = self.size
                dx = (x - lm - s / 2.0) / (s * 0.9)
                dy = (y - tm - s * 0.40) / (s * 0.9)
                self.gaze_target = (max(-1.0, min(1.0, dx)), max(-1.0, min(1.0, dy)))
        else:
            self._hover_enter_t = 0.0
            self.gaze_target = (0.0, 0.0)

    def alpha_at(self, x, y):
        if self.last_alpha is None and self.last is not None:
            try:
                self.last_alpha = self.last.getchannel("A")
            except Exception:
                pass
        if self.last_alpha is None:
            return 0
        try:
            if 0 <= x < self.last_alpha.size[0] and 0 <= y < self.last_alpha.size[1]:
                return self.last_alpha.getpixel((int(x), int(y)))
        except Exception:
            pass
        return 0

    def _dur(self, a, b):
        # 人 <-> 兽 切换：严格约 1.0 秒非渐变变身过程
        if self._is_beast(a) != self._is_beast(b):
            return 0.98 if b == "startle" else 1.02
        if b in self.PAT_STATES or a in self.PAT_STATES:
            return 0.24
        if b == "startle":
            return 0.16
        if b == "watch" or a == "watch":
            return 0.30
        if b == "money" or a == "money":
            return 0.34
        if b in self.WORK_CYCLE or a in self.WORK_CYCLE:
            return 0.38
        return 0.44

    def _step(self, now):
        if self.overlay is not None and now >= self.overlay_until:
            self.overlay = None

        # 无聊发呆状态下随机切换（兽态黑猫 / 多种黑发 / 多种白发），避免连续重复，互动/摸摸期保活不跳态
        hover_ready = self._hover_ready(now)
        avail = [st for st in self.IDLE_CYCLE if st in self.masters]
        if self.overlay is not None or hover_ready or self.working:
            self._idle_next_switch = max(self._idle_next_switch, now + 4.5)
        if self.base == "idle" and self.overlay is None and not hover_ready and not self.working:
            if self._cur_idle_state not in avail:
                self._cur_idle_state = avail[0] if avail else "idle"
            if now >= self._idle_next_switch and len(avail) > 1:
                candidates = [st for st in avail if st != self._cur_idle_state]
                pick = random.choice(candidates)
                self._cur_idle_state = pick
                self._idle_idx = avail.index(pick)
                self._idle_next_switch = now + random.uniform(13.0, 21.0)
            idle_pick = self._cur_idle_state
        else:
            idle_pick = self._cur_idle_state if self._cur_idle_state in avail else "idle"

        if self.overlay is not None:
            desired = self.overlay
        elif self.working:
            desired = self._resolve(self.work_style)
        elif hover_ready:
            desired = "watch"
        elif self.base == "idle":
            desired = idle_pick
        else:
            desired = self._resolve(self.base)

        # 盯看方向临界阻尼平滑追踪
        dt = min(0.05, max(0.0, now - self._last_t))
        if dt > 0.0:
            omega = 12.5
            e = math.exp(-omega * dt)
            gx, gy = self.gaze
            vx, vy = self.gaze_vel
            tx, ty = self.gaze_target
            dx, dy = gx - tx, gy - ty
            nx = tx + (dx + (vx + omega * dx) * dt) * e
            ny = ty + (dy + (vy + omega * dy) * dt) * e
            nvx = (vx - omega * (vx + omega * dx) * dt) * e
            nvy = (vy - omega * (vy + omega * dy) * dt) * e
            self.gaze = (nx, ny)
            self.gaze_vel = (nvx, nvy)
        self._last_t = now

        if desired != self.cur:
            is_morph_cur = self.prev is not None and (self._is_beast(self.prev) != self._is_beast(self.cur))
            if is_morph_cur and self.dur:
                morph_p = (now - self.t_switch) / self.dur
                # 若尚未切帧到新形态（p < 0.40 仍在展示旧形态），防瞬移闪帧：从当前真正显示的旧形态直接起变！
                if morph_p < 0.40 and desired != self.prev:
                    self.cur = desired
                    self.dur = self._dur(self.prev, self.cur)
                    self.t_switch = now
                    self.entered[self.cur] = now
                    return
            if self.prev == desired and not is_morph_cur:
                p = _smoothstep((now - self.t_switch) / self.dur) if self.dur else 1.0
                self.prev, self.cur = self.cur, self.prev
                self.dur = self._dur(self.prev, self.cur)
                self.t_switch = now - (1.0 - p) * self.dur
                self._switch_from_rgba = self.last.convert("RGBa") if self.last is not None else None
            else:
                self.prev = self.cur
                self.cur = desired
                self.dur = self._dur(self.prev, self.cur)
                self.t_switch = now
                self._switch_from_rgba = self.last.convert("RGBa") if self.last is not None else None
            self.entered[self.cur] = now

    # ------------------------------------------------------------ 连续形变动作
    def _motion_params(self, state, t, now):
        p = {
            "tx": 0.0, "ty": 0.0, "sx": 1.0, "sy": 1.0, "ang": 0.0,
            "breath": 0.0, "breath_chest": 0.0, "breath_lift": 0.0,
            "sway_amp": 0.0, "sway_phase": 0.0, "sway_lag": 0.45,
            "head_tilt": 0.0, "head_nod": 0.0, "gx": 0.0, "gy": 0.0,
        }

        # 开心/解答完成弹性双击小跳叠加层（无缝平滑进出）
        happy_k = 0.0
        if now < self._happy_until:
            rem = self._happy_until - now
            hp = min(1.0, max(0.0, (1.15 - rem) / 1.15))
            env = math.sin(math.pi * hp) ** 0.7
            hop = abs(math.sin(math.pi * 2.0 * hp))
            happy_k = env
            p["ty"] -= 0.052 * hop * env
            p["sy"] += 0.032 * (2.0 * hop - 1.0) * env
            p["sx"] -= 0.018 * (2.0 * hop - 1.0) * env
            p["head_tilt"] += 0.038 * math.sin(TWO_PI * hp * 1.5) * env

        if state in self.IDLE_CYCLE and t < self.BORED_LEAD_S:
            # 刚切入新待机形态的前 ~3.8s：先安静无聊发呆一会（放慢舒缓呼吸，不立刻做动作）
            bp = TWO_PI * t / 4.8
            breath = 0.85 * math.sin(bp) + 0.15 * math.sin(2.0 * bp - 0.5)
            sp = TWO_PI * t / 6.4
            p["breath"] = breath
            p["breath_chest"] = 0.011
            p["breath_lift"] = 0.005
            p["sx"] *= 1.0 - 0.003 * breath
            p["sy"] *= 1.0 + 0.005 * breath
            p["ang"] += 0.008 * math.sin(sp)
            p["sway_amp"] = 0.006
            p["sway_phase"] = sp
            p["head_tilt"] += 0.012 * math.sin(sp - 0.3)
            return p

        if state in ("idle", "idle_sit"):
            # 小黑猫放慢后的慵懒呼吸呼噜 + 每 ~14s 一次轻柔伸腰/晃耳微动
            bp = TWO_PI * t / 5.2
            breath = 0.85 * math.sin(bp) + 0.15 * math.sin(2.0 * bp - 0.5)
            sp = TWO_PI * t / 7.0
            perk_cycle = t % 14.0
            perk = math.sin(math.pi * perk_cycle / 2.6) ** 2 if perk_cycle < 2.6 else 0.0
            p["breath"] = breath
            p["breath_chest"] = 0.014
            p["breath_lift"] = 0.006
            p["sx"] *= (1.0 - 0.004 * breath + 0.013 * perk)
            p["sy"] *= (1.0 + 0.007 * breath - 0.010 * perk)
            p["ty"] -= 0.008 * perk
            p["ang"] += 0.015 * math.sin(sp) + 0.018 * math.sin(TWO_PI * perk_cycle / 1.3) * perk
            p["sway_amp"] = 0.010
            p["sway_phase"] = sp
            p["sway_lag"] = 0.36
            p["head_tilt"] += 0.016 * math.sin(sp - 0.35)
            return p

        if state == "idle_snack":
            # 干饭悠闲鼓腮节奏（放慢节奏，悠然享受烤鱼串）
            chew = TWO_PI * t / 1.25
            sp = TWO_PI * t / 4.6
            p["breath"] = math.sin(chew)
            p["breath_chest"] = 0.011
            p["breath_lift"] = 0.006
            p["ty"] -= 0.006 * abs(math.sin(chew * 0.5))
            p["sy"] *= 1.0 + 0.009 * math.sin(chew)
            p["sx"] *= 1.0 - 0.005 * math.sin(chew)
            p["ang"] += 0.016 * math.sin(sp)
            p["sway_amp"] = 0.010
            p["sway_phase"] = sp
            p["sway_lag"] = 0.45
            p["head_tilt"] += 0.022 * math.sin(sp - 0.3)
            return p

        if state in ("pat_cat", "pat_cat_loaf"):
            # 兽形态被抚摸：放慢后的温柔昂头、眯眼享受与舒缓呼噜节奏
            purr = math.sin(TWO_PI * t / 1.35)
            sp = TWO_PI * t / 3.2
            p["breath"] = purr
            p["breath_chest"] = 0.012
            p["breath_lift"] = 0.007
            p["sy"] *= 1.0 + 0.010 * purr
            p["sx"] *= 1.0 - 0.005 * purr
            p["head_nod"] = -0.010 - 0.004 * math.sin(sp)
            p["head_tilt"] += 0.016 * math.sin(sp)
            return p

        if state in self.PAT_STATES:
            # 人形态被抚摸：保持身体下屈、头部微低、双手微抬（绝不向上跃起遮掩下屈感），伴随害羞轻摇
            sw = math.sin(TWO_PI * t / 1.55)
            bp = math.sin(TWO_PI * t / 2.2)
            p["breath"] = bp
            p["breath_chest"] = 0.012
            p["breath_lift"] = 0.005
            p["ty"] = 0.012 + 0.004 * abs(sw)
            p["head_nod"] = 0.014 + 0.005 * abs(sw)
            p["head_tilt"] += 0.022 * sw
            p["ang"] += 0.014 * sw
            p["sway_amp"] = 0.010
            p["sway_phase"] = TWO_PI * t / 1.55
            return p

        if state == "idle_depleted":
            # 白发经典叶问咏春：沉稳从容的三帧咏春起手与出拳节奏
            act_t = max(0.0, t - self.BORED_LEAD_S)
            u = act_t % 4.5
            punch_beat = 0.0
            if 1.5 <= u < 3.0:
                punch_beat = math.sin(math.pi * (u - 1.5) / 1.5) ** 2
            bp = TWO_PI * t / 3.8
            p["breath"] = math.sin(bp)
            p["breath_chest"] = 0.012
            p["breath_lift"] = 0.006
            p["tx"] = 0.012 * punch_beat
            p["ty"] = 0.008 * punch_beat
            p["sx"] *= 1.0 + 0.010 * punch_beat
            p["sy"] *= 1.0 - 0.009 * punch_beat
            p["ang"] += 0.016 * punch_beat + 0.008 * math.sin(TWO_PI * t / 5.0)
            p["head_tilt"] += 0.013 * math.sin(TWO_PI * t / 4.5)
            return p

        if state in ("idle_white_tee", "idle_white_hoodie"):
            # 白发其他样式从容武术热身/抱拳礼/出掌动态
            act_t = max(0.0, t - self.BORED_LEAD_S)
            u = act_t % 4.8
            strike = math.sin(math.pi * (u - 2.2) / 2.6) ** 2 if u >= 2.2 else 0.0
            sp = TWO_PI * t / 4.8
            p["breath"] = math.sin(TWO_PI * t / 4.0)
            p["breath_chest"] = 0.011
            p["breath_lift"] = 0.006
            p["tx"] = 0.011 * strike
            p["ty"] = 0.006 * strike - 0.004 * math.sin(sp)
            p["ang"] += 0.013 * math.sin(sp)
            p["sway_amp"] = 0.008
            p["sway_phase"] = sp
            p["head_tilt"] += 0.015 * math.sin(sp - 0.25)
            return p

        if state in ("idle_black_casual", "idle_hoodie"):
            # 黑发舒缓悠闲上半身打招呼/欢呼动态
            sp = TWO_PI * t / 4.6
            bounce = abs(math.sin(math.pi * t / 3.2))
            p["breath"] = math.sin(TWO_PI * t / 3.6)
            p["breath_chest"] = 0.012
            p["breath_lift"] = 0.007
            p["ty"] -= 0.009 * bounce
            p["sy"] *= 1.0 + 0.008 * bounce
            p["sx"] *= 1.0 - 0.004 * bounce
            p["ang"] += 0.017 * math.sin(sp)
            p["sway_amp"] = 0.010
            p["sway_phase"] = sp
            p["head_tilt"] += 0.020 * math.sin(sp - 0.28)
            return p

        if state in self.WORK_CYCLE:
            # 保持正面稳重从容举放大镜端详，放慢呼吸与微幅点头，绝不侧身歪斜
            speed = 0.88 if self.working else 1.15
            op = TWO_PI * t / (4.4 * speed)
            peer = 0.5 - 0.5 * math.cos(op)
            breath = math.sin(TWO_PI * t / (3.8 * speed))
            sc = 1.0 + (0.018 if self.working else 0.012) * peer
            p["sx"] *= sc * (1.0 - 0.003 * peer)
            p["sy"] *= sc * (1.0 + 0.004 * peer)
            p["tx"] = 0.0
            p["ang"] += 0.004 * math.sin(op * 0.5)
            p["breath"] = breath
            p["breath_chest"] = 0.010
            p["breath_lift"] = 0.005
            p["sway_amp"] = 0.003
            p["sway_phase"] = op * 0.5
            p["sway_lag"] = 0.36
            p["head_tilt"] += 0.008 * math.sin(op - 0.3)
            p["head_nod"] = -0.005 * peer + (0.005 * math.sin(TWO_PI * t / 2.2) if self.working else 0.0)
            return p

        if state == "startle":
            # 受惊小黑猫：落地炸毛弓背弹跳 + 轻微抖尾震颤
            def hop(u, span, amp):
                return -amp * math.sin(math.pi * u / span) if 0.0 <= u < span else 0.0

            def squash_at(tc, amp, width):
                d = (t - tc) / width
                return -amp * math.exp(-d * d) if abs(d) < 3.5 else 0.0

            ty = hop(t, 0.38, 0.16) + hop(t - 0.38, 0.22, 0.06)
            air_stretch = 0.075 * math.sin(math.pi * min(1.0, t / 0.38)) * math.exp(-1.5 * t) if t < 0.38 else 0.0
            land_sq = squash_at(0.38, 0.095, 0.065) + squash_at(0.60, 0.045, 0.055)
            st = air_stretch + land_sq
            decay = math.exp(-2.2 * t)
            sh_phase = TWO_PI * t / 0.13
            p["ty"] += ty
            p["sy"] *= (1.0 + st)
            p["sx"] /= math.sqrt(max(0.75, 1.0 + st))
            p["tx"] = 0.014 * math.sin(sh_phase) * math.exp(-2.8 * t)
            p["ang"] += 0.045 * math.sin(TWO_PI * t / 0.16) * decay
            p["sway_amp"] = 0.016 * decay
            p["sway_phase"] = sh_phase
            return p

        if state == "watch":
            nx, ny = self.gaze
            bp = TWO_PI * t / 3.8
            breath = 0.85 * math.sin(bp) + 0.15 * math.sin(2.0 * bp - 0.5)
            sp = TWO_PI * t / 5.4
            p["breath"] = breath
            p["breath_chest"] = 0.012
            p["breath_lift"] = 0.007
            p["sx"] *= 1.0 - 0.002 * breath
            p["sy"] *= 1.0 + 0.005 * breath
            p["ang"] += 0.036 * nx + 0.008 * math.sin(sp)
            p["sway_amp"] = 0.005
            p["sway_phase"] = sp
            p["sway_lag"] = 0.42
            p["head_tilt"] += 0.042 * nx + 0.010 * math.sin(sp - 0.3)
            p["head_nod"] = 0.016 * ny + 0.003 * breath
            p["gx"] = 0.034 * nx
            p["gy"] = 0.022 * ny
            return p

        if state == "money":
            # 查看余额：从容温和的喜悦轻晃与捧金元宝呼吸
            u = (t % 3.6) / 3.6
            bounce = math.sin(math.pi * u) ** 1.25
            swp = TWO_PI * t / 4.6
            stretch = 0.011 * (2.0 * bounce - 1.0)
            p["ty"] -= 0.012 * bounce
            p["sy"] *= (1.0 + stretch)
            p["sx"] *= (1.0 - 0.50 * stretch)
            p["ang"] += 0.013 * math.sin(swp)
            p["sway_amp"] = 0.007
            p["sway_phase"] = swp
            p["sway_lag"] = 0.38
            p["head_tilt"] += 0.016 * math.sin(swp - 0.25)
            p["breath"] = math.sin(TWO_PI * t / 3.8)
            p["breath_chest"] = 0.010
            p["breath_lift"] = 0.005
            return p

        return p

    @classmethod
    def _disp(cls, u, v, m):
        cx = cls.CX
        fy = cls.FEET_Y
        h_up = (0.95 - v) / 0.90
        if h_up < 0.0:
            h_up = 0.0
        elif h_up > 1.0:
            h_up = 1.0

        w_spine = _smooth_range(v, 0.95, 0.14)
        w_head = _smooth_range(v, 0.44, 0.24)
        w_sh = _smooth_range(v, 0.72, 0.34)

        du = u - cx
        dv_c = v - 0.50
        w_chest = math.exp(-(du * du / 0.08 + dv_c * dv_c / 0.035))

        br = m["breath"]
        lx = m["breath_chest"] * br * du * w_chest
        ly = m["breath_chest"] * 0.8 * br * dv_c * w_chest - m["breath_lift"] * br * w_sh

        if m["sway_amp"] != 0.0:
            lx += m["sway_amp"] * w_spine * math.sin(m["sway_phase"] - m["sway_lag"] * h_up)

        ht = m["head_tilt"]
        if ht != 0.0:
            c_h = math.cos(ht)
            s_h = math.sin(ht)
            nx = u - cx
            ny = v - cls.NECK_Y
            lx += w_head * (nx * c_h - ny * s_h - nx)
            ly += w_head * (nx * s_h + ny * c_h - ny)
        if m["head_nod"] != 0.0:
            ly += w_head * m["head_nod"]

        gx, gy = m["gx"], m["gy"]
        if gx != 0.0 or gy != 0.0:
            dv_f = v - 0.23
            w_face = math.exp(-(du * du / 0.15 + dv_f * dv_f / 0.10))
            w_gaze = 0.55 * w_face + 0.45 * w_head
            lx += gx * w_gaze + 0.35 * gx * w_spine
            ly += gy * w_gaze

        px = cx + (u + lx - cx) * m["sx"]
        py = fy + (v + ly - fy) * m["sy"]
        ang = m["ang"]
        if ang != 0.0:
            ca = math.cos(ang)
            sa = math.sin(ang)
            rx = px - cx
            ry = py - fy
            px = cx + rx * ca - ry * sa
            py = fy + rx * sa + ry * ca
        px += m["tx"]
        py += m["ty"]
        return px - u, py - v

    def _get_poof_frame(self, to_beast: bool, idx: int):
        """单帧按需缓存变身烟云（单帧耗时 <3ms，彻底消除首次切换时一次性渲染 32 帧造成的 ~250ms 鼠标卡顿！）。"""
        n = self.POOF_STEPS
        idx = min(n - 1, max(0, int(idx)))
        key = (self.size, bool(to_beast), idx)
        hit = self._poof_frames.get(key)
        if hit is not None:
            return hit
        w_p = max(48, int(round(self.size * 1.12)))
        im = _poof_cloud_frame(w_p, idx / max(1, n - 1), to_beast=bool(to_beast))
        self._poof_frames[key] = im
        return im

    def _fx_cache(self, fx_key):
        key = (fx_key, self.size)
        hit = self.fx.get(key)
        if hit is not None:
            return hit
        s = self.size
        if fx_key == "idle_bubble":
            # 仅缓存 3 帧基础气泡点位（耗时仅原来的 1/16），按需做轻量淡入淡出
            w, h = max(8, int(s * 0.32)), max(6, int(s * 0.22))
            base3 = [_thought_bubble(w, h, d, 1.0) for d in range(3)]
            n = 15
            frames = [
                _fade(base3[i % 3], min(1.0, i / 2.0, (n - 1 - i) / 2.5))
                for i in range(n)
            ]
            data = (3.6, n, frames)
        elif fx_key == "idle_fish":
            w, h = max(10, int(s * 0.30)), max(8, int(s * 0.22))
            n = 14
            frames = [
                _sleep_badge(w, h, i * 2, min(1.0, i / 2.5, (n - 1 - i) / 3.0))
                for i in range(n)
            ]
            data = (3.2, n, frames)
        elif fx_key == "observe_glint":
            r = s * 0.082
            n = 14
            frames = [
                _fade(_star(r * (0.55 + 0.45 * math.sin(math.pi * i / n)), "#fff7cc"),
                      math.sin(math.pi * i / n) ** 0.6)
                for i in range(n)
            ]
            data = (2.4, n, frames)
        elif fx_key == "work_orbit":
            r = s * 0.048
            n = 16
            frames = [
                _fade(_leaf_spark(r * (0.75 + 0.25 * math.sin(TWO_PI * i / n))),
                      0.78 + 0.22 * math.sin(TWO_PI * i / n))
                for i in range(n)
            ]
            data = (1.4, n, frames)
        elif fx_key == "money_stars":
            r = s * 0.050
            n = 16
            frames = [
                _fade(_star(r * (0.6 + 0.4 * math.sin(math.pi * i / n)), GOLD),
                      math.sin(math.pi * i / n) ** 0.5)
                for i in range(n)
            ]
            data = (1.5, n, frames)
        elif fx_key == "startle_bang":
            bh = max(14, int(round(s * 0.22)))
            n = 12
            base_bang = _bang_badge(bh)
            frames = [
                _fade(base_bang, min(1.0, i / 2.0, max(0.0, (n - 1 - i) / 3.0)))
                for i in range(n)
            ]
            data = (1.8, n, frames)
        elif fx_key in ("poof_to_beast", "poof_to_human"):
            to_b = fx_key == "poof_to_beast"
            frames = [self._get_poof_frame(to_b, i) for i in range(self.POOF_STEPS)]
            data = (1.0, self.POOF_STEPS, frames)
        else:
            data = None
        self.fx[key] = data
        return data

    def _pick_subframe(self, state, t):
        """按动作周期返回当前应展示的真实多帧动态贴图：待机形态切入后先无聊约 3.4s 再开始做动作！"""
        def _has(k):
            return k in self.masters

        if state in self.IDLE_CYCLE:
            if t < self.BORED_LEAD_S:
                return state
            act_t = t - self.BORED_LEAD_S
        else:
            act_t = t

        if state == "idle":
            # 趴卧黑猫放慢后的慵懒哈欠节奏
            u = act_t % 9.2
            if 3.0 <= u < 5.6 and _has("idle_yawn_2"):
                return "idle_yawn_2"
            return "idle"
        if state == "idle_sit":
            u = act_t % 9.5
            if 3.0 <= u < 5.5 and _has("idle_sit_yawn"):
                return "idle_sit_yawn"
            return "idle_sit"
        if state == "idle_depleted":
            # 白发叶问咏春三连招：从容放慢的三段式架势 -> 冲拳 -> 摊手换势
            u = act_t % 4.5
            if u < 1.5:
                return "idle_depleted"
            if u < 3.0 and _has("idle_wushu_2"):
                return "idle_wushu_2"
            if _has("idle_wushu_3"):
                return "idle_wushu_3"
            return "idle_depleted"
        if state == "idle_white_tee":
            return "idle_white_tee_2" if ((act_t % 4.8) >= 2.2 and _has("idle_white_tee_2")) else "idle_white_tee"
        if state == "idle_white_hoodie":
            return "idle_white_hoodie_2" if ((act_t % 4.8) >= 2.2 and _has("idle_white_hoodie_2")) else "idle_white_hoodie"
        if state == "idle_black_casual":
            return "idle_black_casual_2" if ((act_t % 5.0) >= 2.3 and _has("idle_black_casual_2")) else "idle_black_casual"
        if state == "idle_hoodie":
            return "idle_hoodie_2" if ((act_t % 5.0) >= 2.3 and _has("idle_hoodie_2")) else "idle_hoodie"
        if state == "idle_snack":
            return "idle_snack_2" if ((act_t % 4.0) >= 1.8 and _has("idle_snack_2")) else "idle_snack"
        if state == "watch":
            return "watch_2" if ((act_t % 3.8) >= 1.8 and _has("watch_2")) else "watch"
        if state == "observe":
            return "observe_2" if ((act_t % 4.2) >= 2.1 and _has("observe_2")) else "observe"
        if state == "money":
            return "money_2" if ((act_t % 4.4) >= 2.2 and _has("money_2")) else "money"
        return state

    def _disp_grid_np(self, u, v, basis, m):
        """C 层 numpy 向量化网格位移计算（单帧 <0.15ms 且释放 GIL，取代原来 330 次纯 Python 循环）。"""
        _, _, h_up, w_spine, w_head, w_sh, du, dv_c, w_chest, ny_neck, w_gaze = basis
        br = m["breath"]
        lx = (m["breath_chest"] * br) * du * w_chest
        ly = (m["breath_chest"] * 0.8 * br) * dv_c * w_chest - (m["breath_lift"] * br) * w_sh

        if m["sway_amp"] != 0.0:
            lx = lx + m["sway_amp"] * w_spine * _np.sin(m["sway_phase"] - m["sway_lag"] * h_up)

        ht = m["head_tilt"]
        if ht != 0.0:
            c_h = math.cos(ht)
            s_h = math.sin(ht)
            lx = lx + w_head * (du * c_h - ny_neck * s_h - du)
            ly = ly + w_head * (du * s_h + ny_neck * c_h - ny_neck)
        if m["head_nod"] != 0.0:
            ly = ly + w_head * m["head_nod"]

        gx, gy = m["gx"], m["gy"]
        if gx != 0.0 or gy != 0.0:
            lx = lx + gx * w_gaze + (0.35 * gx) * w_spine
            ly = ly + gy * w_gaze

        px = self.CX + (u + lx - self.CX) * m["sx"]
        py = self.FEET_Y + (v + ly - self.FEET_Y) * m["sy"]
        ang = m["ang"]
        if ang != 0.0:
            ca = math.cos(ang)
            sa = math.sin(ang)
            rx = px - self.CX
            ry = py - self.FEET_Y
            px = self.CX + rx * ca - ry * sa
            py = self.FEET_Y + rx * sa + ry * ca
        px = px + m["tx"]
        py = py + m["ty"]
        return px - u, py - v

    def _compose(self, state, now, morph_scale=1.0, morph_lift=0.0):
        s = self.size
        w, h, lm, tm = layout(s)
        res_state = self._resolve(state)
        t = now - self.entered.get(state, now)
        sub_state = self._pick_subframe(res_state, t)
        src = self._get_small(sub_state) or self._get_small(res_state)
        if src is None:
            return Image.new("RGBA", (w, h), (0, 0, 0, 0))

        m = self._motion_params(res_state, t, now)
        if morph_scale != 1.0:
            m["sx"] *= morph_scale
            m["sy"] *= morph_scale
        if morph_lift != 0.0:
            m["ty"] += morph_lift

        nx, ny = self.MESH_COLS, self.MESH_ROWS
        if not self._uv_grid:
            self._build_uv_basis(s)

        if self._uv_basis is not None and _np is not None:
            u0, v0 = self._uv_basis[0], self._uv_basis[1]
            dx1, dy1 = self._disp_grid_np(u0, v0, self._uv_basis, m)
            u1, v1 = u0 - dx1, v0 - dy1
            du1 = u1 - self.CX
            dv1_c = v1 - 0.50
            # 二阶修正直接使用位移后近似，保持完全一致的形变精度
            sx_px = ((u0 - dx1) * s + 2.0).tolist()
            sy_px = ((v0 - dy1) * s + 2.0).tolist()
            boxes = self._quad_boxes
            mesh = []
            k = 0
            for j in range(ny):
                rx0, ry0 = sx_px[j], sy_px[j]
                rx1, ry1 = sx_px[j + 1], sy_px[j + 1]
                for i in range(nx):
                    mesh.append((
                        boxes[k],
                        (rx0[i], ry0[i], rx1[i], ry1[i], rx1[i + 1], ry1[i + 1], rx0[i + 1], ry0[i + 1]),
                    ))
                    k += 1
        else:
            pts = []
            for j in range(ny + 1):
                row_uv = self._uv_grid[j]
                row = []
                for i in range(nx + 1):
                    ux, vy = row_uv[i]
                    dx1, dy1 = self._disp(ux, vy, m)
                    dx2, dy2 = self._disp(ux - dx1, vy - dy1, m)
                    row.append(((ux - dx2) * s + 2.0, (vy - dy2) * s + 2.0))
                pts.append(row)

            mesh = []
            for j in range(ny):
                y0, y1 = int(j * h / ny), int((j + 1) * h / ny)
                r0, r1 = pts[j], pts[j + 1]
                for i in range(nx):
                    x0, x1 = int(i * w / nx), int((i + 1) * w / nx)
                    u00, v00 = r0[i]
                    u01, v01 = r1[i]
                    u11, v11 = r1[i + 1]
                    u10, v10 = r0[i + 1]
                    mesh.append(((x0, y0, x1, y1), (u00, v00, u01, v01, u11, v11, u10, v10)))

        resample = Image.Resampling.BILINEAR
        canvas = src.transform((w, h), Image.Transform.MESH, mesh, resample=resample).convert("RGBA")
        if morph_scale > 0.72:
            self._draw_fx(canvas, res_state, t, now, lm, tm, m)
        return canvas

    def _draw_fx(self, canvas, state, t, now, lm, tm, m):
        s = self.size
        # 左侧文字气泡显示期间，绝不同时出现右侧无聊气泡或小鱼干气泡；
        # 白发打拳等武术动作态本身已在摆架势，绝不显示“...”无聊气泡；
        # 其余待机态仅在刚切入的无聊阶段显示“...”，进入动作后立即消失；
        # 兽态小黑猫的小鱼干气泡严格与打哈欠窗口同步，打完哈欠立刻消失。
        if state in self.IDLE_CYCLE and not self.has_speech_bubble:
            bb = self._bboxes.get(state)
            left_x = bb[0] if bb else 0.24
            top_y = bb[1] if bb else (0.40 if state in ("idle", "idle_sit") else 0.12)
            right_x = bb[2] if bb else 0.74
            # 无聊“...”气泡统一出现在角色左上角头部附近（与练功/对话文字气泡方位一致，不再一边高一边低！）
            if state not in ("idle_depleted", "idle_white_tee", "idle_white_hoodie") and 0.25 <= t < self.BORED_LEAD_S:
                u = (t - 0.25) / max(0.1, self.BORED_LEAD_S - 0.25)
                _, count, frames = self._fx_cache("idle_bubble")
                im = frames[int(u * count) % count]
                anchor_x = max(-0.06, left_x - 0.18)
                anchor_y = max(-0.20, top_y - 0.12)
                dx, dy = self._disp(max(0.05, left_x), max(0.05, top_y), m)
                fy = -0.010 * s * math.sin(math.pi * u)
                px = max(2.0, lm + (anchor_x + dx) * s)
                py = max(2.0, tm + (anchor_y + dy) * s + fy)
                self._paste(canvas, im, px, py)
            elif state in ("idle", "idle_sit") and t >= self.BORED_LEAD_S:
                act_t = t - self.BORED_LEAD_S
                if state == "idle":
                    u = act_t % 9.2
                    yawn_span = (3.0, 5.6)
                else:
                    u = act_t % 9.5
                    yawn_span = (3.0, 5.5)
                if yawn_span[0] <= u < yawn_span[1]:
                    prog = (u - yawn_span[0]) / (yawn_span[1] - yawn_span[0])
                    _, count, frames = self._fx_cache("idle_fish")
                    im = frames[int(prog * count) % count]
                    anchor_x = min(0.76, max(0.64, right_x + 0.01))
                    anchor_y = max(-0.18, top_y - 0.14)
                    dx, dy = self._disp(anchor_x, max(0.05, top_y), m)
                    fy = -0.012 * s * math.sin(math.pi * prog)
                    self._paste(canvas, im, lm + (anchor_x + dx) * s, tm + (anchor_y + dy) * s + fy)
        elif state == "startle":
            if t < 1.8:
                _, sc_cnt, sframes = self._fx_cache("startle_bang")
                im = sframes[int(t / 1.8 * sc_cnt) % sc_cnt]
                dx, dy = self._disp(0.75, 0.36, m)
                hop = -0.03 * s * math.sin(math.pi * min(1.0, t / 0.45))
                self._paste(canvas, im, lm + (0.75 + dx) * s, tm + (0.36 + dy) * s + hop, centre=True)
        elif state in self.WORK_CYCLE:
            _, count, frames = self._fx_cache("observe_glint")
            phase = t % 2.4
            if phase < 0.9:
                im = frames[int(phase / 0.9 * count) % count]
                dx, dy = self._disp(0.24, 0.22, m)
                self._paste(canvas, im, lm + (0.24 + dx) * s, tm + (0.22 + dy) * s, centre=True)
            if self.working:
                _, wc, wframes = self._fx_cache("work_orbit")
                idx = int((t % 1.4) / 1.4 * wc) % wc
                for k in range(3):
                    ang = TWO_PI * (t * 0.95 + k / 3.0)
                    ox = 0.50 + 0.25 * math.cos(ang)
                    oy = 0.34 + 0.11 * math.sin(ang)
                    dx, dy = self._disp(ox, oy, m)
                    self._paste(canvas, wframes[(idx + k * 7) % wc], lm + (ox + dx) * s, tm + (oy + dy) * s, centre=True)
        elif state == "money":
            _, count, frames = self._fx_cache("money_stars")
            idx = int((t % 2.4) / 2.4 * count) % count
            spots = ((0.22, 0.36), (0.78, 0.36), (0.20, 0.18), (0.80, 0.18), (0.50, 0.05), (0.76, 0.56))
            for j, (fx, fy) in enumerate(spots):
                im = frames[(idx + j * 5) % count]
                dx, dy = self._disp(fx, fy, m)
                self._paste(canvas, im, lm + (fx + dx) * s, tm + (fy + dy) * s, centre=True)

        # 回答完成或摸摸头时的竹叶/金星欢庆撒花
        if now < self._happy_until:
            _, wc, wframes = self._fx_cache("work_orbit")
            _, mc, mframes = self._fx_cache("money_stars")
            hp = min(1.0, max(0.0, (1.15 - (self._happy_until - now)) / 1.15))
            for k in range(4):
                ang = TWO_PI * k / 4.0 + hp * 2.0
                fx = 0.50 + math.cos(ang) * (0.24 + 0.12 * hp)
                fy = 0.26 + math.sin(ang) * 0.12 - 0.14 * hp
                im = mframes[int(hp * mc) % mc] if k % 2 == 0 else wframes[int(hp * wc) % wc]
                self._paste(canvas, im, lm + fx * s, tm + fy * s, centre=True)

    @staticmethod
    def _paste(canvas, im, x, y, centre=False):
        if centre:
            x -= im.size[0] / 2.0
            y -= im.size[1] / 2.0
        x, y = int(round(x)), int(round(y))
        if x < 0 or y < 0 or x + im.size[0] > canvas.size[0] or y + im.size[1] > canvas.size[1]:
            return
        canvas.alpha_composite(im, (x, y))

    # ------------------------------------------------------------ 渲染循环（含 1 秒非渐变变身）
    def _render(self, now):
        if self.prev is not None:
            raw_p = ((now - self.t_switch) / self.dur) if self.dur else 1.0
            if raw_p >= 1.0:
                self.prev = None
                self._switch_from_rgba = None
                out = self._compose(self.cur, now)
            elif self._is_beast(self.prev) != self._is_beast(self.cur):
                to_beast = self._is_beast(self.cur)
                if raw_p < 0.40:
                    k = _smoothstep(raw_p / 0.40)
                    sc_a = 1.0 - 0.58 * (k ** 1.35)
                    lift_a = 0.04 * math.sin(math.pi * k) if to_beast else -0.02 * k
                    out = self._compose(self.prev, now, morph_scale=sc_a, morph_lift=lift_a)
                elif raw_p < 0.50:
                    w, h, _, _ = layout(self.size)
                    out = Image.new("RGBA", (w, h), (0, 0, 0, 0))
                else:
                    k = (raw_p - 0.50) / 0.50
                    c1, c3 = 1.65, 2.65
                    km = k - 1.0
                    ease = 1.0 + c3 * (km ** 3) + c1 * (km ** 2)
                    sc_b = max(0.45, 0.56 + 0.44 * ease)
                    lift_b = -0.068 * math.sin(math.pi * min(1.0, k * 1.18)) * (1.0 - k)
                    out = self._compose(self.cur, now, morph_scale=sc_b, morph_lift=lift_b)

                # 按需单帧生成烟云，绝不在切换瞬间一次性生成整套 32 帧阻塞鼠标
                n_poof = self.POOF_STEPS
                p_idx = min(n_poof - 1, max(0, int(raw_p * n_poof)))
                poof_im = self._get_poof_frame(to_beast, p_idx)
                w, h, lm, tm = layout(self.size)
                px = max(0, int(round((w - poof_im.width) * 0.5)))
                py = max(0, int(round(tm + self.size * 0.97 - poof_im.height)))
                if raw_p < 0.50:
                    out.alpha_composite(poof_im, (px, py))
                else:
                    bg_poof = Image.new("RGBA", out.size, (0, 0, 0, 0))
                    bg_poof.alpha_composite(poof_im, (px, py))
                    out = Image.alpha_composite(bg_poof, out)
            else:
                p = _smoothstep(raw_p)
                b = self._compose(self.cur, now)
                b_pre = b.convert("RGBa")
                # 直接复用切换起始帧快照做 C 层混合，省去每帧双倍 _compose 变形开销！
                a_pre = self._switch_from_rgba
                if a_pre is None or a_pre.size != b_pre.size:
                    a_pre = self._compose(self.prev, now).convert("RGBa")
                    self._switch_from_rgba = a_pre
                out = Image.blend(a_pre, b_pre, p).convert("RGBA")
        else:
            out = self._compose(self.cur, now)

        self.last = out
        # 延迟到真正发生鼠标悬停/点击检测 alpha_at 时再提取通道，省去每帧全图拷贝
        self.last_alpha = None
        return out

    def _ensure_dib(self, w, h):
        if self._dib is not None and self._dib[0] == (w, h):
            return self._dib
        self._free_dib()
        hdc = user32.GetDC(None)
        bmi = BITMAPINFO()
        bmi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
        bmi.bmiHeader.biWidth = w
        bmi.bmiHeader.biHeight = -h
        bmi.bmiHeader.biPlanes = 1
        bmi.bmiHeader.biBitCount = 32
        bits = ctypes.c_void_p()
        hbmp = gdi32.CreateDIBSection(hdc, ctypes.byref(bmi), 0, ctypes.byref(bits), None, 0)
        user32.ReleaseDC(None, hdc)
        if not hbmp or not bits.value:
            raise OSError("CreateDIBSection failed")
        mdc = gdi32.CreateCompatibleDC(None)
        gdi32.SelectObject(mdc, hbmp)
        self._dib = ((w, h), hbmp, mdc, bits)
        return self._dib

    def _free_dib(self):
        if self._dib is None:
            return
        _, hbmp, mdc, _ = self._dib
        try:
            gdi32.DeleteDC(mdc)
            gdi32.DeleteObject(hbmp)
        except Exception:
            pass
        self._dib = None

    def _push(self, img):
        if not self.hwnd:
            self.hwnd = user32.GetAncestor(int(self.win.winfo_id()), 2)
            if not self.hwnd:
                return
            style = user32.GetWindowLongPtrW(self.hwnd, GWL_EXSTYLE)
            user32.SetWindowLongPtrW(self.hwnd, GWL_EXSTYLE, style | WS_EX_LAYERED)
        rc = wintypes.RECT()
        if not user32.GetClientRect(self.hwnd, ctypes.byref(rc)):
            return
        w, h = rc.right - rc.left, rc.bottom - rc.top
        if w != img.size[0] or h != img.size[1]:
            return
        _, _, mdc, bits = self._ensure_dib(w, h)
        # 一次完成预乘 alpha + BGRA 重排，省去 split/merge 两次全图遍历
        data = img.convert("RGBa").tobytes("raw", "BGRa")
        ctypes.memmove(bits, data, len(data))
        size = wintypes.SIZE(w, h)
        src = wintypes.POINT(0, 0)
        blend = BLENDFUNCTION(0, 0, 255, 1)
        user32.UpdateLayeredWindow(self.hwnd, None, None, ctypes.byref(size), mdc,
                                   ctypes.byref(src), 0, ctypes.byref(blend), ULW_ALPHA)

    def set_active(self, active: bool) -> None:
        """主窗口最小化、桌宠成为主角时全速；主窗口在前台时降频，避免拖慢系统鼠标。"""
        self.active = bool(active)

    def _frame_interval(self, now) -> int:
        # 仅当用户正在直接悬停/点击桌宠本身时才用 30fps；
        # 主窗口在前台进行划词问答时（not self.active）即使 working=True 也保持低频（100ms），100% 让路给系统鼠标与流式回答！
        if self.hovering or self.overlay is not None:
            return self.FRAME_MS
        if not self.active:
            return self.LOW_FRAME_MS
        if self.working or self.prev is not None:
            return self.IDLE_SWITCH_MS
        return self.IDLE_FRAME_MS

    def _start_render_thread(self):
        if self._render_thread is not None and self._render_thread.is_alive():
            return
        self._render_stop = threading.Event()
        self._render_thread = threading.Thread(target=self._render_loop, daemon=True)
        self._render_thread.start()

    def _render_loop(self):
        """后台低优先级渲染线程：主动降级 OS 线程优先级并留足 GIL 让出窗口，优先保证系统鼠标绝对丝滑。"""
        try:
            k32 = ctypes.windll.kernel32
            k32.SetThreadPriority(k32.GetCurrentThread(), -1)  # THREAD_PRIORITY_BELOW_NORMAL
        except Exception:
            pass
        while True:
            stop_evt = self._render_stop
            if stop_evt is None or stop_evt.is_set():
                return
            started = time.monotonic()
            try:
                with self._state_lock:
                    self._step(started)
                    img = self._render(started)
                with self._frame_lock:
                    self._pending = img
            except Exception:
                self._err += 1
                if self._err <= 2 and self.log:
                    try:
                        self.log()
                    except Exception:
                        pass
                if self._err > 60:
                    return
            elapsed = int((time.monotonic() - started) * 1000)
            interval = self._frame_interval(time.monotonic())
            # 强制每帧至少让出 12ms 时间片给系统鼠标钩子（WH_MOUSE_LL）与主线程，彻底杜绝切换/问答时卡鼠标
            stop_evt.wait(max(0.012, (interval - elapsed) / 1000.0))

    def render_once(self):
        """主线程同步渲染一帧（缩放等需要立即出图的场景）。"""
        with self._state_lock:
            now = time.monotonic()
            self._step(now)
            return self._render(now)

    def start(self):
        if self._after is None:
            self._last_t = time.monotonic()
            self._start_render_thread()
            self._tick()

    def stop(self):
        self._cancel_prewarm()
        if self._render_stop is not None:
            self._render_stop.set()
        if self._render_thread is not None:
            self._render_thread.join(timeout=1.0)
            self._render_thread = None
        self._render_stop = None
        if self._after is not None:
            try:
                self.win.after_cancel(self._after)
            except Exception:
                pass
            self._after = None
        with self._frame_lock:
            self._pending = None
        self._free_dib()

    def destroy(self):
        self.stop()
        self.last = None
        self.last_alpha = None
        self.masters = {}
        self.small = {}
        self.fx = {}
        self._uv_grid = []
        self._uv_basis = None
        self._quad_boxes = []
        self._poof_frames = {}
        self._switch_from_rgba = None

    def _tick(self):
        self._after = None
        with self._frame_lock:
            img = self._pending
            self._pending = None
        if img is not None:
            try:
                self._push(img)
            except Exception:
                self._err += 1
                if self._err <= 2 and self.log:
                    try:
                        self.log()
                    except Exception:
                        pass
                if self._err > 60:
                    return
        interval = self._frame_interval(time.monotonic())
        try:
            self._after = self.win.after(max(1, interval), self._tick)
        except Exception:
            pass
