# -*- coding: utf-8 -*-
"""
手写稿渲染引擎 — 纯本地跨平台实现
把文本 / Word / PDF 渲染成自然手写稿纸图像、PDF、ZIP 或 Word (.docx)。
无页数限制、无水印、72~1200dpi 任意输出，内置开源中英文手写字体与手绘数学逻辑符号。

依赖：Pillow + numpy（.docx 读写无需 python-docx，纯标准库即可）
"""
from __future__ import annotations

import io
import math
import os
import random
import re
import struct
import subprocess
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT_DIR = os.path.dirname(os.path.abspath(__file__))
BUNDLED_FONTS = os.path.join(ROOT_DIR, "fonts")
WIN_FONTS = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")

FONT_MAP = {
    "jason1":      ("清松手写体1（推荐·0.5mm中性笔）", ["JasonHandwriting1-Regular.ttf"]),
    "yozai":       ("悠哉手写体（推荐·学生硬笔）",   ["Yozai-Regular.ttf"]),
    "longcang":    ("龙藏手写体（毛笔行书·内置）",   ["LongCang-Regular.ttf"]),
    "zhimangxing": ("芝麻行书（内置）",               ["ZhiMangXing-Regular.ttf"]),
    "xingkai":     ("华文行楷",                       ["STXINGKA.TTF", "simkai.ttf", "JasonHandwriting1-Regular.ttf"]),
    "kai":         ("楷体",                           ["simkai.ttf", "STKAITI.TTF", "Yozai-Regular.ttf"]),
    "shuti":       ("方正舒体",                       ["FZSTK.TTF", "simkai.ttf", "ZhiMangXing-Regular.ttf"]),
    "yaoti":       ("方正姚体",                       ["FZYTK.TTF", "simkai.ttf", "Yozai-Regular.ttf"]),
    "xinwei":      ("华文新魏",                       ["STXINWEI.TTF", "simkai.ttf", "ZhiMangXing-Regular.ttf"]),
    "lishu":       ("隶书",                           ["SIMLI.TTF", "STLITI.TTF", "LongCang-Regular.ttf"]),
    "fangsong":    ("仿宋",                           ["simfang.ttf", "Yozai-Regular.ttf"]),
    "youyuan":     ("幼圆",                           ["SIMYOU.TTF", "msyh.ttc", "Yozai-Regular.ttf"]),
    "hupo":        ("华文琥珀",                       ["STHUPO.TTF", "simkai.ttf", "ZhiMangXing-Regular.ttf"]),
    "caiyun":      ("华文彩云",                       ["STCAIYUN.TTF", "simkai.ttf", "LongCang-Regular.ttf"]),
    "zhongsong":   ("华文中宋",                       ["STZHONGS.TTF", "simsun.ttc", "Yozai-Regular.ttf"]),
    "song":        ("宋体",                           ["simsun.ttc", "NotoSerifCJK-Regular.ttc", "Yozai-Regular.ttf"]),
    "hei":         ("黑体",                           ["simhei.ttf", "msyh.ttc", "NotoSansCJK-Regular.ttc", "Yozai-Regular.ttf"]),
    "en_script":   ("英文手写（Kalam·内置）",         ["Kalam-Regular.ttf", "segoesc.ttf", "Inkfree.ttf"]),
    "en_ink":      ("Ink Free",                       ["Inkfree.ttf", "Kalam-Regular.ttf", "segoesc.ttf"]),
}

# key -> (中文名, 宽, 高, 样式, 线色)  尺寸为 300dpi 基准
PAPER_MAP = {
    "desk_notebook": ("实拍本子（桌面俯拍）", 2480, 3508, "desk_notebook", (150, 152, 158)),
    "hw_pad":        ("横线作业纸（扫描质感）", 2480, 3508, "hw_pad",        (66, 68, 74)),
    "a4p":           ("A4 纵向",                2480, 3508, "ruled",         (170, 192, 222)),
    "a4l":     ("A4 横向",                3508, 2480, "ruled",   (170, 192, 222)),
    "b5p":     ("B5 纵向",                2079, 2953, "ruled",   (170, 192, 222)),
    "b5l":     ("B5 横向",                2953, 2079, "ruled",   (170, 192, 222)),
    "a3p":     ("A3 纵向",                3508, 4961, "ruled",   (170, 192, 222)),
    "a3l":     ("A3 横向",                4961, 3508, "ruled",   (170, 192, 222)),
    "blank":   ("纯白纸",                 2480, 3508, "plain",   None),
    "ruled":   ("单横线",                 2480, 3508, "ruled",   (152, 178, 216)),
    "redline": ("单红线信稿纸",           2480, 3508, "redline", (214, 128, 128)),
    "grid400": ("方格稿纸400",            2480, 3508, "grid",    (184, 200, 224)),
    "craft":   ("草稿纸实拍",             2240, 2988, "craft",   (170, 192, 222)),
}

BASE_DPI = 300.0
_CONFUSABLE = "的地得在了是有和就不人都一上下来去时说要会着没好几看过又还能为以于自之其己巳已未末干千"
_FONT_CACHE: dict = {}
_CMAP_CACHE: Dict[str, set] = {}
_SYSTEM_FONT_INDEX: Optional[Dict[str, str]] = None

HANDDRAWN_SYMS = set("∀∃¬∧∨→↔⇔=()")
CIRCLED_MAP = {chr(0x2460 + i): str(i + 1) for i in range(16)}  # ①..⑯ -> "1".."16"

_NO_LINE_START = "。，、；：？！）】》」』”’…—·%‰℃)"
_NO_LINE_END = "（【《「『“‘("


# ------------------------------------------------------------ 跨平台字体查找
def _build_font_index() -> Dict[str, str]:
    global _SYSTEM_FONT_INDEX
    if _SYSTEM_FONT_INDEX is not None:
        return _SYSTEM_FONT_INDEX
    idx: Dict[str, str] = {}
    search_dirs = [
        BUNDLED_FONTS,
        WIN_FONTS,
        "/usr/share/fonts",
        "/usr/local/share/fonts",
        os.path.expanduser("~/.local/share/fonts"),
        os.path.expanduser("~/.fonts"),
        "/Library/Fonts",
        "/System/Library/Fonts",
        os.path.expanduser("~/Library/Fonts"),
    ]
    for root_dir in search_dirs:
        if not root_dir or not os.path.isdir(root_dir):
            continue
        for dp, _dn, fns in os.walk(root_dir):
            for fn in fns:
                low = fn.lower()
                if low.endswith((".ttf", ".otf", ".ttc")) and low not in idx:
                    idx[low] = os.path.join(dp, fn)
    _SYSTEM_FONT_INDEX = idx
    return idx


def _find_font_file(candidates: List[str]) -> Optional[str]:
    # 优先检查内置 fonts/ 目录和 Windows 字体目录
    for c in candidates:
        for base in (BUNDLED_FONTS, WIN_FONTS):
            p = os.path.join(base, c)
            if os.path.isfile(p):
                return p
    idx = _build_font_index()
    for c in candidates:
        hit = idx.get(c.lower())
        if hit and os.path.isfile(hit):
            return hit
    return None


def _font_path(key: str) -> str:
    cands = FONT_MAP.get(key, FONT_MAP["longcang"])[1]
    hit = _find_font_file(cands)
    if hit:
        return hit
    fallback = _find_font_file([
        "LongCang-Regular.ttf",
        "ZhiMangXing-Regular.ttf",
        "simkai.ttf",
        "simsun.ttc",
        "msyh.ttc",
        "NotoSansCJK-Regular.ttc",
        "NotoSerifCJK-Regular.ttc",
        "wqy-zenhei.ttc",
        "wqy-microhei.ttc",
        "PingFang.ttc",
        "arial.ttf",
    ])
    if fallback:
        return fallback
    raise RuntimeError("系统未找到可用中文字体，请确认 fonts/ 目录包含字体文件")


def _kalam_path() -> Optional[str]:
    return _find_font_file(["Kalam-Regular.ttf", "Inkfree.ttf", "segoesc.ttf"])


def _cjk_fallback_path() -> str:
    hit = _find_font_file([
        "NotoSansCJK-Regular.ttc",
        "wqy-zenhei.ttc",
        "wqy-microhei.ttc",
        "simsun.ttc",
        "msyh.ttc",
        "PingFang.ttc",
        "LongCang-Regular.ttf",
    ])
    return hit or _font_path("longcang")


def _load_font_path(path: str, size: int) -> ImageFont.FreeTypeFont:
    k = (path, size)
    f = _FONT_CACHE.get(k)
    if f is None:
        f = ImageFont.truetype(path, max(6, int(size)))
        if len(_FONT_CACHE) > 600:
            _FONT_CACHE.clear()
        _FONT_CACHE[k] = f
    return f


def _load_font(key: str, size: int) -> ImageFont.FreeTypeFont:
    return _load_font_path(_font_path(key), size)


def load_ttf_cmap(path: str) -> set:
    """读取 TTF/OTF cmap 表支持的 Unicode 码点集合（纯标准库）。"""
    if path in _CMAP_CACHE:
        return _CMAP_CACHE[path]
    codepoints: set = set()
    try:
        with open(path, "rb") as f:
            data = f.read()
        if data[:4] == b"ttcf":
            # TTC 容器：取第 0 个字体偏移
            off0 = struct.unpack(">I", data[12:16])[0]
        else:
            off0 = 0
        num_tables = struct.unpack(">H", data[off0 + 4 : off0 + 6])[0]
        cmap_offset = None
        for i in range(num_tables):
            off = off0 + 12 + i * 16
            if data[off : off + 4] == b"cmap":
                cmap_offset = struct.unpack(">I", data[off + 8 : off + 12])[0]
                break
        if cmap_offset is not None:
            num_sub = struct.unpack(">H", data[cmap_offset + 2 : cmap_offset + 4])[0]
            for i in range(num_sub):
                rec_off = cmap_offset + 4 + i * 8
                _pid, _eid, sub_rel = struct.unpack(">HHI", data[rec_off : rec_off + 8])
                sub_off = cmap_offset + sub_rel
                fmt = struct.unpack(">H", data[sub_off : sub_off + 2])[0]
                if fmt == 4:
                    seg_count = struct.unpack(">H", data[sub_off + 6 : sub_off + 8])[0] // 2
                    end_codes = struct.unpack(f">{seg_count}H", data[sub_off + 14 : sub_off + 14 + seg_count * 2])
                    start_off = sub_off + 16 + seg_count * 2
                    start_codes = struct.unpack(f">{seg_count}H", data[start_off : start_off + seg_count * 2])
                    for s, e in zip(start_codes, end_codes):
                        if s == 0xFFFF and e == 0xFFFF:
                            break
                        for cp in range(s, e + 1):
                            codepoints.add(cp)
                elif fmt == 12:
                    n_groups = struct.unpack(">I", data[sub_off + 12 : sub_off + 16])[0]
                    for g in range(n_groups):
                        goff = sub_off + 16 + g * 12
                        s, e, _ = struct.unpack(">III", data[goff : goff + 12])
                        for cp in range(s, e + 1):
                            codepoints.add(cp)
    except Exception:
        pass
    _CMAP_CACHE[path] = codepoints
    return codepoints


@dataclass
class RenderOptions:
    font: str = "jason1"
    paper: str = "desk_notebook"
    dpi: int = 200
    font_size: float = 0.0
    line_gap: float = 1.62
    cols: int = 0
    mistake_rate: float = 0.0
    messy: float = 3.0
    char_random: float = 3.0
    ink: Tuple[int, int, int] = (34, 36, 42)
    seed: int = 0
    margin_ratio: float = 0.07
    indent: int = 2
    show_rules: bool = True
    header: str = ""
    gel_pen: bool = True
    scan_finish: bool = True


# ------------------------------------------------------------ 手绘 0.5mm 中性笔数学/逻辑符号
def _draw_pen_stroke(draw: ImageDraw.ImageDraw, pts, base_w: float, color, py_rng: random.Random):
    if len(pts) < 2:
        return
    dense = []
    for i in range(len(pts) - 1):
        x0, y0 = pts[i]
        x1, y1 = pts[i + 1]
        dist = math.hypot(x1 - x0, y1 - y0)
        steps = max(3, int(dist / 2.8))
        mid_jx = py_rng.gauss(0, min(0.85, dist * 0.028))
        mid_jy = py_rng.gauss(0, min(0.85, dist * 0.028))
        for s in range(steps):
            t = s / steps
            bend = 4.0 * t * (1.0 - t)
            px = x0 + (x1 - x0) * t + mid_jx * bend + py_rng.gauss(0, 0.16)
            py = y0 + (y1 - y0) * t + mid_jy * bend + py_rng.gauss(0, 0.16)
            dense.append((px, py))
    dense.append(pts[-1])

    n = len(dense)
    for i in range(n - 1):
        t = i / max(1, n - 1)
        taper = 0.90 + 0.12 * math.sin(t * math.pi)
        w = max(1.6, base_w * taper)
        r = w * 0.5
        x0, y0 = dense[i]
        x1, y1 = dense[i + 1]
        draw.line([(x0, y0), (x1, y1)], fill=color, width=max(1, int(round(w))))
        draw.ellipse([x0 - r, y0 - r, x0 + r, y0 + r], fill=color)
    lx, ly = dense[-1]
    r = max(1.0, base_w * 0.45)
    draw.ellipse([lx - r, ly - r, lx + r, ly + r], fill=color)


def _render_handdrawn_symbol(ch: str, sz: int, color, py_rng: random.Random):
    """手绘 0.5mm 中性笔风格的数学/逻辑符号，与汉字、手写英文字母粗细完全一致。"""
    w_est = int(sz * (0.94 if ch in ("⇔", "↔", "→") else 0.74))
    if ch in ("(", ")"):
        w_est = int(sz * 0.34)
    elif ch == "=":
        w_est = int(sz * 0.62)
    elif ch == "¬":
        w_est = int(sz * 0.58)

    pad = int(sz * 0.48)
    pw = w_est + pad * 2
    ph = sz + pad * 2
    patch = Image.new("RGBA", (pw, ph), (0, 0, 0, 0))
    d = ImageDraw.Draw(patch)

    bw = max(2.0, sz * 0.048)
    xL = pad + sz * 0.07
    xR = pad + w_est - sz * 0.07
    xM = (xL + xR) * 0.5
    yT = pad + sz * 0.18
    yB = pad + sz * 0.86
    yM = (yT + yB) * 0.52

    j = lambda s=0.025: py_rng.gauss(0, sz * s)

    if ch == "∀":
        _draw_pen_stroke(d, [(xL + j(0.02), yT + j(0.02)), (xM + j(0.02), yB + j(0.02))], bw, color, py_rng)
        _draw_pen_stroke(d, [(xR + j(0.02), yT + j(0.02)), (xM + j(0.02), yB + j(0.02))], bw, color, py_rng)
        _draw_pen_stroke(d, [(xL + (xM - xL) * 0.34 + j(0.015), yM + j(0.015)),
                             (xR - (xR - xM) * 0.34 + j(0.015), yM + j(0.015))], bw * 0.96, color, py_rng)
    elif ch == "∃":
        _draw_pen_stroke(d, [(xL + j(0.018), yT + j(0.018)), (xR + j(0.018), yT + j(0.018)),
                             (xR - sz * 0.03 + j(0.018), yB + j(0.018)), (xL + j(0.018), yB + j(0.018))], bw, color, py_rng)
        _draw_pen_stroke(d, [(xL + sz * 0.05 + j(0.018), yM + j(0.018)),
                             (xR - sz * 0.02 + j(0.018), yM + j(0.018))], bw * 0.96, color, py_rng)
    elif ch == "¬":
        yN = yM - sz * 0.04
        _draw_pen_stroke(d, [(xL + j(0.018), yN + j(0.018)), (xR + j(0.018), yN + j(0.018)),
                             (xR - sz * 0.03 + j(0.018), yN + sz * 0.25 + j(0.018))], bw, color, py_rng)
    elif ch == "∧":
        _draw_pen_stroke(d, [(xL + sz * 0.05 + j(0.018), yB - sz * 0.04 + j(0.018)),
                             (xM + j(0.018), yT + sz * 0.10 + j(0.018)),
                             (xR - sz * 0.05 + j(0.018), yB - sz * 0.04 + j(0.018))], bw, color, py_rng)
    elif ch == "∨":
        _draw_pen_stroke(d, [(xL + sz * 0.05 + j(0.018), yT + sz * 0.10 + j(0.018)),
                             (xM + j(0.018), yB - sz * 0.04 + j(0.018)),
                             (xR - sz * 0.05 + j(0.018), yT + sz * 0.10 + j(0.018))], bw, color, py_rng)
    elif ch == "→":
        _draw_pen_stroke(d, [(xL + j(0.018), yM + j(0.018)), (xR + j(0.018), yM + j(0.018))], bw, color, py_rng)
        ah = sz * 0.15
        _draw_pen_stroke(d, [(xR - ah + j(0.012), yM - ah * 0.68 + j(0.012)),
                             (xR + j(0.012), yM + j(0.012)),
                             (xR - ah + j(0.012), yM + ah * 0.68 + j(0.012))], bw * 0.96, color, py_rng)
    elif ch == "↔":
        _draw_pen_stroke(d, [(xL + j(0.018), yM + j(0.018)), (xR + j(0.018), yM + j(0.018))], bw, color, py_rng)
        ah = sz * 0.14
        _draw_pen_stroke(d, [(xR - ah, yM - ah * 0.68), (xR, yM), (xR - ah, yM + ah * 0.68)], bw * 0.96, color, py_rng)
        _draw_pen_stroke(d, [(xL + ah, yM - ah * 0.68), (xL, yM), (xL + ah, yM + ah * 0.68)], bw * 0.96, color, py_rng)
    elif ch == "⇔":
        gap = sz * 0.082
        _draw_pen_stroke(d, [(xL + sz * 0.08, yM - gap + j(0.012)), (xR - sz * 0.08, yM - gap + j(0.012))], bw * 0.92, color, py_rng)
        _draw_pen_stroke(d, [(xL + sz * 0.08, yM + gap + j(0.012)), (xR - sz * 0.08, yM + gap + j(0.012))], bw * 0.92, color, py_rng)
        ah = sz * 0.16
        _draw_pen_stroke(d, [(xR - ah, yM - ah * 0.80), (xR + sz * 0.01, yM), (xR - ah, yM + ah * 0.80)], bw * 0.92, color, py_rng)
        _draw_pen_stroke(d, [(xL + ah, yM - ah * 0.80), (xL - sz * 0.01, yM), (xL + ah, yM + ah * 0.80)], bw * 0.92, color, py_rng)
    elif ch == "=":
        gap = sz * 0.09
        _draw_pen_stroke(d, [(xL + j(0.018), yM - gap + j(0.012)), (xR + j(0.018), yM - gap + j(0.012))], bw * 0.96, color, py_rng)
        _draw_pen_stroke(d, [(xL + j(0.018), yM + gap + j(0.012)), (xR + j(0.018), yM + gap + j(0.012))], bw * 0.96, color, py_rng)
    elif ch == "(":
        pts = []
        for k in range(7):
            t = k / 6.0
            bx = (1 - t) ** 2 * xR + 2 * (1 - t) * t * (xL - sz * 0.03) + t ** 2 * xR
            by = (1 - t) ** 2 * yT + 2 * (1 - t) * t * yM + t ** 2 * yB
            pts.append((bx + j(0.01), by + j(0.01)))
        _draw_pen_stroke(d, pts, bw * 0.95, color, py_rng)
    elif ch == ")":
        pts = []
        for k in range(7):
            t = k / 6.0
            bx = (1 - t) ** 2 * xL + 2 * (1 - t) * t * (xR + sz * 0.03) + t ** 2 * xL
            by = (1 - t) ** 2 * yT + 2 * (1 - t) * t * yM + t ** 2 * yB
            pts.append((bx + j(0.01), by + j(0.01)))
        _draw_pen_stroke(d, pts, bw * 0.95, color, py_rng)

    return patch, w_est, pad


def _render_handdrawn_circled_num(num_str: str, sz: int, color, latin_font_path: str, py_rng: random.Random):
    pad = int(sz * 0.45)
    diam = int(sz * 0.78)
    pw = diam + pad * 2
    ph = sz + pad * 2
    patch = Image.new("RGBA", (pw, ph), (0, 0, 0, 0))
    d = ImageDraw.Draw(patch)

    cx = pad + diam * 0.5
    cy = pad + sz * 0.52
    rx = diam * 0.46 * py_rng.uniform(0.95, 1.07)
    ry = diam * 0.44 * py_rng.uniform(0.94, 1.06)

    pts = []
    start_ang = py_rng.uniform(-0.8, 0.4)
    n_pts = 18
    for k in range(n_pts + 1):
        ang = start_ang + (2 * math.pi * 1.04) * (k / n_pts)
        wob = 1.0 + 0.04 * math.sin(ang * 2.0 + py_rng.uniform(-0.2, 0.2))
        px = cx + rx * wob * math.cos(ang) + py_rng.gauss(0, 0.4)
        py = cy + ry * wob * math.sin(ang) + py_rng.gauss(0, 0.4)
        pts.append((px, py))
    bw = max(1.8, sz * 0.042)
    _draw_pen_stroke(d, pts, bw, color, py_rng)

    dig_sz = max(6, int(round(sz * (0.42 if len(num_str) == 2 else 0.48))))
    fnt = _load_font_path(latin_font_path, dig_sz)
    bbox = fnt.getbbox(num_str)
    tw = bbox[2] - bbox[0]
    th = bbox[3] - bbox[1]
    tx = cx - tw * 0.5 - bbox[0] + py_rng.gauss(0, 0.8)
    ty = cy - th * 0.5 - bbox[1] + py_rng.gauss(0, 0.8)
    d.text((tx, ty), num_str, font=fnt, fill=color)
    return patch, diam + 6, pad


def _normalize_gel_pen_alpha(patch: Image.Image, ink: Tuple[int, int, int],
                             dilate_blend: float = 0.0, erode_blend: float = 0.0) -> Image.Image:
    """统一中性笔笔画粗细与墨色浓度，消除汉字、字母与符号间的粗细和深浅差异。"""
    a = patch.split()[3]
    if dilate_blend > 0:
        a = Image.blend(a, a.filter(ImageFilter.MaxFilter(3)), dilate_blend)
    if erode_blend > 0:
        a = Image.blend(a, a.filter(ImageFilter.MinFilter(3)), erode_blend)

    arr_a = np.asarray(a, dtype=np.float32) / 255.0
    arr_a = np.clip((arr_a - 0.14) / 0.58, 0.0, 1.0)
    a_out = Image.fromarray(np.clip(arr_a * 248.0, 0, 255).astype(np.uint8), mode="L")
    rgb = Image.new("RGB", patch.size, ink)
    out = rgb.convert("RGBA")
    out.putalpha(a_out)
    return out


def _elastic_warp_patch(patch: Image.Image, py_rng: random.Random, strength: float = 2.0) -> Image.Image:
    if strength <= 0.05:
        return patch
    arr = np.asarray(patch)
    h, w, _ = arr.shape
    if h < 12 or w < 12:
        return patch
    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    px1, py1 = py_rng.uniform(0, 6.28), py_rng.uniform(0, 6.28)
    px2, py2 = py_rng.uniform(0, 6.28), py_rng.uniform(0, 6.28)
    fx = py_rng.uniform(1.3, 2.4) * math.pi / max(w, 1)
    fy = py_rng.uniform(1.3, 2.4) * math.pi / max(h, 1)

    dx = strength * np.sin(yy * fy + px1) + (strength * 0.45) * np.cos(xx * fx + px2)
    dy = strength * np.sin(xx * fx + py1) + (strength * 0.45) * np.cos(yy * fy + py2)

    nx = np.clip(np.round(xx + dx).astype(np.int32), 0, w - 1)
    ny = np.clip(np.round(yy + dy).astype(np.int32), 0, h - 1)
    return Image.fromarray(arr[ny, nx], mode="RGBA")


# ------------------------------------------------------------ 纸张与扫描后处理
def _make_hw_pad_background(w: int, h: int, line_start_y: float, line_pitch: float,
                            rs: np.random.RandomState, show_rules: bool = True) -> Image.Image:
    """中式点状横线作业纸（顶部粗实线 + 点状横线 + 纸面微粒）。"""
    s = w / 1654.0
    base = np.full((h, w, 3), 251.0, dtype=np.float32)
    base += rs.normal(0.0, 1.1, (h, w, 1)).astype(np.float32)
    paper = Image.fromarray(np.clip(base, 0, 255).astype(np.uint8), mode="RGB").convert("RGBA")
    if not show_rules:
        return paper.convert("RGB")

    overlay = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)
    pad_x = int(round(72 * s))
    top_rule_y = int(round(line_start_y - line_pitch * 0.78))
    draw.line([(pad_x, top_rule_y), (w - pad_x, top_rule_y)],
              fill=(35, 35, 38, 230), width=max(2, int(round(4 * s))))

    dot_step = max(4, int(round(7 * s)))
    dot_sz = max(1, int(round(2 * s)))
    y = line_start_y
    bottom_limit = h - int(round(75 * s))
    while y < bottom_limit:
        yi = int(round(y))
        x = pad_x
        while x < w - pad_x:
            dot_a = int(142 + rs.uniform(-18, 18))
            draw.rectangle([x, yi, x + dot_sz, yi + dot_sz], fill=(66, 68, 74, dot_a))
            x += dot_step
        y += line_pitch

    return Image.alpha_composite(paper, overlay).convert("RGB")


def _apply_scan_finish(img_rgb: np.ndarray, bleed_src_rgb: Optional[np.ndarray],
                       rs: np.random.RandomState) -> Image.Image:
    """模拟扫描全能王/手机拍作业本的轻微透印、书页右缘微曲与阴影质感。"""
    h, w, _ = img_rgb.shape
    s = w / 1654.0
    arr = img_rgb.astype(np.float32)

    if bleed_src_rgb is not None:
        bleed = np.fliplr(bleed_src_rgb).astype(np.float32)
        bleed = np.roll(bleed, shift=int(round(28 * s)), axis=0)
        bleed_darkness = np.clip(255.0 - bleed, 0.0, 255.0)
        bleed_soft = np.asarray(
            Image.fromarray(bleed_darkness.astype(np.uint8)).filter(ImageFilter.GaussianBlur(radius=max(0.8, 1.3 * s))),
            dtype=np.float32,
        )
        arr = arr - bleed_soft * 0.05

    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    nx = xx / max(1, w)
    ny = yy / max(1, h)
    bow_y = (14.0 * s) * (np.maximum(0.0, nx - 0.62) / 0.38) ** 2.1 * (1.0 - 0.65 * ny)
    bow_x = (6.0 * s) * (np.maximum(0.0, nx - 0.72) / 0.28) ** 2.0
    sx = np.clip(np.round(xx + bow_x).astype(np.int32), 0, w - 1)
    sy = np.clip(np.round(yy - bow_y).astype(np.int32), 0, h - 1)
    arr = arr[sy, sx]

    edge_shadow = 1.0 - 0.13 * (np.maximum(0.0, nx - 0.88) / 0.12) ** 2.2
    arr = arr * edge_shadow[:, :, None]

    t = np.clip(arr / 255.0, 0.0, 1.0)
    t = np.clip((t - 0.03) / 0.94, 0.0, 1.0)
    noise = rs.normal(0.0, 1.5, (h, w, 1)).astype(np.float32)
    out = np.clip(t * 255.0 + noise, 0, 255).astype(np.uint8)
    return Image.fromarray(out, mode="RGB")


def _make_desk_notebook_page(w: int, h: int, line_start_y: float, line_pitch: float,
                             rs: np.random.RandomState, show_rules: bool = True) -> Image.Image:
    """实拍本子单页底面（柔和米白纸纤维 + 细腻浅灰横线，后续做 3D 翻页拱起与真实桌面光影合成）。"""
    s = w / 1654.0
    # 轻微多尺度纸张底色起伏
    sw, sh = max(4, w // 48), max(4, h // 48)
    low_n = np.asarray(
        Image.fromarray(np.clip((rs.randn(sh, sw) * 28 + 128), 0, 255).astype(np.uint8)).resize((w, h), Image.BICUBIC),
        dtype=np.float32,
    ) / 255.0 - 0.5
    base = np.empty((h, w, 3), dtype=np.float32)
    base[:, :, 0] = 238.0 + low_n * 7.0
    base[:, :, 1] = 238.0 + low_n * 7.0
    base[:, :, 2] = 235.0 + low_n * 6.5
    base += rs.normal(0.0, 1.3, (h, w, 1)).astype(np.float32)
    paper = Image.fromarray(np.clip(base, 0, 255).astype(np.uint8), mode="RGB").convert("RGBA")
    if not show_rules:
        return paper.convert("RGB")

    overlay = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)
    pad_l = int(round(88 * s))
    pad_r = int(round(94 * s))
    lw = max(1, int(round(1.6 * s)))
    # 顶部页眉横线
    top_rule_y = int(round(line_start_y - line_pitch * 0.92))
    draw.line([(pad_l, top_rule_y), (w - pad_r, top_rule_y)],
              fill=(152, 155, 160, 185), width=max(1, int(round(2.0 * s))))

    y = line_start_y
    bottom_limit = h - int(round(75 * s))
    while y < bottom_limit:
        yi = int(round(y))
        draw.line([(pad_l, yi), (w - pad_r, yi)], fill=(166, 168, 173, 150), width=lw)
        y += line_pitch
    return Image.alpha_composite(paper, overlay).convert("RGB")


def _bilinear_sample(img: np.ndarray, sx: np.ndarray, sy: np.ndarray) -> np.ndarray:
    """纯 NumPy 双线性采样，保证 3D 纸张弯曲后笔画边缘平滑无锯齿。"""
    h, w, _ = img.shape
    x0 = np.floor(sx).astype(np.int32)
    y0 = np.floor(sy).astype(np.int32)
    x1 = np.clip(x0 + 1, 0, w - 1)
    y1 = np.clip(y0 + 1, 0, h - 1)
    x0 = np.clip(x0, 0, w - 1)
    y0 = np.clip(y0, 0, h - 1)
    fx = (sx - x0)[:, :, None].astype(np.float32)
    fy = (sy - y0)[:, :, None].astype(np.float32)
    c00 = img[y0, x0]
    c10 = img[y0, x1]
    c01 = img[y1, x0]
    c11 = img[y1, x1]
    return (c00 * (1.0 - fx) + c10 * fx) * (1.0 - fy) + (c01 * (1.0 - fx) + c11 * fx) * fy


def _apply_desk_notebook_photo(page_rgb: np.ndarray, line_start_y: float, line_pitch: float,
                               bleed_src_rgb: Optional[np.ndarray],
                               rs: np.random.RandomState) -> Image.Image:
    """将整页手写纸合成到「摊开放在书桌上的实拍笔记本」场景中：
    无生硬黑框！真实露出浅暖黄桌垫/暗色阴影桌面 + 左侧微虚焦相邻页 + 深邃中缝弧面阴影 +
    顶部右上自然翘起弧度 + 底部多层叠页厚边 + 柔和室内台灯光影与手机相机颗粒。
    """
    h, w, _ = page_rgb.shape
    s = w / 1654.0
    src = page_rgb.astype(np.float32)

    # 1. 微弱背面透印（实拍纸张隐约透出反面字迹）
    if bleed_src_rgb is not None:
        bleed = np.fliplr(bleed_src_rgb).astype(np.float32)
        bleed = np.roll(bleed, shift=int(round(20 * s)), axis=0)
        bleed_dark = np.clip(255.0 - bleed, 0.0, 255.0)
        bleed_soft = np.asarray(
            Image.fromarray(bleed_dark.astype(np.uint8)).filter(ImageFilter.GaussianBlur(radius=max(1.2, 1.8 * s))),
            dtype=np.float32,
        )
        src = np.clip(src - bleed_soft * 0.032, 0, 255)

    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    nx = xx / max(1, w)
    ny = yy / max(1, h)

    # 2. 真实桌面背景（无生硬矩形框！右上为哑光暖黄桌垫，右下为深色桌影，顶部略带浅灰背景）
    desk = np.empty((h, w, 3), dtype=np.float32)
    # 右上暖黄哑光桌垫 -> 右下自然过渡到深灰暗部，顶部柔和过渡无硬边
    dark_zone = 1.0 / (1.0 + np.exp(-(ny - 0.56) / 0.06))
    top_light = np.exp(-ny / 0.08) * (1.0 / (1.0 + np.exp((nx - 0.68) / 0.08)))
    desk[:, :, 0] = 192.0 * (1.0 - dark_zone) + 52.0 * dark_zone + top_light * 38.0
    desk[:, :, 1] = 164.0 * (1.0 - dark_zone) + 53.0 * dark_zone + top_light * 44.0
    desk[:, :, 2] = 68.0 * (1.0 - dark_zone) + 56.0 * dark_zone + top_light * 135.0
    # 桌面细腻哑光微粒（不要假木纹竖条）
    sw, sh = max(4, w // 24), max(4, h // 24)
    desk_var = np.asarray(
        Image.fromarray(np.clip(rs.randn(sh, sw) * 20 + 128, 0, 255).astype(np.uint8)).resize((w, h), Image.BICUBIC),
        dtype=np.float32,
    ) / 255.0 - 0.5
    desk = np.clip(desk + desk_var[:, :, None] * 14.0, 0, 255)

    # 3. 右页 3D 透视 + 不对称自然翻页翘起（右上角略微向上翘，中缝向内微凹）
    spine_top = 0.082 + float(rs.uniform(-0.004, 0.004))
    spine_bot = spine_top + 0.015 + float(rs.uniform(-0.003, 0.003))
    right_top = 0.942 + float(rs.uniform(-0.004, 0.004))
    right_bot = 0.934 + float(rs.uniform(-0.004, 0.004))

    x_spine = (spine_top * (1.0 - ny) + spine_bot * ny) * w
    x_right = (right_top * (1.0 - ny) + right_bot * ny) * w
    u = (xx - x_spine) / np.maximum(1.0, (x_right - x_spine))
    uc = np.clip(u, 0.0, 1.0)

    # 顶部自然波浪弧度（中缝处略低，向右柔和抬起并在右上角微翘）
    arch_top = 0.010 * np.sin(uc * math.pi * 1.15) + 0.026 * (uc ** 1.7)
    y_top = (0.048 - arch_top + 0.008 * ((1.0 - uc) ** 2.4)) * h
    y_bot = (0.956 - 0.012 * np.sin(uc * math.pi) + 0.014 * ((1.0 - uc) ** 2.0) + 0.006 * uc) * h
    v = (yy - y_top) / np.maximum(1.0, (y_bot - y_top))

    # 笔记本向右与向下投在桌面上的柔和真实阴影
    d_right = np.maximum(0.0, (xx - x_right) / max(1.0, w))
    d_bot = np.maximum(0.0, (yy - y_bot) / max(1.0, h))
    d_top = np.maximum(0.0, (y_top - yy) / max(1.0, h))
    cast_sh = 1.0 - 0.50 * np.exp(-(d_right / 0.020 + d_bot / 0.024 + d_top / 0.015)) * (
        (xx > x_spine - 20 * s) & (yy > y_top - 30 * s)
    )
    out = desk * cast_sh[:, :, None]

    # 4. 左侧相邻翻开的书页（带柔和失焦 + 弯曲横线 + 深中缝阴影）
    left_top = (0.022 + 0.032 * (xx / np.maximum(1.0, x_spine)) ** 1.5) * h
    left_bot = (0.976 - 0.010 * (xx / np.maximum(1.0, x_spine)) ** 1.5) * h
    in_left = (xx < x_spine) & (yy >= left_top) & (yy <= left_bot)
    u_left = np.clip((x_spine - xx) / np.maximum(1.0, x_spine), 0.0, 1.0)
    v_left = (yy - left_top) / np.maximum(1.0, (left_bot - left_top))
    left_y_src = v_left * h
    is_left_line = (left_y_src > line_start_y - line_pitch * 0.4) & (left_y_src < h - 70 * s) & (
        np.abs((left_y_src - line_start_y) - np.round((left_y_src - line_start_y) / line_pitch) * line_pitch) < 1.8 * s
    ) & (u_left > 0.06)
    left_paper = np.full((h, w, 3), [224.0, 224.0, 222.0], dtype=np.float32)
    left_paper = np.where(is_left_line[:, :, None], left_paper * 0.87, left_paper)
    # 左侧叠页竖向边缘微暗 + 中缝自然弧面暗影
    left_shade = (0.48 + 0.48 * (1.0 - np.exp(-u_left / 0.28))) * (0.95 - 0.14 * ny)
    left_paper = left_paper * left_shade[:, :, None]
    # 轻微景深虚化左页
    left_img = Image.fromarray(np.clip(left_paper, 0, 255).astype(np.uint8), mode="RGB").filter(
        ImageFilter.GaussianBlur(radius=max(1.2, 2.0 * s))
    )
    out = np.where(in_left[:, :, None], np.asarray(left_img, dtype=np.float32), out)

    # 5. 底部/右侧自然叠页厚边（5 层微微错开的真实纸叠）
    for dx_l, dy_l, shade_l in (
        (11.0, 14.0, 0.56), (8.5, 10.5, 0.65), (6.0, 7.5, 0.73), (3.5, 4.5, 0.80), (1.8, 2.2, 0.86)
    ):
        in_stack = (
            (xx >= x_spine) & (xx <= x_right + dx_l * s) &
            (yy >= y_top + dy_l * s * 0.4) & (yy <= y_bot + dy_l * s)
        )
        stack_col = np.array([218.0 * shade_l, 218.0 * shade_l, 216.0 * shade_l], dtype=np.float32)
        out = np.where(in_stack[:, :, None], stack_col[None, None, :], out)

    # 6. 右页主体（双线性采样 + 靠中缝透视微缩）
    in_right = (u >= 0.0) & (u <= 1.0) & (v >= 0.0) & (v <= 1.0)
    u_src = uc ** 0.94
    v_src = np.clip(v, 0.0, 1.0)
    sampled = _bilinear_sample(src, u_src * (w - 1), v_src * (h - 1))

    # 7. 真实室内自然光影：中缝弧面阴影 + 轻微纸张起伏明暗 + 上亮下微暗的台灯梯度
    gutter_shade = 1.0 - 0.42 * np.exp(-uc / 0.045)
    # 柔和低频纸面微褶皱光影
    ws_w, ws_h = max(4, w // 140), max(4, h // 140)
    wrinkle = np.asarray(
        Image.fromarray(np.clip(rs.randn(ws_h, ws_w) * 26 + 128, 0, 255).astype(np.uint8)).resize((w, h), Image.BICUBIC),
        dtype=np.float32,
    ) / 255.0 - 0.5
    lamp_light = (0.93 + 0.05 * np.sin(uc * math.pi * 0.9) - 0.11 * (ny ** 1.4) + wrinkle * 0.045)
    right_lit = sampled * (gutter_shade * lamp_light)[:, :, None]
    # 室内自然中性偏冷灰白平衡（参考真实手机俯拍色调，消除电脑纯白感）
    right_lit[:, :, 0] *= 0.945
    right_lit[:, :, 1] *= 0.948
    right_lit[:, :, 2] *= 0.942

    out = np.where(in_right[:, :, None], right_lit, out)

    # 8. 中缝最深处自然折痕线 + 轻柔相机镜头软化与 CMOS 颗粒
    spine_dist = np.abs(xx - x_spine) / max(1.0, 9.0 * s)
    crease = 1.0 - 0.24 * np.exp(-(spine_dist ** 2)) * ((yy > y_top - 10 * s) & (yy < y_bot + 10 * s))
    out = out * crease[:, :, None]

    vig = 1.0 - 0.08 * ((nx - 0.52) ** 2 + (ny - 0.45) ** 2)
    out = out * vig[:, :, None]
    img_out = Image.fromarray(np.clip(out, 0, 255).astype(np.uint8), mode="RGB")
    img_out = img_out.filter(ImageFilter.GaussianBlur(radius=max(0.30, 0.42 * s)))
    arr_final = np.asarray(img_out, dtype=np.float32) + rs.normal(0.0, 2.5, (h, w, 1)).astype(np.float32)
    return Image.fromarray(np.clip(arr_final, 0, 255).astype(np.uint8), mode="RGB")


def _paper_background(w: int, h: int, style: str, line_rgb, dpi: int,
                      opts: RenderOptions, rs: np.random.RandomState,
                      first_line_y: float, line_h: float, margin_x: float) -> Image.Image:
    if style == "hw_pad":
        return _make_hw_pad_background(w, h, first_line_y, line_h, rs, opts.show_rules)
    if style == "desk_notebook":
        return _make_desk_notebook_page(w, h, first_line_y, line_h, rs, opts.show_rules)

    scale = dpi / BASE_DPI
    craft = style == "craft"
    base_rgb = np.array([246, 240, 222] if craft else [253, 252, 249], dtype=np.float32)

    def noise(cell: int) -> np.ndarray:
        sw, sh = max(2, w // cell), max(2, h // cell)
        n = rs.randn(sh, sw).astype(np.float32)
        n = (n - n.min()) / (np.ptp(n) + 1e-6)
        return np.asarray(
            Image.fromarray((n * 255).astype(np.uint8)).resize((w, h), Image.BICUBIC),
            dtype=np.float32) / 255.0 - 0.5

    amp = 10.0 if craft else 5.0
    field = (noise(3) * 0.85 + noise(12) * 0.5 + noise(41) * 0.12) * amp
    grad = np.linspace(-1, 1, h, dtype=np.float32)[:, None] * amp * 0.35
    arr = np.clip(base_rgb[None, None, :] + field[:, :, None] + grad[:, :, None], 0, 255)
    base = Image.fromarray(arr.astype(np.uint8), "RGB")

    if craft:
        a = np.asarray(base, dtype=np.int16).copy()
        for _ in range(int(220 * scale * scale)):
            x, y = int(rs.randint(0, w)), int(rs.randint(0, h))
            r = int(max(1, rs.uniform(1, 3.0) * scale))
            d = int(rs.randint(-16, -4))
            a[max(0, y):y + r, max(0, x):x + r] = np.clip(a[max(0, y):y + r, max(0, x):x + r] + d, 0, 255)
        base = Image.fromarray(a.astype(np.uint8), "RGB")
        d2 = ImageDraw.Draw(base)
        for _ in range(int(26 * max(1, scale))):
            x0, y0 = int(rs.randint(0, w)), int(rs.randint(0, h))
            d2.line([(x0, y0), (x0 + int(rs.uniform(20, 130) * scale),
                                y0 + int(rs.uniform(-16, 16) * scale))],
                    fill=(226, 218, 196), width=1)
        for f in (0.24, 0.5, 0.76):
            y = int(h * f + rs.uniform(-25, 25) * scale)
            d2.line([(0, y), (w, y)], fill=(222, 214, 192), width=max(1, int(scale * 1.4)))
        shadow = Image.new("L", (w, h), 0)
        ImageDraw.Draw(shadow).rectangle([int(w * 0.02), int(h * 0.02),
                                          int(w * 0.98), int(h * 0.98)],
                                         outline=30, width=int(6 * scale))
        shadow = shadow.filter(ImageFilter.GaussianBlur(int(9 * scale)))
        base = Image.composite(Image.new("RGB", (w, h), (238, 231, 210)), base, shadow)

    draw = ImageDraw.Draw(base)
    lw = max(1, int(round(1.5 * scale)))

    if style in ("ruled", "redline", "craft") and opts.show_rules:
        y = first_line_y
        while y < h - margin_x * 0.4:
            draw.line([(margin_x * 0.42, int(y)), (w - margin_x * 0.42, int(y))],
                      fill=line_rgb, width=lw)
            y += line_h
        draw.line([(int(margin_x * 0.6), int(first_line_y - line_h)),
                   (int(margin_x * 0.6), h - int(margin_x * 0.4))],
                  fill=(212, 216, 226), width=max(1, int(scale)))

    elif style == "grid":
        cols_n, rows_n = 20, 20
        x0, y0 = int(w * 0.075), int(h * 0.065)
        cw = (w - 2 * x0) / cols_n
        ch = (h - 2 * y0) / rows_n
        for i in range(cols_n + 1):
            x = int(round(x0 + i * cw))
            draw.line([(x, y0), (x, int(y0 + rows_n * ch))], fill=line_rgb, width=1)
        for j in range(rows_n + 1):
            y = int(round(y0 + j * ch))
            draw.line([(x0, y), (int(x0 + cols_n * cw), y)], fill=line_rgb, width=1)

    vig = Image.new("L", (max(8, w // 10), max(8, h // 10)), 0)
    ImageDraw.Draw(vig).rectangle([0, 0, vig.size[0] - 1, vig.size[1] - 1], outline=42, width=3)
    vig = vig.resize((w, h), Image.BICUBIC).filter(
        ImageFilter.GaussianBlur(max(2, int(min(w, h) * 0.012))))
    base = Image.composite(Image.new("RGB", (w, h), (241, 239, 232)), base,
                           vig.point(lambda v: int(v * 0.5)))
    return base


# ------------------------------------------------------------ 涂改
def _cross_out(draw: ImageDraw.ImageDraw, x: float, y: float, step: float,
               fsize: float, rnd: random.Random, color):
    w = max(1, int(fsize * 0.05))
    for _ in range(rnd.randint(1, 2)):
        pts = []
        cx = x + step * rnd.uniform(0.2, 0.8)
        cy = y - fsize * rnd.uniform(0.25, 0.7)
        for _i in range(6):
            pts.append((cx + rnd.uniform(-0.42, 0.46) * step,
                        cy + rnd.uniform(-0.34, 0.34) * fsize))
        draw.line(pts, fill=color, width=w, joint="curve")


# ------------------------------------------------------------ 排版（含公式整体不断行 + 避头尾）
_TOKEN_RE = re.compile(r"[¬∀∃]?[A-Za-z0-9]+(?:\([A-Za-z0-9,\s¬]+\))?|\([0-9]+\)|[0-9]+|.")


def _tokenize(text: str) -> List[str]:
    raw = _TOKEN_RE.findall(text)
    tokens: List[str] = []
    for tok in raw:
        if tokens and tok in _NO_LINE_START:
            tokens[-1] += tok
        else:
            tokens.append(tok)
    return tokens


def _layout(text: str, max_w: float, advance: float, half_ratio: float,
            measure, indent_chars: int = 2) -> List[Tuple[int, List[Tuple[str, float]]]]:
    """两阶段排版：返回 [(行号, [(字符, 宽度)])]，支持避头尾与公式词块不断行。"""
    lines: List[List[Tuple[str, float]]] = []
    cur: List[Tuple[str, float]] = []
    used = 0.0

    def flush():
        nonlocal cur, used
        lines.append(cur)
        cur = []
        used = 0.0

    for para in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        para_r = para.rstrip()
        if not para_r:
            flush()
            continue
        if cur:
            flush()

        # 保留前导空格缩进；若无前导空格则按 indent_chars 段首缩进
        leading = len(para_r) - len(para_r.lstrip(" \t"))
        if leading > 0:
            lead_w = 0.0
            for c in para_r[:leading]:
                lead_w += advance * 2 if c == "\t" else advance * half_ratio
            cur.append(("", lead_w))
            used = lead_w
            para_body = para_r[leading:]
        elif indent_chars > 0:
            cur.append(("", advance * indent_chars))
            used = advance * indent_chars
            para_body = para_r
        else:
            para_body = para_r

        for tok in _tokenize(para_body):
            tok_items = []
            tok_w = 0.0
            for ch in tok:
                if ch == "\t":
                    cw = advance * 2
                elif ch == " ":
                    cw = advance * half_ratio
                else:
                    cw = measure(ch)
                tok_items.append((ch, cw))
                tok_w += cw

            if used + tok_w > max_w + 1e-6 and cur:
                # 若整段 token 自身就超过行宽，则按字符切分
                if tok_w > max_w * 0.85:
                    for ch, cw in tok_items:
                        if used + cw > max_w + 1e-6 and cur:
                            if ch in _NO_LINE_START:
                                cur.append((ch, cw))
                                flush()
                                continue
                            flush()
                        cur.append((ch, cw))
                        used += cw
                    continue
                if cur and cur[-1][0] in _NO_LINE_END:
                    held = cur.pop()
                    flush()
                    cur.append(held)
                    used += held[1]
                else:
                    flush()
                if tok == " ":
                    continue
            cur.extend(tok_items)
            used += tok_w

    if cur:
        lines.append(cur)
    return list(enumerate(lines))


# ------------------------------------------------------------ 混合字体 + 中性笔渲染器
class _GelPenWriter:
    def __init__(self, primary_key: str):
        self.primary_key = primary_key
        self.primary_path = _font_path(primary_key)
        self.primary_cmap = load_ttf_cmap(self.primary_path)
        self.kalam_path = _kalam_path()
        self.kalam_cmap = load_ttf_cmap(self.kalam_path) if self.kalam_path else set()
        self.fallback_path = _cjk_fallback_path()
        self.is_longcang = os.path.basename(self.primary_path).lower().startswith("longcang")

    def get_font(self, ch: str, size: int):
        cp = ord(ch)
        if cp < 128 and self.kalam_path and cp in self.kalam_cmap:
            eff_sz = max(6, int(round(size * 0.68)))
            return _load_font_path(self.kalam_path, eff_sz), "kalam", eff_sz
        if not self.primary_cmap or cp in self.primary_cmap:
            return _load_font_path(self.primary_path, size), "primary", size
        eff_sz = max(6, int(round(size * 0.85)))
        return _load_font_path(self.fallback_path, eff_sz), "fallback", eff_sz

    def char_advance(self, ch: str, size: int) -> float:
        if ch == " ":
            return size * 0.25
        if ch in CIRCLED_MAP:
            return size * 0.86
        if ch in HANDDRAWN_SYMS:
            if ch in ("(", ")"):
                return size * 0.36
            if ch in ("⇔", "↔", "→"):
                return size * 0.98
            if ch in ("=", "¬"):
                return size * 0.64
            return size * 0.78
        fnt, kind, _ = self.get_font(ch, size)
        w = fnt.getlength(ch)
        return (w + 2.0) if kind == "kalam" else max(size * 0.32, w - 1.5)

    def draw_char(self, ink_layer: Image.Image, ch: str, x: float, baseline_y: float,
                  base_size: int, messy: float, rnd_amt: float, ink: Tuple[int, int, int],
                  y_drift: float, py_rng: random.Random, center: bool = False) -> float:
        scale_j = 1.0 + py_rng.uniform(-1, 1) * (0.04 + 0.03 * rnd_amt)
        sz = max(6, int(round(base_size * scale_j)))
        tone_j = int(py_rng.uniform(-2, 2))
        col_rgb = (
            max(0, min(255, ink[0] + tone_j)),
            max(0, min(255, ink[1] + tone_j)),
            max(0, min(255, ink[2] + tone_j)),
        )
        color = (*col_rgb, 250)

        # 1. 手绘带圈序号 ①..⑯
        if ch in CIRCLED_MAP:
            latin_p = self.kalam_path or self.primary_path
            patch, adv, pad = _render_handdrawn_circled_num(CIRCLED_MAP[ch], sz, color, latin_p, py_rng)
            angle = py_rng.gauss(-1.5, 1.5 + messy * 3.0)
            patch = patch.rotate(angle, resample=Image.BICUBIC, expand=False)
            patch = _normalize_gel_pen_alpha(patch, col_rgb)
            if center:
                px = int(round(x - patch.width * 0.5))
                py = int(round(baseline_y - patch.height * 0.5 + y_drift))
            else:
                px = int(round(x - pad))
                py = int(round(baseline_y - sz * 0.86 - pad + y_drift))
            ink_layer.alpha_composite(patch, (px, py))
            return adv + py_rng.uniform(1.0, 2.5)

        # 2. 手绘数学逻辑符号 ∀∃¬∧∨→↔⇔=()
        if ch in HANDDRAWN_SYMS:
            patch, adv, pad = _render_handdrawn_symbol(ch, sz, color, py_rng)
            angle = py_rng.gauss(-1.8, 1.5 + messy * 3.5)
            patch = patch.rotate(angle, resample=Image.BICUBIC, expand=False)
            patch = _normalize_gel_pen_alpha(patch, col_rgb)
            if center:
                px = int(round(x - patch.width * 0.5))
                py = int(round(baseline_y - patch.height * 0.5 + y_drift))
            else:
                px = int(round(x - pad))
                py = int(round(baseline_y - sz * 0.86 - pad + y_drift))
            ink_layer.alpha_composite(patch, (px, py))
            return adv + py_rng.uniform(1.2, 2.8)

        # 3. 常规文字（中文用选定手写体，ASCII 用 Kalam 单层手写 ɑ）
        font, kind, eff_sz = self.get_font(ch, sz)
        adv = font.getlength(ch)

        pad = int(eff_sz * 0.72)
        patch_w = int(math.ceil(adv)) + pad * 2 + 12
        patch_h = eff_sz + pad * 2 + 12
        patch = Image.new("RGBA", (patch_w, patch_h), (0, 0, 0, 0))
        pdraw = ImageDraw.Draw(patch)
        pdraw.text((pad, pad), ch, font=font, fill=color)

        warp_s = (1.6 if kind == "primary" else 0.9) * (0.4 + messy * 1.4 + rnd_amt * 0.6)
        patch = _elastic_warp_patch(patch, py_rng, strength=min(2.6, warp_s))

        sx = 1.0 + py_rng.uniform(-0.08, 0.08) * (0.4 + rnd_amt * 1.4)
        sy = 1.0 + py_rng.uniform(-0.06, 0.06) * (0.4 + rnd_amt * 1.4)
        shear = max(-0.20, min(0.04, py_rng.gauss(-0.08 * (0.5 + messy), 0.035 * (0.5 + messy))))
        cx, cy = patch_w * 0.5, patch_h * 0.5
        inv_sx, inv_sy = 1.0 / sx, 1.0 / sy
        a, b = inv_sx, shear * inv_sy
        c = cx - a * cx - b * cy
        e = inv_sy
        f = cy - e * cy
        patch = patch.transform(
            patch.size, Image.AFFINE, (a, b, c, 0.0, e, f), resample=Image.BICUBIC
        )

        ang_lim = 3.5 + messy * 8.0
        angle = max(-ang_lim, min(ang_lim * 0.7, py_rng.gauss(-1.6 * (0.5 + messy), 2.2 + messy * 3.0)))
        patch = patch.rotate(angle, resample=Image.BICUBIC, expand=False)

        # 统一 0.5mm 中性笔粗细（LongCang 汉字轻度收细 0.34，与数学符号粗细对齐）
        if kind == "primary" and self.is_longcang:
            patch = _normalize_gel_pen_alpha(patch, col_rgb, erode_blend=0.34)
        elif kind == "kalam":
            patch = _normalize_gel_pen_alpha(patch, col_rgb, erode_blend=0.15)
        else:
            patch = _normalize_gel_pen_alpha(patch, col_rgb)

        if center:
            bbox = patch.getbbox()
            if bbox:
                gcx = (bbox[0] + bbox[2]) * 0.5
                gcy = (bbox[1] + bbox[3]) * 0.5
                px = int(round(x - gcx))
                py = int(round(baseline_y - gcy + y_drift))
            else:
                px = int(round(x - patch_w * 0.5))
                py = int(round(baseline_y - patch_h * 0.5 + y_drift))
        else:
            y_anchor = -eff_sz * 1.16 if kind == "kalam" else -eff_sz * 0.88
            px = int(round(x - pad))
            py = int(round(baseline_y + y_anchor - pad + y_drift))

        ink_layer.alpha_composite(patch, (px, py))
        if kind == "kalam":
            extra_gap = py_rng.uniform(0.6, 2.0)
            return max(4.0, adv * sx + extra_gap)
        # 紧凑自然字距（清松/悠哉等硬笔手写体略微收紧，避免像印章一样松散）
        tight = 0.90 if not self.is_longcang else 0.96
        extra_gap = py_rng.gauss(-1.8, 1.8)
        return max(4.0, adv * sx * tight + extra_gap)


# ------------------------------------------------------------ 主渲染入口
def render_pages(text: str, opts: RenderOptions | None = None) -> List[Image.Image]:
    o = opts or RenderOptions()
    rnd = random.Random(o.seed or 0xC0FFEE)
    rs = np.random.RandomState((o.seed or 0xC0FFEE) & 0x7FFFFFFF)
    _name, pw, ph, style, line_rgb = PAPER_MAP.get(o.paper, PAPER_MAP["hw_pad"])
    scale = max(0.1, o.dpi / BASE_DPI)
    w, h = int(round(pw * scale)), int(round(ph * scale))
    margin_x = int(round(w * o.margin_ratio))
    margin_y = int(round(h * o.margin_ratio * 0.95))

    grid = style == "grid"
    hw_pad = style in ("hw_pad", "desk_notebook")
    desk_nb = style == "desk_notebook"
    writer = _GelPenWriter(o.font)

    if grid:
        cols_n, rows_n = 20, 20
        x0, y0 = int(w * 0.075), int(h * 0.065)
        cell_w = (w - 2 * x0) / cols_n
        cell_h = (h - 2 * y0) / rows_n
        advance, line_h = cell_w, cell_h
        ox = x0
        fsize = max(6, int(cell_w * 0.86))
        base_y = y0 + cell_h * 0.8
        rows = rows_n
        max_line_w = cols_n * cell_w
        half_ratio = 0.5
    elif desk_nb:
        # 实拍笔记本比例：26~27 行，紧凑自然的 0.5mm 学生手写字号 + 顶部留白页眉区
        s200 = w / 1654.0
        line_h = 74.0 * s200
        if o.font_size > 0:
            fsize = max(6, int(round(o.font_size * scale)))
            line_h = max(fsize * 1.12, fsize * o.line_gap * 0.72)
        elif o.cols > 0:
            usable = w - 2 * int(round(104 * s200))
            fsize = max(6, int(round(usable / o.cols)))
            line_h = fsize * max(1.12, o.line_gap * 0.74)
        else:
            fsize = max(6, int(round(62.0 * s200)))
        advance = float(fsize) * 0.90
        ox = int(round(104 * s200))
        max_line_w = w - ox - int(round(106 * s200))
        base_y = 268.0 * s200
        rows = max(1, int((h - 95 * s200 - base_y) // line_h) + 1)
        half_ratio = 0.28
    elif hw_pad:
        # 按 200dpi (1654x2339) 校准的满行高作业纸比例：23 行、汉字接近整行高度
        s200 = w / 1654.0
        line_h = 88.0 * s200
        if o.font_size > 0:
            fsize = max(6, int(round(o.font_size * scale)))
            line_h = max(fsize * 1.07, fsize * o.line_gap * 0.68)
        elif o.cols > 0:
            usable = w - 2 * int(round(88 * s200))
            fsize = max(6, int(round(usable / o.cols)))
            line_h = fsize * max(1.07, o.line_gap * 0.72)
        else:
            fsize = max(6, int(round(82.0 * s200)))
        advance = float(fsize)
        ox = int(round(92 * s200))
        max_line_w = w - ox - int(round(82 * s200))
        base_y = 248.0 * s200
        rows = max(1, int((h - 90 * s200 - base_y) // line_h) + 1)
        half_ratio = 0.25
    else:
        base_w = pw if pw <= ph else ph
        if o.font_size > 0:
            fsize = max(6, int(o.font_size * scale))
        else:
            ncols = o.cols if o.cols > 0 else (26 if pw <= ph else 38)
            usable = base_w - 2 * (base_w * o.margin_ratio)
            fsize = max(6, int(usable / ncols * scale))
        advance = fsize * 1.0
        line_h = fsize * o.line_gap
        ox = margin_x
        max_line_w = max(advance * 4, w - 2 * margin_x)
        base_y = margin_y + line_h * 0.86 + (line_h * 0.9 if o.header else 0.0)
        rows = max(1, int((h - margin_y * 0.5 - base_y) // line_h) + 1)
        half_ratio = 0.35

    def measure(ch: str) -> float:
        if grid:
            return advance
        return writer.char_advance(ch, fsize)

    ink = o.ink
    messy = max(0.0, min(10.0, o.messy)) / 10.0
    rnd_amt = max(0.0, min(10.0, o.char_random)) / 10.0
    mistake_p = max(0.0, min(10.0, o.mistake_rate)) / 10.0

    lines = _layout(text, max_line_w, advance, half_ratio, measure, indent_chars=o.indent)
    pages: List[Image.Image] = []
    prev_bleed: Optional[np.ndarray] = None

    def render_header(ink_layer: Image.Image):
        if not o.header:
            return
        hdr_sz = max(6, int(round(fsize * 0.90)))
        if hw_pad:
            hdr_y = base_y - line_h * 0.86
            hx = ox + rnd.uniform(-6, 8)
        else:
            hdr_y = margin_y + hdr_sz * 0.85
            hx = ox + rnd.uniform(-4, 6)
        phase = rnd.uniform(0, 2 * math.pi)
        for i, ch in enumerate(o.header):
            if ch == " ":
                hx += hdr_sz * rnd.uniform(0.18, 0.28)
                continue
            yd = 1.6 * math.sin(phase + i * 0.35) + rnd.gauss(0, 1.2)
            hx += writer.draw_char(ink_layer, ch, hx, hdr_y, hdr_sz, messy * 0.8, rnd_amt * 0.8, ink, yd, rnd)

    def finish_page(paper_bg: Image.Image, ink_layer: Image.Image):
        nonlocal prev_bleed
        ink_soft = ink_layer.filter(ImageFilter.GaussianBlur(radius=0.35))
        p_arr = np.asarray(paper_bg.convert("RGB"), dtype=np.float32)
        i_arr = np.asarray(ink_soft, dtype=np.float32)
        if desk_nb:
            # 实拍本子采用柔和吸墨正片叠底，让墨迹与纸张纹理/光影自然融合
            alpha = (i_arr[:, :, 3:4] / 255.0) * 0.88
            ink_mul = p_arr * (i_arr[:, :, :3] / 255.0)
            composed = np.clip(p_arr * (1.0 - alpha) + ink_mul * alpha, 0, 255).astype(np.uint8)
        else:
            alpha = (i_arr[:, :, 3:4] / 255.0) * 0.96
            composed = np.clip(p_arr * (1.0 - alpha) + i_arr[:, :, :3] * alpha, 0, 255).astype(np.uint8)

        if desk_nb:
            bleed_cur = np.full((h, w, 3), 255.0, dtype=np.float32)
            bleed_cur = np.clip(bleed_cur * (1.0 - alpha) + i_arr[:, :, :3] * alpha, 0, 255).astype(np.uint8)
            final_img = _apply_desk_notebook_photo(
                composed, base_y, line_h, prev_bleed if prev_bleed is not None else bleed_cur, rs
            )
            prev_bleed = bleed_cur
            return final_img
        if hw_pad and o.scan_finish:
            bleed_cur = np.full((h, w, 3), 255.0, dtype=np.float32)
            bleed_cur = np.clip(bleed_cur * (1.0 - alpha) + i_arr[:, :, :3] * alpha, 0, 255).astype(np.uint8)
            final_img = _apply_scan_finish(composed, prev_bleed if prev_bleed is not None else bleed_cur, rs)
            prev_bleed = bleed_cur
            return final_img
        return Image.fromarray(composed, mode="RGB")

    paper_bg = _paper_background(w, h, style, line_rgb, o.dpi, o, rs, base_y, line_h, margin_x)
    ink_layer = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    render_header(ink_layer)

    for li, (_, items) in enumerate(lines):
        line_idx = li % rows
        if li and line_idx == 0:
            pages.append(finish_page(paper_bg, ink_layer))
            paper_bg = _paper_background(w, h, style, line_rgb, o.dpi, o, rs, base_y, line_h, margin_x)
            ink_layer = Image.new("RGBA", (w, h), (0, 0, 0, 0))
            render_header(ink_layer)

        y = base_y + line_idx * line_h - (3.0 * (w / 1654.0) if hw_pad else 0.0)
        x = float(ox) + (0.0 if grid else rnd.uniform(-10, 14) * (0.3 + messy) * (w / 1654.0))
        phase = rnd.uniform(0, 2 * math.pi)
        slope = rnd.uniform(-0.0045, 0.0036) * (0.4 + messy * 1.4)
        wave_amp = rnd.uniform(1.8, 3.8) * (0.4 + messy * 1.2) * (w / 1654.0)

        bad_at = -1
        if mistake_p > 0 and rnd.random() < mistake_p * 0.4:
            cands = [i for i, (c, _w) in enumerate(items) if c and ord(c) > 0x2E80]
            if cands:
                bad_at = cands[rnd.randrange(len(cands))]

        for ci, (ch, cw) in enumerate(items):
            if not ch:
                x += cw
                continue
            if ch == " ":
                x += cw
                continue
            glyph = _CONFUSABLE[rnd.randrange(len(_CONFUSABLE))] if ci == bad_at else ch
            dx = x - ox
            y_drift = (0.0 if grid else (slope * dx + wave_amp * math.sin(phase + ci * 0.40))) + rnd.gauss(0, 1.8 * (0.3 + messy) * (w / 1654.0))
            if grid:
                cx = x + cw * 0.5 + rnd.uniform(-1, 1) * cw * 0.05 * (0.3 + messy)
                cy = y - line_h * 0.42
                writer.draw_char(ink_layer, glyph, cx, cy, fsize, messy, rnd_amt, ink, y_drift, rnd, center=True)
                if ci == bad_at:
                    _cross_out(ImageDraw.Draw(ink_layer), x, y, cw, fsize, rnd, (*ink, 235))
                x += cw
            else:
                adv_used = writer.draw_char(ink_layer, glyph, x, y, fsize, messy, rnd_amt, ink, y_drift, rnd, center=False)
                if ci == bad_at:
                    _cross_out(ImageDraw.Draw(ink_layer), x, y, adv_used, fsize, rnd, (*ink, 235))
                    # 涂改后在上方偏小补写正确字（真实手写订正感）
                    sup_sz = max(6, int(round(fsize * 0.62)))
                    writer.draw_char(ink_layer, ch, x + adv_used * 0.14, y - fsize * 0.72,
                                     sup_sz, messy, rnd_amt, ink, y_drift * 0.5, rnd, center=False)
                x += adv_used

    pages.append(finish_page(paper_bg, ink_layer))
    return pages


# ------------------------------------------------------------ 输出（PDF / ZIP / DOCX）
def pages_to_pdf(pages: List[Image.Image], dpi: int, title: str = "") -> bytes:
    if not pages:
        raise RuntimeError("没有可输出的页面")
    buf = io.BytesIO()
    kw = {"title": title} if title else {}
    pages[0].save(buf, format="PDF", resolution=float(dpi), save_all=True,
                  append_images=pages[1:], **kw)
    return buf.getvalue()


def pages_to_zip(pages: List[Image.Image], fmt: str = "PNG", quality: int = 95) -> bytes:
    fmt = fmt.upper()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        for i, p in enumerate(pages, 1):
            b = io.BytesIO()
            if fmt == "JPG":
                p.convert("RGB").save(b, format="JPEG", quality=quality, subsampling=0, dpi=(300, 300))
                z.writestr("page_%02d.jpg" % i, b.getvalue())
            else:
                p.save(b, format="PNG", optimize=True)
                z.writestr("page_%02d.png" % i, b.getvalue())
    return buf.getvalue()


def pages_to_docx(pages: List[Image.Image], quality: int = 92) -> bytes:
    """将手写页面按顺序打包进 A4 Word (.docx) 文档（纯标准库 OOXML，无需 python-docx）。"""
    if not pages:
        raise RuntimeError("没有可输出的页面")

    W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
    PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"

    landscape = pages[0].width > pages[0].height
    pg_w, pg_h = (16838, 11906) if landscape else (11906, 16838)
    max_cx, max_cy = (10588000, 7488000) if landscape else (7488000, 10588000)

    rels_items = []
    body_paras = []
    img_blobs = []

    for idx, page in enumerate(pages, start=1):
        b = io.BytesIO()
        page.convert("RGB").save(b, format="JPEG", quality=quality, subsampling=0)
        img_blobs.append((f"word/media/image{idx}.jpg", b.getvalue()))

        ratio = page.width / max(1, page.height)
        if max_cx / max_cy > ratio:
            cy = max_cy
            cx = int(round(cy * ratio))
        else:
            cx = max_cx
            cy = int(round(cx / ratio))

        rid = f"rId{idx}"
        rels_items.append(
            f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image{idx}.jpg"/>'
        )
        pbr = "<w:pageBreakBefore/>" if idx > 1 else ""
        body_paras.append(f"""<w:p>
          <w:pPr>{pbr}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>
          <w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="{WP_NS}">
            <wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>
            <wp:docPr id="{idx}" name="HandwrittenPage{idx}"/>
            <wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="{A_NS}" noChangeAspect="1"/></wp:cNvGraphicFramePr>
            <a:graphic xmlns:a="{A_NS}"><a:graphicData uri="{PIC_NS}"><pic:pic xmlns:pic="{PIC_NS}">
              <pic:nvPicPr><pic:cNvPr id="{idx}" name="image{idx}.jpg"/><pic:cNvPicPr/></pic:nvPicPr>
              <pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
              <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
            </pic:pic></a:graphicData></a:graphic>
          </wp:inline></w:drawing></w:r>
        </w:p>""")

    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""
    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""
    doc_rels = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{"".join(rels_items)}</Relationships>"""
    orient = ' w:orient="landscape"' if landscape else ""
    document_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}"><w:body>{"".join(body_paras)}
  <w:sectPr><w:pgSz w:w="{pg_w}" w:h="{pg_h}"{orient}/><w:pgMar w:top="57" w:right="57" w:bottom="57" w:left="57" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>
</w:body></w:document>"""

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("word/_rels/document.xml.rels", doc_rels)
        zf.writestr("word/document.xml", document_xml)
        for media_path, blob in img_blobs:
            zf.writestr(media_path, blob)
    return buf.getvalue()


# ------------------------------------------------------------ 输入解析（TXT / MD / DOCX / PDF）
def _extract_docx_stdlib(path: str) -> str:
    W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with zipfile.ZipFile(path, "r") as zf:
        xml_bytes = zf.read("word/document.xml")
    root = ET.fromstring(xml_bytes)
    body = root.find(f"{W_NS}body")
    if body is None:
        return ""
    out: List[str] = []
    for child in body:
        if child.tag == f"{W_NS}p":
            texts = [t.text for t in child.iter(f"{W_NS}t") if t.text]
            out.append("".join(texts))
        elif child.tag == f"{W_NS}tbl":
            for tr in child.findall(f"{W_NS}tr"):
                cells = []
                for tc in tr.findall(f"{W_NS}tc"):
                    ctext = "".join(t.text for t in tc.iter(f"{W_NS}t") if t.text)
                    cells.append(ctext.replace("\n", " "))
                out.append("\t".join(cells))
    return "\n".join(out)


def _extract_pdf_text(path: str) -> str:
    try:
        res = subprocess.run(["pdftotext", "-nopgbrk", path, "-"],
                             capture_output=True, text=True, check=True, timeout=60)
        return res.stdout
    except Exception:
        pass
    try:
        import pypdf  # type: ignore
        reader = pypdf.PdfReader(path)
        return "\n".join((p.extract_text() or "") for p in reader.pages)
    except Exception as e:
        raise RuntimeError(f"无法解析 PDF（需要安装 pdftotext 或 pypdf）：{e}")


def _extract_doc_libreoffice(path: str) -> str:
    import tempfile
    with tempfile.TemporaryDirectory() as td:
        env = dict(os.environ)
        env["HOME"] = "/tmp"
        subprocess.run(
            ["soffice", "--headless", "-env:UserInstallation=file:///tmp/lo_profile",
             "--convert-to", "txt:Text (encoded):UTF8", "--outdir", td, path],
            check=True, capture_output=True, timeout=60, env=env,
        )
        for fn in os.listdir(td):
            if fn.lower().endswith(".txt"):
                with open(os.path.join(td, fn), "r", encoding="utf-8-sig", errors="replace") as f:
                    return f.read()
    raise RuntimeError("LibreOffice 转换 .doc 失败")


def extract_text(path: str) -> str:
    low = path.lower()
    if low.endswith((".txt", ".md", ".csv", ".log")):
        for enc in ("utf-8-sig", "gbk", "gb18030", "utf-16"):
            try:
                with open(path, "r", encoding=enc) as f:
                    return f.read()
            except (UnicodeDecodeError, UnicodeError):
                continue
        with open(path, "rb") as f:
            return f.read().decode("utf-8", "ignore")
    if low.endswith(".docx"):
        if not zipfile.is_zipfile(path):
            return _extract_doc_libreoffice(path)
        try:
            import docx  # type: ignore
            from docx.table import Table
            from docx.text.paragraph import Paragraph
            d = docx.Document(path)
            out: List[str] = []
            for child in d.element.body.iterchildren():
                tag = child.tag.split("}")[-1]
                if tag == "p":
                    out.append(Paragraph(child, d).text)
                elif tag == "tbl":
                    for row in Table(child, d).rows:
                        out.append("\t".join(c.text.replace("\n", " ") for c in row.cells))
            return "\n".join(out)
        except ImportError:
            return _extract_docx_stdlib(path)
    if low.endswith(".doc"):
        return _extract_doc_libreoffice(path)
    if low.endswith(".pdf"):
        return _extract_pdf_text(path)
    raise RuntimeError("仅支持 .txt / .md / .doc / .docx / .pdf")


def _cli():
    import argparse
    ap = argparse.ArgumentParser(description="本地手写稿渲染引擎（跨平台·内置手写字体与数学符号）")
    ap.add_argument("input", help="输入文件路径 (.txt / .md / .docx / .pdf)")
    ap.add_argument("-o", "--out", default="手写稿.pdf", help="输出路径（支持 .pdf / .docx / .zip）")
    ap.add_argument("--font", default="longcang", choices=list(FONT_MAP))
    ap.add_argument("--paper", default="hw_pad", choices=list(PAPER_MAP))
    ap.add_argument("--dpi", type=int, default=200)
    ap.add_argument("--size", type=float, default=0)
    ap.add_argument("--line-gap", type=float, default=1.62)
    ap.add_argument("--cols", type=int, default=0)
    ap.add_argument("--indent", type=int, default=2, help="段首缩进字数（默认 2，作业排版可设 0）")
    ap.add_argument("--header", default="", help="每页左上角页眉（如：学号：2025000001   姓名：张三）")
    ap.add_argument("--mistake", type=float, default=0)
    ap.add_argument("--messy", type=float, default=3)
    ap.add_argument("--random", type=float, default=3)
    ap.add_argument("--seed", type=int, default=0)
    ap.add_argument("--no-scan", action="store_true", help="关闭扫描质感后处理")
    ap.add_argument("--png", action="store_true", help="输出 PNG 压缩包")
    ap.add_argument("--docx", action="store_true", help="输出 Word (.docx) 文档")
    a = ap.parse_args()

    text = extract_text(a.input)
    o = RenderOptions(
        font=a.font, paper=a.paper, dpi=a.dpi, font_size=a.size,
        line_gap=a.line_gap, cols=a.cols, mistake_rate=a.mistake,
        messy=a.messy, char_random=a.random, seed=a.seed,
        indent=a.indent, header=a.header, scan_finish=not a.no_scan,
    )
    pages = render_pages(text, o)
    out_low = a.out.lower()
    if a.docx or out_low.endswith(".docx"):
        data = pages_to_docx(pages)
    elif a.png or out_low.endswith(".zip"):
        data = pages_to_zip(pages)
    else:
        data = pages_to_pdf(pages, a.dpi)
    with open(a.out, "wb") as f:
        f.write(data)
    print("输出: %s  页数: %d  尺寸: %dx%d  大小: %.1f KB"
          % (a.out, len(pages), pages[0].width, pages[0].height, len(data) / 1024))


if __name__ == "__main__":
    _cli()
