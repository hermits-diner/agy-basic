# -*- coding: utf-8 -*-
"""
vibecoding-teacher-training.html  ->  vibecoding-teacher-training.pptx

슬라이드 덱 HTML을 읽어 같은 팔레트·레이아웃의 PowerPoint 파일로 변환한다.
HTML이 원본이므로, 덱을 고친 뒤 이 스크립트를 다시 돌리면 PPTX가 갱신된다.

    python build_pptx.py

이모지를 쓰지 않고, 시스템에 항상 있는 글꼴(맑은 고딕/Consolas/Georgia)만 쓴다.
"""

import os
import re
import sys
from html.parser import HTMLParser

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

# ─────────────────────────────────────────────────────────────
# 팔레트 — 덱의 :root 토큰과 같은 값
# ─────────────────────────────────────────────────────────────
GROUND    = RGBColor(0xEE, 0xF1, 0xF4)
SURFACE   = RGBColor(0xFF, 0xFF, 0xFF)
INK       = RGBColor(0x10, 0x1A, 0x26)
MUTED     = RGBColor(0x61, 0x70, 0x7E)
ACCENT    = RGBColor(0x0C, 0x6F, 0x72)
EMBER     = RGBColor(0xC2, 0x57, 0x1A)
BAD       = RGBColor(0xB2, 0x3A, 0x2E)
CODE_BG   = RGBColor(0x0E, 0x1C, 0x26)
CODE_FG   = RGBColor(0xE6, 0xED, 0xF2)
CODE_MUT  = RGBColor(0x7E, 0x93, 0xA1)
LINE      = RGBColor(0xD3, 0xDA, 0xE1)
LINE_SOFT = RGBColor(0xE6, 0xEA, 0xEF)
TINT      = RGBColor(0xF7, 0xF9, 0xFB)
TINT_TEAL = RGBColor(0xF0, 0xF6, 0xF6)
TINT_EMB  = RGBColor(0xFD, 0xF6, 0xF1)
TINT_BAD  = RGBColor(0xFC, 0xF4, 0xF3)

F_SANS  = "맑은 고딕"
F_MONO  = "Consolas"
F_SERIF = "Georgia"

# 화면 덱의 타입 스케일과 같은 배율.  글자만 키우고 줄 수 계산을 그대로 두면
# 상자가 모자라 글이 잘리므로, 글자 크기와 높이 어림값에 함께 곱한다.
TS = 1.05

W, H = 13.3333, 7.5              # 16:9 인치
MX   = 0.62                      # 좌우 여백
TOP  = 0.40
BOT  = 6.86                      # 본문 하단 (그 아래는 chrome)

# ─────────────────────────────────────────────────────────────
# 사진
#
# 덱은 회색조 위에 딥 틸을 얹는 2색 처리를 CSS 블렌드 모드로 한다.
# PowerPoint에는 블렌드 모드가 없으므로 같은 계산을 여기서 미리 해서
# 이미지에 구워 넣는다. 결과 파일은 사진이 안에 박혀 있어 오프라인이다.
#
# 내려받기가 실패하면 덱과 같은 방식으로 물러선다 — 흰 구멍 대신
# 팔레트 색면을 깔고 계속 진행한다. 사진은 얹는 층이지 기대는 층이 아니다.
# ─────────────────────────────────────────────────────────────
CACHE = ".cache/photos"

DUO_SHADOW = (10, 44, 50)
DUO_MID    = (12, 111, 114)
DUO_HIGH   = (233, 239, 241)
PLATE      = (10, 60, 64)

try:
    from PIL import Image, ImageDraw, ImageOps
    HAVE_PIL = True
except ImportError:
    HAVE_PIL = False


def _fetch(url, dest):
    import urllib.request
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=45) as r:
        data = r.read()
    with open(dest, "wb") as f:
        f.write(data)


def _duotone(im):
    g = ImageOps.autocontrast(ImageOps.grayscale(im), cutoff=1)
    return ImageOps.colorize(g, DUO_SHADOW, DUO_HIGH,
                             mid=DUO_MID, midpoint=140)


def _cover_crop(im, w, h):
    """object-fit: cover — 비율을 지키며 채우고 넘치는 쪽을 잘라낸다."""
    sw, sh = im.size
    scale = max(w / sw, h / sh)
    nw, nh = max(1, round(sw * scale)), max(1, round(sh * scale))
    im = im.resize((nw, nh), Image.LANCZOS)
    return im.crop(((nw - w) // 2, (nh - h) // 2,
                    (nw - w) // 2 + w, (nh - h) // 2 + h))


def _ramp(n, stops):
    """stops = [(위치 0~1, 알파 0~1)] → 길이 n 알파 목록 (선형 보간)."""
    out = []
    for i in range(n):
        t = i / max(1, n - 1)
        a = stops[0][1]
        for (p0, a0), (p1, a1) in zip(stops, stops[1:]):
            if t <= p0:
                a = a0
                break
            if t <= p1:
                a = a0 + (a1 - a0) * ((t - p0) / (p1 - p0 or 1))
                break
            a = a1
        out.append(int(round(a * 255)))
    return out


def _scrim(im):
    """표지용. 글이 얹히는 왼쪽과 카운터가 있는 바닥을 바탕색으로 덮는다."""
    w, h = im.size
    cols = _ramp(w, [(0.0, 1.0), (0.30, 1.0), (0.52, 0.90),
                     (0.70, 0.40), (1.0, 0.10)])
    rows = _ramp(h, [(0.0, 0.0), (0.80, 0.0), (1.0, 0.88)])
    mask = Image.new("L", (w, h))
    px = mask.load()
    for y in range(h):
        ry = rows[y]
        for x in range(w):
            v = cols[x]
            px[x, y] = v if v > ry else ry
    return Image.composite(Image.new("RGB", (w, h), DUO_HIGH), im, mask)


def photo_file(url, w_in, h_in, scrim=False, dpi=150):
    """URL → 색조를 구워 넣고 상자 비율에 맞춰 자른 PNG 경로."""
    import hashlib
    os.makedirs(CACHE, exist_ok=True)
    w = max(1, int(w_in * dpi))
    h = max(1, int(h_in * dpi))
    key = hashlib.sha1(f"{url}|{w}x{h}|{scrim}".encode()).hexdigest()[:16]
    out = os.path.join(CACHE, key + ".png")
    if os.path.exists(out):
        return out

    if not HAVE_PIL:
        return None

    raw = os.path.join(CACHE, hashlib.sha1(url.encode()).hexdigest()[:16] + ".src")
    try:
        if not os.path.exists(raw):
            _fetch(url, raw)
        im = Image.open(raw).convert("RGB")
        im = _scrim(_duotone(_cover_crop(im, w, h))) if scrim \
            else _duotone(_cover_crop(im, w, h))
    except Exception as e:                                  # 네트워크·파일 문제
        print(f"  [사진] 받지 못해 색면으로 대체합니다 — {e}")
        im = Image.new("RGB", (w, h), PLATE)

    im.save(out)
    return out


# ─────────────────────────────────────────────────────────────
# 최소 DOM
# ─────────────────────────────────────────────────────────────
VOID = {"br", "img", "input", "meta", "link", "hr", "use", "path",
        "circle", "rect", "line", "polyline", "polygon", "ellipse", "stop"}


class Node:
    def __init__(self, tag, attrs=None, text=""):
        self.tag = tag
        self.attrs = attrs or {}
        self.text = text
        self.kids = []
        self.cls = set((self.attrs.get("class") or "").split())

    def find_all(self, tag=None, cls=None, deep=True):
        out = []
        for k in self.kids:
            if k.tag == "#text":
                continue
            if (tag is None or k.tag == tag) and (cls is None or cls in k.cls):
                out.append(k)
            elif deep:
                pass
            if deep:
                out.extend(k.find_all(tag, cls, deep))
        # 중복 제거(순서 유지)
        seen, uniq = set(), []
        for n in out:
            if id(n) not in seen:
                seen.add(id(n))
                uniq.append(n)
        return uniq

    def kids_el(self):
        return [k for k in self.kids if k.tag != "#text"]


class DOM(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.root = Node("#root")
        self.stack = [self.root]
        self.svg_depth = 0

    def handle_starttag(self, tag, attrs):
        if self.svg_depth:
            if tag not in VOID:
                self.svg_depth += 1
            return
        if tag == "svg":
            self.svg_depth = 1
            return
        node = Node(tag, dict(attrs))
        self.stack[-1].kids.append(node)
        if tag not in VOID:
            self.stack.append(node)

    def handle_startendtag(self, tag, attrs):
        if self.svg_depth or tag == "svg":
            return
        self.stack[-1].kids.append(Node(tag, dict(attrs)))

    def handle_endtag(self, tag):
        if self.svg_depth:
            self.svg_depth -= 1
            return
        for i in range(len(self.stack) - 1, 0, -1):
            if self.stack[i].tag == tag:
                del self.stack[i:]
                return

    def handle_data(self, data):
        if self.svg_depth or not data:
            return
        self.stack[-1].kids.append(Node("#text", text=data))


# ─────────────────────────────────────────────────────────────
# 인라인 텍스트 → run 목록  [(text, bold, color, mono)]
# ─────────────────────────────────────────────────────────────
BR = "\x00"


def _walk(node, bold, color, mono, out):
    for k in node.kids:
        if k.tag == "#text":
            if k.text:
                out.append((k.text, bold, color, mono))
            continue
        if k.tag == "br":
            out.append((BR, bold, color, mono))
            continue
        b, c, m = bold, color, mono
        if k.tag in ("b", "strong", "th"):
            b = True
        if "hl" in k.cls:
            b, c = True, ACCENT
        if "tag" in k.cls:
            c = EMBER
            out.append(("  ", bold, color, mono))   # 배지 앞은 띄운다
        if "cap" in k.cls:
            c = MUTED
        if "c" in k.cls:
            c = CODE_MUT if mono else MUTED
        if "p" in k.cls and mono:
            c = EMBER
        if "u" in k.cls:
            c, m = MUTED, True
        if k.tag == "code":
            m = True
        _walk(k, b, c, m, out)


def runs_of(node, mono=False, base_color=None, keep_ws=False):
    out = []
    _walk(node, False, base_color, mono, out)
    merged = []
    for t, b, c, m in out:
        if not keep_ws:
            t = re.sub(r"\s+", " ", t)
        if t == "":
            continue
        if merged and merged[-1][1] == b and merged[-1][2] == c and merged[-1][3] == m:
            merged[-1] = (merged[-1][0] + t, b, c, m)
        else:
            merged.append((t, b, c, m))
    if merged:
        merged[0] = (merged[0][0].lstrip() if not keep_ws else merged[0][0],
                     merged[0][1], merged[0][2], merged[0][3])
        merged[-1] = (merged[-1][0].rstrip() if not keep_ws else merged[-1][0].rstrip("\n"),
                      merged[-1][1], merged[-1][2], merged[-1][3])
    return [r for r in merged if r[0] != ""]


def plain(node):
    return "".join(t for t, _, _, _ in runs_of(node)).replace(BR, " ")


# ─────────────────────────────────────────────────────────────
# 그리기 도우미
# ─────────────────────────────────────────────────────────────
def box(slide, x, y, w, h, fill=None, line=None, lw=0.75, radius=0.045, shape=None):
    sh = slide.shapes.add_shape(
        shape or MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h))
    if shape is None:
        try:
            sh.adjustments[0] = radius
        except Exception:
            pass
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(lw)
    sh.shadow.inherit = False
    return sh


def rect(slide, x, y, w, h, fill):
    return box(slide, x, y, w, h, fill=fill, line=None, shape=MSO_SHAPE.RECTANGLE)


def text(slide, x, y, w, h, runs, size=12, color=INK, bold=False, font=F_SANS,
         align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=1.06, italic=False,
         space_after=0):
    size = size * TS
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor

    if isinstance(runs, str):
        runs = [(runs, bold, color, font == F_MONO)]

    lines = [[]]
    for t, b, c, m in runs:
        parts = t.split(BR)
        for i, p in enumerate(parts):
            if i:
                lines.append([])
            if p:
                lines[-1].append((p, b, c, m))
    if not lines:
        lines = [[]]

    for i, ln in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        para.line_spacing = spacing
        if space_after:
            para.space_after = Pt(space_after)
        for t, b, c, m in ln:
            r = para.add_run()
            r.text = t
            r.font.size = Pt(size)
            r.font.name = F_MONO if m else font
            r.font.bold = bold or b
            r.font.italic = italic
            r.font.color.rgb = c if c is not None else color
    return tb


def est_lines(runs, chars_per_line):
    n = sum(len(t) for t, _, _, _ in runs if t != BR)
    brs = sum(t.count(BR) for t, _, _, _ in runs)
    return max(1, brs + 1, int(n / max(8, chars_per_line)) + 1)


# 한글은 글자 하나가 글자 크기와 거의 같은 폭을 차지한다.
# 폭(인치)과 글자 크기(pt)로 한 줄에 들어가는 글자 수를 잡는다.
def cpl(width_in, pt):
    return max(8, int(width_in * 72 / (pt * TS * 1.02)))


def label_font(s):
    """숫자·영문 라벨만 Georgia 이탤릭. 한글은 시스템 산세리프."""
    return F_SERIF if re.fullmatch(r"[\x00-\x7F·\s]*", s or "") else F_SANS


def mono_lines(node, width_in=None, pt=None):
    """고정폭 블록의 실제 줄 수 — 줄바꿈까지 세어야 상자 높이가 맞는다."""
    raw = "".join(t for t, _, _, _ in runs_of(node, mono=True, keep_ws=True))
    lines = raw.split("\n")
    if not width_in or not pt:
        return max(1, len(lines))
    cap = max(8, width_in * 72 / (pt * TS * 0.60))     # Consolas 한 글자 폭
    total = 0
    for ln in lines:
        # 한글은 고정폭에서 두 칸을 차지한다
        wide = sum(2 if ord(ch) > 0x1100 else 1 for ch in ln)
        total += max(1, -(-wide // int(cap)))
    return max(1, total)


def mono_h(node, pad, per_line, width_in=None, pt=None):
    return pad + per_line * TS * mono_lines(node, width_in, pt)


def card_min_h(c, tw):
    """카드 하나가 내용을 다 담는 데 필요한 높이."""
    h = 0.34 * TS
    kids = c.kids_el()
    if any("ic-badge" in k.cls for k in kids):
        h += 0.30
    if any("cap" in k.cls for k in kids):
        h += 0.22
    for k in kids:
        if "ic-badge" in k.cls or "cap" in k.cls:
            continue
        if k.tag == "h3":
            h += 0.25 * est_lines(runs_of(k), cpl(tw, 13)) + 0.07
        elif k.tag == "p":
            h += 0.205 * est_lines(runs_of(k), cpl(tw, 10.5)) + 0.07
        elif "cmd" in k.cls:
            h += mono_h(k, 0.20, 0.163, tw - 0.32, 9.5) + 0.08
        elif "prompt" in k.cls:
            h += mono_h(k, 0.24, 0.170, tw - 0.44, 9.5) + 0.08
        elif k.tag == "ul":
            h += 0.30 * max(1, len(k.find_all("li")))
        elif "steps" in k.cls:
            h += 0.30 * max(1, len(k.kids_el()))
    return h


# ─────────────────────────────────────────────────────────────
# 블록 렌더러
# ─────────────────────────────────────────────────────────────
def r_cards(slide, node, x, y, w, h):
    cards = [c for c in node.kids_el() if "card" in c.cls]
    if not cards:
        return
    cols = 3 if "c3" in node.cls else (4 if "c4" in node.cls else
                                       (2 if "c2" in node.cls else min(len(cards), 3)))
    cols = min(cols, len(cards))
    rows = (len(cards) + cols - 1) // cols
    gx, gy = 0.20, 0.18
    cw = (w - gx * (cols - 1)) / cols
    ch = (h - gy * (rows - 1)) / rows

    for i, c in enumerate(cards):
        cx = x + (i % cols) * (cw + gx)
        cy = y + (i // cols) * (ch + gy)
        border = ACCENT if "accent" in c.cls else LINE
        fill = TINT_TEAL if "accent" in c.cls else (TINT if "flat" in c.cls else SURFACE)
        style = c.attrs.get("style", "")
        if "--ember" in style:
            border = EMBER
        elif "--bad" in style:
            border = BAD
        box(slide, cx, cy, cw, ch, fill=fill, line=border, lw=0.9)

        pad = 0.17
        ty = cy + pad
        tw = cw - pad * 2

        badge = [k for k in c.kids_el() if "ic-badge" in k.cls]
        if badge:
            col = EMBER if "ember" in badge[0].cls else ACCENT
            box(slide, cx + pad, ty, 0.20, 0.20, fill=col, line=None,
                shape=MSO_SHAPE.OVAL)
            ty += 0.30

        cap = [k for k in c.kids_el() if "cap" in k.cls]
        if cap:
            s = plain(cap[0])
            fnt = label_font(s)
            text(slide, cx + pad, ty, tw, 0.18, s, size=9.5,
                 color=MUTED, font=fnt, italic=(fnt == F_SERIF))
            ty += 0.22

        for k in c.kids_el():
            if k.tag == "h3":
                rr = runs_of(k)
                hh = 0.25 * est_lines(rr, cpl(tw, 13))
                clr = INK
                st = k.attrs.get("style", "")
                if "--accent" in st:
                    clr = ACCENT
                elif "--ember" in st:
                    clr = EMBER
                elif "--bad" in st:
                    clr = BAD
                text(slide, cx + pad, ty, tw, hh, rr, size=13, color=clr, bold=True)
                ty += hh + 0.07
            elif k.tag == "p":
                rr = runs_of(k)
                hh = 0.205 * est_lines(rr, cpl(tw, 10.5))
                text(slide, cx + pad, ty, tw, hh, rr, size=10.5, color=MUTED,
                     spacing=1.12)
                ty += hh + 0.07
            elif "cmd" in k.cls:
                hh = mono_h(k, 0.20, 0.163, tw - 0.32, 9.5)
                r_cmd(slide, k, cx + pad, ty, tw, hh, small=True)
                ty += hh + 0.08
            elif "prompt" in k.cls:
                hh = mono_h(k, 0.24, 0.170, tw - 0.44, 9.5)
                r_prompt(slide, k, cx + pad, ty, tw, hh, small=True)
                ty += hh + 0.08
            elif k.tag == "ul":
                hh = max(0.2, cy + ch - ty - pad)
                r_bul(slide, k, cx + pad, ty, tw, hh)
                ty += hh
            elif "steps" in k.cls:
                hh = max(0.2, min(0.30 * len(k.kids_el()), cy + ch - ty - pad))
                r_steps(slide, k, cx + pad, ty, tw, hh, small=True)
                ty += hh + 0.05


def r_steps(slide, node, x, y, w, h, small=False):
    steps = [s for s in node.kids_el() if "step" in s.cls]
    if not steps:
        return
    gap = 0.10
    sh = (h - gap * (len(steps) - 1)) / len(steps)
    d = 0.24 if not small else 0.20
    for i, s in enumerate(steps):
        sy = y + i * (sh + gap)
        n = [k for k in s.kids_el() if "n" in k.cls]
        tx = [k for k in s.kids_el() if "tx" in k.cls]
        col = EMBER if (n and "e" in n[0].cls) else ACCENT
        box(slide, x, sy + 0.02, d, d, fill=col, line=None, shape=MSO_SHAPE.OVAL)
        text(slide, x, sy + 0.045, d, d, plain(n[0]) if n else str(i + 1),
             size=9.5 if small else 10.5, color=SURFACE, font=F_SERIF,
             align=PP_ALIGN.CENTER)
        if tx:
            text(slide, x + d + 0.14, sy, w - d - 0.14, sh, runs_of(tx[0]),
                 size=10.5 if small else 12.5, color=INK, spacing=1.14)


def r_cmd(slide, node, x, y, w, h, small=False):
    big = "big" in node.cls
    size = 9.5 if small else (17 if big else 12.5)
    rr = runs_of(node, mono=True, base_color=CODE_FG, keep_ws=True)
    rr = [(t.replace("\n", BR), b, c, m) for t, b, c, m in rr]
    nlines = max(1, sum(t.count(BR) for t, _, _, _ in rr) + 1)
    box(slide, x, y, w, h, fill=CODE_BG, line=None, radius=0.05)
    pad = 0.16
    text(slide, x + pad, y + pad * 0.6, w - pad * 2, h - pad * 1.2, rr,
         size=size, color=CODE_FG, font=F_MONO,
         anchor=MSO_ANCHOR.MIDDLE, spacing=1.22,
         align=PP_ALIGN.CENTER if (big and nlines == 1) else PP_ALIGN.LEFT)


def r_prompt(slide, node, x, y, w, h, small=False):
    rr = runs_of(node, mono=True, base_color=INK, keep_ws=True)
    rr = [(t.replace("\n", BR), b, c, m) for t, b, c, m in rr]
    nlines = max(1, sum(t.count(BR) for t, _, _, _ in rr) + 1)
    size = 9.5 if small else max(8.5, min(12.5, (h * 72 * 0.82) / max(1, nlines)))
    box(slide, x, y, w, h, fill=TINT, line=LINE_SOFT, lw=0.75)
    rect(slide, x, y, 0.055, h, EMBER)
    text(slide, x + 0.22, y + 0.10, w - 0.40, h - 0.20, rr, size=size,
         color=INK, font=F_MONO, spacing=1.20, anchor=MSO_ANCHOR.MIDDLE)


def r_note(slide, node, x, y, w, h):
    good = "good" in node.cls
    col = ACCENT if good else EMBER
    fill = TINT_TEAL if good else TINT_EMB
    box(slide, x, y, w, h, fill=fill, line=None, radius=0.05)
    rect(slide, x, y, 0.055, h, col)
    ps = [k for k in node.kids_el() if k.tag == "p"]
    rr = runs_of(ps[0]) if ps else runs_of(node)
    text(slide, x + 0.24, y + 0.08, w - 0.46, h - 0.16, rr, size=11.5,
         color=INK, spacing=1.16, anchor=MSO_ANCHOR.MIDDLE)


def r_vs(slide, node, x, y, w, h):
    panes = [p for p in node.kids_el() if "pane" in p.cls]
    if not panes:
        return
    aw = 0.34
    pw = (w - aw) / len(panes) if len(panes) > 1 else w
    for i, p in enumerate(panes):
        px = x + i * (pw + aw)
        if "pass" in p.cls:
            bd, fl = ACCENT, TINT_TEAL
        elif "fail" in p.cls:
            bd, fl = BAD, TINT_BAD
        else:
            bd, fl = LINE, SURFACE
        box(slide, px, y, pw, h, fill=fl, line=bd, lw=0.9)
        pad = 0.20
        ty = y + pad
        for k in p.kids_el():
            if "hd" in k.cls:
                clr = ACCENT if "pass" in p.cls else (BAD if "fail" in p.cls else INK)
                st = k.attrs.get("style", "")
                if "--muted" in st:
                    clr = MUTED
                elif "--ink" in st:
                    clr = INK
                text(slide, px + pad, ty, pw - pad * 2, 0.28, runs_of(k),
                     size=12.5, color=clr, bold=True)
                ty += 0.36
            elif "screen" in k.cls:
                if "ok" in k.cls:
                    bg, fg = ACCENT, SURFACE
                elif "err" in k.cls:
                    bg, fg = BAD, SURFACE
                else:
                    bg, fg = CODE_BG, CODE_FG
                box(slide, px + pad, ty, pw - pad * 2, 0.46, fill=bg, line=None)
                text(slide, px + pad, ty, pw - pad * 2, 0.46, plain(k), size=11,
                     color=fg, font=F_MONO, align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE)
                ty += 0.56
            elif k.tag == "p":
                rr = runs_of(k)
                hh = 0.215 * est_lines(rr, cpl(pw - pad * 2, 11))
                text(slide, px + pad, ty, pw - pad * 2, hh, rr, size=11,
                     color=INK, spacing=1.16)
                ty += hh + 0.07
    if len(panes) > 1:
        for i in range(len(panes) - 1):
            ax = x + pw + i * (pw + aw)
            text(slide, ax, y + h / 2 - 0.16, aw, 0.32, "→", size=17,
                 color=MUTED, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def r_table(slide, node, x, y, w, h):
    tbl = node.find_all("table")
    tbl = tbl[0] if tbl else node
    heads = tbl.find_all("th")
    rows = [r for r in tbl.find_all("tr") if r.find_all("td")]
    ncols = max(1, len(heads) or len(rows[0].find_all("td")))
    nrows = len(rows) + (1 if heads else 0)

    gf = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y),
                                Inches(w), Inches(h))
    t = gf.table
    t.first_row = bool(heads)
    t.horz_banding = False
    if ncols == 2:
        t.columns[0].width = Emu(int(Inches(w) * 0.36))
        t.columns[1].width = Emu(int(Inches(w) * 0.64))

    rh = Emu(int(Inches(h) / nrows))
    for r in t.rows:
        r.height = rh

    def fill_cell(cell, rr, size, bold, color, bg):
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg
        cell.margin_left = cell.margin_right = Inches(0.12)
        cell.margin_top = cell.margin_bottom = Inches(0.045)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.line_spacing = 1.06
        for tt, b, c, m in rr:
            for j, seg in enumerate(tt.split(BR)):
                if j:
                    p = tf.add_paragraph()
                    p.line_spacing = 1.06
                if not seg:
                    continue
                run = p.add_run()
                run.text = seg
                run.font.size = Pt(size)
                run.font.name = F_MONO if m else F_SANS
                run.font.bold = bold or b
                run.font.color.rgb = c if c is not None else color

    ri = 0
    if heads:
        for ci, hcell in enumerate(heads[:ncols]):
            fill_cell(t.cell(0, ci), runs_of(hcell), 11.5, True, INK, GROUND)
        ri = 1
    for r in rows:
        pick = "pick" in r.cls
        tds = r.find_all("td")[:ncols]
        for ci, td in enumerate(tds):
            bg = TINT_TEAL if pick else SURFACE
            fill_cell(t.cell(ri, ci), runs_of(td), 11, False,
                      INK if ci == 0 else INK, bg)
        ri += 1


def r_map(slide, node, x, y, w, h):
    legs = [l for l in node.kids_el() if "leg" in l.cls]
    if not legs:
        return
    gx = 0.16
    lw = (w - gx * (len(legs) - 1)) / len(legs)
    rect(slide, x + lw / 2, y + 0.30, w - lw, 0.02, LINE)
    for i, l in enumerate(legs):
        lx = x + i * (lw + gx)
        on = "on" in l.cls
        col = ACCENT if on else MUTED
        box(slide, lx + lw / 2 - 0.16, y + 0.14, 0.32, 0.32,
            fill=col if on else SURFACE, line=col, lw=1.1, shape=MSO_SHAPE.OVAL)
        ty = y + 0.58
        tm = [k for k in l.kids_el() if "t" in k.cls]
        if tm:
            s = plain(tm[0])
            fnt = label_font(s)
            text(slide, lx, ty, lw, 0.20, s, size=10, color=EMBER, font=fnt,
                 italic=(fnt == F_SERIF), align=PP_ALIGN.CENTER)
            ty += 0.22
        h3 = [k for k in l.kids_el() if k.tag == "h3"]
        if h3:
            text(slide, lx, ty, lw, 0.26, plain(h3[0]), size=12.5, color=INK,
                 bold=True, align=PP_ALIGN.CENTER)
            ty += 0.30
        p = [k for k in l.kids_el() if k.tag == "p"]
        if p:
            text(slide, lx, ty, lw, max(0.2, y + h - ty), plain(p[0]), size=10,
                 color=MUTED, align=PP_ALIGN.CENTER, spacing=1.12)


def r_recap(slide, node, x, y, w, h):
    rows = [r for r in node.kids_el() if "r" in r.cls]
    if not rows:
        return
    gap = 0.08
    rh = (h - gap * (len(rows) - 1)) / len(rows)
    for i, r in enumerate(rows):
        ry = y + i * (rh + gap)
        box(slide, x, ry + rh / 2 - 0.10, 0.20, 0.20, fill=ACCENT, line=None,
            shape=MSO_SHAPE.OVAL)
        spans = [k for k in r.kids_el() if k.tag == "span"]
        rr = runs_of(spans[0]) if spans else runs_of(r)
        text(slide, x + 0.34, ry, w - 0.34, rh, rr, size=12.5, color=INK,
             anchor=MSO_ANCHOR.MIDDLE)


def r_links(slide, node, x, y, w, h):
    links = node.find_all("a")
    if not links:
        return
    gx = 0.18
    lw = (w - gx * (len(links) - 1)) / len(links)
    for i, a in enumerate(links):
        lx = x + i * (lw + gx)
        box(slide, lx, y, lw, h, fill=TINT, line=LINE, lw=0.75)
        us = [k for k in a.kids_el() if "u" in k.cls]
        label = "".join(t for t, _, _, _ in runs_of(a) if True)
        url = plain(us[0]) if us else ""
        if url:
            label = label.replace(url, "").strip()
        text(slide, lx + 0.16, y + 0.10, lw - 0.32, h * 0.45, label, size=11.5,
             color=INK, bold=True)
        if url:
            text(slide, lx + 0.16, y + h * 0.52, lw - 0.32, h * 0.40, url,
                 size=9.5, color=MUTED, font=F_MONO)


def r_bul(slide, node, x, y, w, h):
    lis = node.find_all("li")
    if not lis:
        return
    warn = "warn" in node.cls
    gap = 0.06
    rh = (h - gap * (len(lis) - 1)) / len(lis)
    for i, li in enumerate(lis):
        ly = y + i * (rh + gap)
        box(slide, x, ly + rh / 2 - 0.045, 0.09, 0.09,
            fill=EMBER if warn else ACCENT, line=None, shape=MSO_SHAPE.OVAL)
        spans = [k for k in li.kids_el() if k.tag == "span"]
        rr = runs_of(spans[0]) if spans else runs_of(li)
        text(slide, x + 0.22, ly, w - 0.22, rh, rr, size=11, color=INK,
             anchor=MSO_ANCHOR.MIDDLE, spacing=1.12)


# 블록 종류 → (렌더러, 가중치, 최소 높이)
def img_src(node):
    for k in node.find_all("img"):
        u = k.attrs.get("src")
        if u:
            return u
    return None


def r_photo(slide, node, x, y, w, h):
    src = img_src(node)
    path = photo_file(src, w, h) if src else None
    if path:
        slide.shapes.add_picture(path, Inches(x), Inches(y),
                                 Inches(w), Inches(h))
    else:
        rect(slide, x, y, w, h, RGBColor(*PLATE))
    cred = node.find_all("span", "credit")
    if cred:
        text(slide, x, y + h - 0.30, w - 0.14, 0.24, plain(cred[0]),
             size=8, color=RGBColor(0xC8, 0xD8, 0xDA),
             align=PP_ALIGN.RIGHT)


def classify(n):
    """블록 종류 -> (그리는 함수, 선호 높이, 최소 높이).

    글자가 TS 배 커졌으므로 높이 어림값도 같은 배율로 키운다.  사진은
    비율이 정해진 상자라 배율을 먹이지 않는다."""
    f, wt, mn = _classify(n)
    if f in (None, r_photo):
        return (f, wt, mn)
    return (f, wt * TS, mn * TS)


def _classify(n):
    if "photo" in n.cls:
        hgt = 1.28 if "short" in n.cls else 1.65
        return (r_photo, hgt, hgt)
    if "cards" in n.cls:
        cards = [c for c in n.kids_el() if "card" in c.cls]
        cols = min(3 if "c3" in n.cls else (4 if "c4" in n.cls else 2),
                   max(1, len(cards)))
        rows = max(1, (len(cards) + cols - 1) // cols)
        tw = ((W - MX * 2) - 0.20 * (cols - 1)) / cols - 0.34
        ch = max([card_min_h(c, tw) for c in cards] or [1.2])
        mn = ch * rows + 0.18 * (rows - 1)
        return (r_cards, 2.3 * rows, mn)
    if "steps" in n.cls:
        k = max(1, len(n.kids_el()))
        return (r_steps, 0.62 * k, 0.40 * k)
    if "cmd" in n.cls:
        big = "big" in n.cls
        nl = mono_lines(n, W - MX * 2 - 0.32, 17 if big else 12.5)
        hgt = (0.62 if big else 0.42) + (0.34 if big else 0.26) * (nl - 1)
        return (r_cmd, hgt, hgt)
    if "prompt" in n.cls:
        hgt = 0.34 + 0.215 * mono_lines(n, W - MX * 2 - 0.44, 12.5)
        return (r_prompt, hgt, min(hgt, 3.4))
    if "note" in n.cls:
        ps = [k for k in n.kids_el() if k.tag == "p"]
        rr = runs_of(ps[0]) if ps else runs_of(n)
        nl = est_lines(rr, cpl(W - MX * 2 - 0.7, 11.5))
        hgt = 0.28 + 0.245 * nl
        return (r_note, hgt, hgt)
    if "vs" in n.cls:
        return (r_vs, 2.6, 1.7)
    if "tw" in n.cls or n.tag == "table":
        rows = len([r for r in n.find_all("tr")])
        return (r_table, 0.46 * max(2, rows), 0.34 * max(2, rows))
    if "map" in n.cls:
        return (r_map, 1.9, 1.5)
    if "recap" in n.cls:
        k = max(1, len(n.kids_el()))
        return (r_recap, 0.42 * k, 0.30 * k)
    if "links" in n.cls:
        return (r_links, 0.80, 0.62)
    if n.tag == "ul":
        k = max(1, len(n.find_all("li")))
        return (r_bul, 0.40 * k, 0.30 * k)
    if n.tag == "p":
        rr = runs_of(n)
        nl = est_lines(rr, cpl(W - MX * 2, 13))
        hgt = 0.30 * nl
        return ("p", hgt, hgt)
    return (None, 0, 0)


def r_lead(slide, node, x, y, w, h):
    text(slide, x, y, w, h, runs_of(node), size=14, color=MUTED, spacing=1.18)


# ─────────────────────────────────────────────────────────────
# 슬라이드 만들기
# ─────────────────────────────────────────────────────────────
def cover(slide, sec):
    rect(slide, 0, 0, W, H, SURFACE)
    bleed = [k for k in sec.find_all("div", "photo") if "bleed" in k.cls]
    if bleed:
        src = img_src(bleed[0])
        path = photo_file(src, W, H, scrim=True) if src else None
        if path:                       # 글보다 먼저 놓아야 뒤에 깔린다
            slide.shapes.add_picture(path, 0, 0, Inches(W), Inches(H))
    rect(slide, 0, 0, W, 0.10, ACCENT)
    kick = sec.find_all("div", "kicker")
    h1 = sec.find_all("h1")
    meta = sec.find_all("div", "meta")

    y = 2.15
    if kick:
        text(slide, MX, y, W - MX * 2, 0.34, plain(kick[0]), size=13.5,
             color=EMBER, bold=True)
        y += 0.50
    if h1:
        rr = runs_of(h1[0])
        text(slide, MX, y, W - MX * 2, 1.9, rr, size=40, color=INK, bold=True,
             spacing=1.16)
        y += 1.95
    rect(slide, MX, y, 2.0, 0.035, EMBER)
    y += 0.42
    if meta:
        items = [plain(d) for d in meta[0].kids_el()]
        text(slide, MX, y, W - MX * 2, 0.4, "   ·   ".join(items), size=14,
             color=MUTED, font=F_MONO)


def build_slide(prs, sec, idx, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect(slide, 0, 0, W, H, SURFACE)

    if "cover" in sec.cls:
        cover(slide, sec)
        return

    # 상단 진행 바
    rect(slide, 0, 0, W, 0.055, LINE_SOFT)
    rect(slide, 0, 0, W * (idx / max(1, total - 1)), 0.055, ACCENT)

    y = TOP

    eb = sec.find_all("div", "eyebrow")
    if eb:
        e = eb[0]
        num = [k for k in e.kids_el() if "num" in k.cls]
        tm = [k for k in e.kids_el() if "time" in k.cls]
        label = "".join(t for t, _, _, _ in runs_of(e))
        for k in num + tm:
            label = label.replace(plain(k), "")
        label = label.strip(" ·")
        cx = MX
        if num:
            text(slide, cx, y, 0.5, 0.26, plain(num[0]), size=13, color=EMBER,
                 font=F_SERIF, italic=True)
            cx += 0.44
        rect(slide, cx, y + 0.13, 0.34, 0.02, LINE)
        cx += 0.48
        text(slide, cx, y, 6.0, 0.26, label, size=12, color=MUTED)
        if tm:
            text(slide, W - MX - 2.4, y, 2.4, 0.26, plain(tm[0]), size=12,
                 color=EMBER, align=PP_ALIGN.RIGHT)
        y += 0.40

    h1 = sec.find_all("h1")
    if h1:
        rr = runs_of(h1[0])
        nl = est_lines(rr, 30)
        hh = 0.52 * TS * nl
        text(slide, MX, y, W - MX * 2, hh, rr, size=27, color=INK, bold=True,
             spacing=1.14)
        y += hh + 0.16

    leads = [k for k in sec.kids_el() if k.tag == "p" and "lead" in k.cls]
    if leads:
        rr = runs_of(leads[0])
        hh = 0.31 * TS * est_lines(rr, cpl(W - MX * 2, 14))
        r_lead(slide, leads[0], MX, y, W - MX * 2, hh)
        y += hh + 0.14

    fill = sec.find_all("div", "fill")
    blocks = []
    src = fill[0].kids_el() if fill else [k for k in sec.kids_el()
                                          if k.tag not in ("h1",) and "eyebrow" not in k.cls]
    for n in src:
        if n.tag == "p" and "lead" in n.cls:
            continue
        # <div> 하나로 감싼 cmd-label + cmd 묶음 풀기
        kids = n.kids_el()
        if (n.tag == "div" and not n.cls and kids):
            for k in kids:
                if "cmd-label" in k.cls:
                    blocks.append(("label", k, 0.30, 0.26))
                else:
                    f, wt, mn = classify(k)
                    if f:
                        blocks.append((f, k, wt, mn))
            continue
        f, wt, mn = classify(n)
        if f:
            blocks.append((f, n, wt, mn))

    if not blocks:
        return

    avail = BOT - y
    gap = 0.20
    avail -= gap * (len(blocks) - 1)
    wt_sum = sum(b[2] for b in blocks) or 1
    mins = [b[3] for b in blocks]
    if sum(mins) > avail:
        scale = avail / sum(mins)
        heights = [m * scale for m in mins]
        off = 0.0
        if scale < 0.94:
            print(f"  [넘침 주의] {idx + 1}장 — 내용이 {1 / scale:.2f}배 많아 "
                  f"{scale:.0%}로 줄였습니다. 슬라이드를 나누는 편이 낫습니다.")
    else:
        # 남는 공간은 나눠 주되 블록마다 상한을 둔다.
        # 그래도 남으면 위아래로 갈라 본문을 세로 가운데로 보낸다.
        caps = [m * 0.34 for m in mins]
        heights = list(mins)
        left = avail - sum(mins)
        for _ in range(3):
            pool = [i for i in range(len(heights)) if heights[i] < mins[i] + caps[i]]
            if not pool or left <= 0.005:
                break
            wsum = sum(blocks[i][2] for i in pool) or 1
            used = 0.0
            for i in pool:
                add = min(left * blocks[i][2] / wsum,
                          mins[i] + caps[i] - heights[i])
                heights[i] += add
                used += add
            left -= used
        off = left / 2

    cy = y + off
    for (f, n, _, _), hh in zip(blocks, heights):
        if f == "p":
            text(slide, MX, cy, W - MX * 2, hh, runs_of(n), size=13, color=INK,
                 spacing=1.16)
        elif f == "label":
            text(slide, MX, cy, W - MX * 2, hh, plain(n), size=11, color=MUTED,
                 font=F_MONO)
        else:
            f(slide, n, MX, cy, W - MX * 2, hh)
        cy += hh + gap

    # 하단 chrome
    rect(slide, MX, 6.98, W - MX * 2, 0.015, LINE_SOFT)
    text(slide, MX, 7.06, 6.0, 0.28, sec.attrs.get("data-sec", ""), size=11,
         color=MUTED)
    text(slide, W - MX - 2.0, 7.06, 2.0, 0.28, f"{idx + 1} / {total}", size=11,
         color=MUTED, font=F_SERIF, align=PP_ALIGN.RIGHT)


def main():
    here = os.path.dirname(os.path.abspath(__file__))
    src = os.path.join(here, "vibecoding-teacher-training.html")
    out = os.path.join(here, "vibecoding-teacher-training.pptx")

    raw = open(src, encoding="utf-8").read()
    body = raw[raw.index('<div class="deck">'):]
    body = body[:body.index("<script>")]
    body = re.sub(r"<!--.*?-->", "", body, flags=re.S)

    dom = DOM()
    dom.feed(body)
    sections = [n for n in dom.root.find_all("section") if "slide" in n.cls]
    if not sections:
        sys.exit("슬라이드를 찾지 못했습니다.")

    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)

    total = len(sections)
    for i, sec in enumerate(sections):
        build_slide(prs, sec, i, total)

    prs.save(out)
    print(f"{total}장 -> {out}")


if __name__ == "__main__":
    main()
