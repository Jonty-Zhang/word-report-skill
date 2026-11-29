#!/usr/bin/env python3
"""插图样式：画出来像人做的期刊插图，不像 AI 模板。规则见 references/figure-style.md。

配色方案由用户选（见 references/figure-style.md 第五节），用 use(scheme=..., palette=...) 设定：
- "mono"   黑白灰：黑线白底、灰度填充，用线型和数据点符号区分曲线。没法问用户时用它。
- "accent" 灰色加一种主色：要突出的那组用色板主色，其余黑、灰。
- "color"  彩色：低饱和色板，默认“雾蓝杏橙”（mist），另有 teal / earth / morandi。
颜色的用法：曲线、折线用色板颜色略加深（细线才看得清）；柱子、面积用色板原色再调淡，保持柔和。
不用深蓝（藏青、海军蓝、#0072B2、matplotlib 默认 #1f77b4）、Excel 默认配色、彩虹色、大面积高饱和红绿。
三种方案的版式一样：四边坐标框、刻度朝内、黑字、直角框，都不用彩色字、圆角彩框、阴影和箭头注释。

用法::

    import figure_style as fs
    fs.use(text_pt=10.5, scheme="mono")        # 图中文字与表格内容同字号；word-academic 用 9
    fig, ax = fs.figure(width_cm=12)           # 按印到纸上的实际尺寸作图，字号才是真的
    for st, (x, y, name) in zip(fs.line_styles(3), series):
        ax.plot(x, y, label=name, **st)        # 黑色实线+■、虚线+●、点划线+▲……
    fs.axis_labels(ax, "$t$/ms", "$U$/V")      # 标目写“量/单位”，量的符号用 $…$ 排斜体
    ax.legend()                                # 无边框，放在图内空白处
    fs.save(fig, "curve.png")                  # 600 dpi PNG，插入时用 width_cm 与作图宽度一致

    fig, ax = fs.diagram(14, 6)                # 框图：坐标单位就是 cm
    a = fs.box(ax, 3, 4.5, "数据采集")
    b = fs.box(ax, 3, 1.5, "预处理")
    fs.arrow(ax, a, b)
"""
from __future__ import annotations

import warnings

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib import font_manager, rcParams  # noqa: E402
from matplotlib.patches import FancyArrowPatch, Polygon, Rectangle  # noqa: E402

CM = 1 / 2.54
# 中文用宋体，西文和数字用 Times New Roman（中文期刊插图的通行做法）。按顺序找本机有的字体。
CJK_FONTS = ["SimSun", "Songti SC", "STSong", "Source Han Serif SC", "Noto Serif CJK SC", "AR PL UMing CN"]
LATIN_FONTS = ["Times New Roman", "Times", "Nimbus Roman", "TeX Gyre Termes", "STIXGeneral", "DejaVu Serif"]

LINE_PT = 1.0          # 数据曲线 1 磅
AXIS_PT = 0.75         # 坐标轴、框线 0.75 磅
MARKER_PT = 4.0        # 数据点符号 4 磅
# 单色：黑线；区分靠线型 + 符号（实心/空心交替）
LINESTYLES = ["-", "--", "-.", ":", (0, (5, 1, 1, 1, 1, 1))]
MARKERS = ["s", "o", "^", "D", "v", "x"]
# 柱、面的灰度填充：白、浅灰、深灰、斜线、交叉线、网点，边框一律黑色
FILLS = [("white", ""), ("#BFBFBF", ""), ("#595959", ""), ("white", "////"), ("white", "xxxx"), ("white", "....")]
# 彩色：四套低饱和色板，每套前 7 色循环使用，第 1 色是主色（accent 方案也用它）
PALETTES = {
    "mist":    ["#6FA0CC", "#F0A472", "#82BE9E", "#E6C661", "#A895CF", "#E58D8B", "#86C4D4"],   # 雾蓝杏橙（默认）
    "teal":    ["#3F8F8B", "#E59A6A", "#8DB07A", "#E2B84E", "#8E7FBF", "#76A8D0", "#C97A80"],   # 青绿主调
    "earth":   ["#6A9A50", "#D3855D", "#DDAE4A", "#7F6DAA", "#5EA79F", "#B4677B", "#A68A64"],   # 大地色，不用蓝
    "morandi": ["#8AA6BF", "#D49C8C", "#9DB596", "#D9BC82", "#A99CC6", "#94BFC4", "#C7A0B2"],   # 浅莫兰迪
}
PALETTE_NAMES = {"mist": "雾蓝杏橙", "teal": "青绿主调", "earth": "大地色", "morandi": "浅莫兰迪"}
SCHEMES = ("mono", "accent", "color")
LINE_DARKEN = 0.82     # 曲线：色板颜色乘 0.82，略深一点，细线才看得清
FILL_TINT = 0.22       # 柱子、面积：色板颜色向白色混 22%，饱和度压到 0.55 以下
OTHER_GREYS = ["#C9C9C9", "#ADADAD", "#8F8F8F", "#737373"]   # accent 方案里非重点柱子的灰

_TEXT_PT = 10.5
_SCHEME = "mono"
_PALETTE = "mist"


def _hex(rgb):
    return "#%02X%02X%02X" % tuple(max(0, min(255, round(c * 255))) for c in rgb)


def _rgb(hexcolor):
    h = hexcolor.lstrip("#")
    return tuple(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))


def is_deep_blue(color: str) -> bool:
    """深蓝（藏青、海军蓝、钢蓝，如 #0072B2、#1f77b4）：色相在蓝区、饱和度 ≥ 0.45、明度 ≤ 0.75。一律不用。"""
    import colorsys
    h, s, v = colorsys.rgb_to_hsv(*_rgb(color))
    return 0.53 <= h <= 0.70 and s >= 0.45 and v <= 0.75


def darken(color: str, factor: float = LINE_DARKEN) -> str:
    """颜色按比例变深，用于曲线、折线。蓝色加深后会变成深蓝，这时保持原色。"""
    out = _hex(tuple(c * factor for c in _rgb(color)))
    return color if is_deep_blue(out) else out


def tint(color: str, amount: float = FILL_TINT) -> str:
    """颜色向白色混合，amount=0 原色、1 纯白，用于柱子、面积、区间带。"""
    return _hex(tuple(c + (1 - c) * amount for c in _rgb(color)))


def palette() -> list:
    """当前色板的 7 种颜色（原色）。"""
    return list(PALETTES[_PALETTE])


def accent() -> str:
    """主色：当前色板的第 1 色。"""
    return PALETTES[_PALETTE][0]


def _pick(cands):
    have = {f.name for f in font_manager.fontManager.ttflist}
    return [c for c in cands if c in have]


def use(text_pt: float = 10.5, scheme: str = "mono", palette: str = "mist"):
    """设置全局样式。text_pt 是图中所有文字（刻度、标目、图例、框内文字）印出来的字号；
    scheme 是用户选的配色方案："mono" 黑白灰、"accent" 灰色加一种主色、"color" 彩色；
    palette 是 accent / color 方案用的色板：mist（雾蓝杏橙，默认）/ teal / earth / morandi。"""
    global _TEXT_PT, _SCHEME, _PALETTE
    if scheme not in SCHEMES:
        raise ValueError(f"scheme 只能是 {SCHEMES}")
    if palette not in PALETTES:
        raise ValueError(f"palette 只能是 {tuple(PALETTES)}")
    _TEXT_PT, _SCHEME, _PALETTE = text_pt, scheme, palette
    latin, cjk = _pick(LATIN_FONTS), _pick(CJK_FONTS)
    if not cjk:
        warnings.warn("本机没有找到宋体类中文字体（SimSun、Songti SC、STSong……），图中中文会显示成方框；"
                      "装一个宋体，或者图里只用西文和符号。")
    rcParams.update({
        # 字体：西文 Times New Roman 优先，缺字时回退到宋体（matplotlib ≥ 3.6 逐字回退）
        "font.family": (latin[:1] or ["serif"]) + cjk[:1],
        "mathtext.fontset": "stix",
        "axes.unicode_minus": True,
        "pdf.fonttype": 42,
        "font.size": text_pt,
        "axes.labelsize": text_pt,
        "axes.titlesize": text_pt,
        "xtick.labelsize": text_pt,
        "ytick.labelsize": text_pt,
        "legend.fontsize": text_pt,
        # 坐标框：四边封闭、刻度朝内、四边都有刻度，没有网格线（中文期刊 Origin 图的样子）
        "axes.linewidth": AXIS_PT,
        "axes.edgecolor": "black",
        "axes.labelcolor": "black",
        "axes.facecolor": "white",
        "axes.grid": False,
        "axes.spines.top": True,
        "axes.spines.right": True,
        "axes.labelpad": 3,
        "axes.titlepad": 4,
        "xtick.direction": "in",
        "ytick.direction": "in",
        "xtick.top": True,
        "ytick.right": True,
        "xtick.major.size": 3,
        "ytick.major.size": 3,
        "xtick.major.width": AXIS_PT,
        "ytick.major.width": AXIS_PT,
        "xtick.minor.visible": False,
        "ytick.minor.visible": False,
        "xtick.color": "black",
        "ytick.color": "black",
        # 曲线与符号
        "lines.linewidth": LINE_PT,
        "lines.markersize": MARKER_PT,
        "lines.markeredgewidth": 0.75,
        "lines.color": "black",
        # 默认循环只换线型，不加数据点符号（直接 ax.plot 不会给每个点都画符号）；符号用 line_styles() 给
        "axes.prop_cycle": matplotlib.cycler(color=["black"] * 4, linestyle=LINESTYLES[:4]),
        "patch.linewidth": AXIS_PT,
        "patch.edgecolor": "black",
        "patch.force_edgecolor": True,
        "hatch.linewidth": 0.5,
        "hatch.color": "black",
        # 图例：无边框、无底色，放在图内空白处
        "legend.frameon": False,
        "legend.handlelength": 2.2,
        "legend.borderaxespad": 0.4,
        "legend.labelspacing": 0.3,
        # 导出
        "figure.facecolor": "white",
        "savefig.facecolor": "white",
        "savefig.dpi": 600,
        "savefig.bbox": None,                # 不裁边：导出尺寸就是作图尺寸，插入 Word 后字号不走样
        "figure.constrained_layout.use": True,
        "figure.constrained_layout.h_pad": 0.02,
        "figure.constrained_layout.w_pad": 0.02,
    })


def figure(width_cm: float = 12, height_cm: float | None = None, nrows: int = 1, ncols: int = 1, **kw):
    """按印到纸上的尺寸建图。不设标题：图号和图题写在 Word 的题注里（GB/T 7713.2 5.4.3）。"""
    h = height_cm or width_cm * (0.62 if ncols == 1 else 0.42) * nrows
    fig, axes = plt.subplots(nrows, ncols, figsize=(width_cm * CM, h * CM), **kw)
    return fig, axes


def line_styles(n: int, scheme: str | None = None, highlight: int = 0, hollow_every: int = 2):
    """n 条曲线的样式，按配色方案（默认取 use() 设定的）：
    mono   黑色，用线型 + 符号区分；
    accent 第 highlight 条用主色（略加深）实线，其余黑色、换线型；
    color  色板颜色略加深，实线，仍带不同符号（黑白打印也分得清）。"""
    scheme = scheme or _SCHEME
    pal = PALETTES[_PALETTE]
    out = []
    for i in range(n):
        if scheme == "color":
            color, ls = darken(pal[i % len(pal)]), "-"
        elif scheme == "accent":
            color = darken(pal[0]) if i == highlight else "black"
            others = [j for j in range(n) if j != highlight]
            ls = "-" if i == highlight else LINESTYLES[1 + others.index(i) % (len(LINESTYLES) - 1)]
        else:
            color, ls = "black", LINESTYLES[i % len(LINESTYLES)]
        st = {"color": color, "linestyle": ls, "marker": MARKERS[i % len(MARKERS)],
              "linewidth": LINE_PT, "markersize": MARKER_PT}
        if hollow_every and i % hollow_every == 1:
            st["markerfacecolor"] = "white"
        out.append(st)
    return out


def bar_styles(n: int, scheme: str | None = None, highlight: int = 0):
    """n 组柱子的样式，边框一律黑色细线：
    mono   白、浅灰、深灰、斜线、交叉线、网点；
    accent 第 highlight 组用主色（调淡），其余由浅到深的灰；
    color  色板颜色调淡后填充，低饱和、柔和。"""
    scheme = scheme or _SCHEME
    pal = PALETTES[_PALETTE]
    out = []
    for i in range(n):
        if scheme == "color":
            out.append({"facecolor": tint(pal[i % len(pal)]), "edgecolor": "black", "linewidth": AXIS_PT})
        elif scheme == "accent":
            k = [j for j in range(n) if j != highlight].index(i) if i != highlight else None
            fc = tint(pal[0]) if k is None else OTHER_GREYS[k % len(OTHER_GREYS)]
            out.append({"facecolor": fc, "edgecolor": "black", "linewidth": AXIS_PT})
        else:
            fc, hatch = FILLS[i % len(FILLS)]
            out.append({"facecolor": fc, "hatch": hatch, "edgecolor": "black", "linewidth": AXIS_PT})
    return out


def axis_labels(ax, xlabel: str | None, ylabel: str | None):
    """标目写成“量的符号或名称/单位符号”，与坐标轴平行、居中（CY/T 171 6.5）。没有单位的量（比例、个数）可不带单位。"""
    for lab in (xlabel, ylabel):
        if lab and "/" not in lab and "（" not in lab and "(" not in lab and "%" not in lab:
            warnings.warn(f"标目“{lab}”没有单位；有单位的量写成“量/单位”，如“t/s”")
    if xlabel:
        ax.set_xlabel(xlabel)
    if ylabel:
        ax.set_ylabel(ylabel)


def panel_label(ax, text: str, gap_pt: float = 2):
    """分图题“(a) 分图题”放在分图正下方，不放在分图上方当标题。
    同一张图里各分图的分图题排在同一高度：按刻度数值和（任一分图有的话）横轴标目的高度统一留位。"""
    has_xlabel = any(a.get_xlabel() for a in ax.figure.axes)
    offset = 3.5 + _TEXT_PT * 1.2 + (3 + _TEXT_PT * 1.1 if has_xlabel else 0) + gap_pt
    return ax.annotate(text, xy=(0.5, 0), xycoords="axes fraction", xytext=(0, -offset),
                       textcoords="offset points", ha="center", va="top", fontsize=_TEXT_PT)


def bar_values(ax, bars, fmt: str = "{:.1f}"):
    """柱顶数值：黑色、与刻度同字号。只在读者需要准确数值、又没有配表时用。"""
    for b in bars:
        ax.annotate(fmt.format(b.get_height()), (b.get_x() + b.get_width() / 2, b.get_height()),
                    xytext=(0, 2), textcoords="offset points", ha="center", va="bottom",
                    fontsize=_TEXT_PT, color="black")


# ---------- 框图、流程图 ----------

def diagram(width_cm: float, height_cm: float):
    """框图画布：坐标单位是 cm，原点在左下角，不画坐标轴。"""
    fig = plt.figure(figsize=(width_cm * CM, height_cm * CM), layout="none")
    ax = fig.add_axes((0, 0, 1, 1))
    ax.set_xlim(0, width_cm)
    ax.set_ylim(0, height_cm)
    ax.set_aspect("equal")
    ax.axis("off")
    return fig, ax


class _Node:
    def __init__(self, x, y, w, h, shape):
        self.x, self.y, self.w, self.h, self.shape = x, y, w, h, shape

    def port(self, tx, ty):
        """朝 (tx, ty) 方向的边框连接点（取上下左右四个中点之一）。"""
        dx, dy = tx - self.x, ty - self.y
        if abs(dx) * self.h >= abs(dy) * self.w:
            return (self.x + (self.w / 2 if dx > 0 else -self.w / 2), self.y)
        return (self.x, self.y + (self.h / 2 if dy > 0 else -self.h / 2))


def box(ax, x: float, y: float, text: str, w: float | None = None, h: float | None = None,
        dashed: bool = False, bold: bool = False, fill: str = "white"):
    """直角矩形框：0.75 磅黑线、白底、黑字。强调用加粗边框（bold）或虚线框（dashed）；
    配色方案是 accent 或 color 时，bold 的框改用主色边框（文字仍是黑色）。
    (x, y) 是中心点，单位 cm；w、h 不给时按文字长度估算。"""
    lines = text.split("\n")
    em = _TEXT_PT / 72 * 2.54
    w = w or max(2.0, max(sum(1.0 if ord(c) > 0x2E80 else 0.55 for c in s) for s in lines) * em + 0.6)
    h = h or max(0.9, len(lines) * em * 1.35 + 0.4)
    edge = darken(accent()) if (bold and _SCHEME != "mono") else "black"
    ax.add_patch(Rectangle((x - w / 2, y - h / 2), w, h, facecolor=fill, edgecolor=edge,
                           linewidth=AXIS_PT * (2 if bold else 1), linestyle="--" if dashed else "-",
                           joinstyle="miter"))
    ax.text(x, y, text, ha="center", va="center", fontsize=_TEXT_PT, linespacing=1.3)
    return _Node(x, y, w, h, "box")


def decision(ax, x: float, y: float, text: str, w: float = 3.0, h: float = 1.6):
    """判断框（菱形）。"""
    ax.add_patch(Polygon([(x, y + h / 2), (x + w / 2, y), (x, y - h / 2), (x - w / 2, y)], closed=True,
                         facecolor="white", edgecolor="black", linewidth=AXIS_PT, joinstyle="miter"))
    ax.text(x, y, text, ha="center", va="center", fontsize=_TEXT_PT)
    return _Node(x, y, w, h, "diamond")


def arrow(ax, a, b, text: str | None = None, dashed: bool = False):
    """从 a 指向 b 的黑色直线箭头（实心箭头）。a、b 是 box/decision 返回的节点或 (x, y)。"""
    p = a.port(*(b.x, b.y) if isinstance(b, _Node) else b) if isinstance(a, _Node) else a
    q = b.port(*(a.x, a.y) if isinstance(a, _Node) else a) if isinstance(b, _Node) else b
    ax.add_patch(FancyArrowPatch(p, q, arrowstyle="-|>", mutation_scale=_TEXT_PT * 0.9, color="black",
                                 linewidth=AXIS_PT, linestyle="--" if dashed else "-", shrinkA=0, shrinkB=0))
    if text:
        mx, my = (p[0] + q[0]) / 2, (p[1] + q[1]) / 2
        if abs(q[0] - p[0]) >= abs(q[1] - p[1]):       # 横向箭头：字在线的上方
            ax.text(mx, my + 0.12, text, ha="center", va="bottom", fontsize=_TEXT_PT)
        else:                                          # 纵向箭头：字在线的右侧
            ax.text(mx + 0.18, my, text, ha="left", va="center", fontsize=_TEXT_PT)


def save(fig, path: str, dpi: int = 600):
    """导出 PNG（默认 600 dpi）。插入 Word 时宽度与作图宽度一致，图中字号才和设定一致。"""
    fig.savefig(path, dpi=dpi)
    plt.close(fig)
    return path
