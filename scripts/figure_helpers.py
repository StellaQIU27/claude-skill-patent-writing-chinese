"""
figure_helpers.py
Reusable matplotlib primitives for black-and-white patent block diagrams.

Conventions used in Chinese patent figures:
- Solid rectangles    -> processing modules / functional blocks
- Parallelograms      -> data items / inputs / outputs
- Diamonds            -> decision points
- Dashed rectangles   -> module group containers (sub-systems / pipelines)
- All shapes: white fill, black border, no color
- All arrows: orthogonal (horizontal + vertical), never diagonal
- Arrow heads only at the FINAL destination of a path

Each shape function returns a "box dict" with edge coordinates so that
arrows can be snapped precisely:
    box = rect(ax, cx=5, cy=3, w=2, h=1, text='处理模块')
    # box['L'], box['R'], box['T'], box['B'], box['cx'], box['cy']
    arrow_to(ax, box['R'], box['cy'], next_box['L'], next_box['cy'])

Usage:
    import matplotlib.pyplot as plt
    from figure_helpers import (
        rect, para, diamond, dashed_rect,
        vline, hline, arrow_to, connect_h, connect_v,
    )

    fig, ax = plt.subplots(figsize=(13, 9))
    ax.set_xlim(0, 13)
    ax.set_ylim(0, 9)
    ax.axis('off')

    # outer group container
    dashed_rect(ax, 0.3, 0.3, 12.4, 8.4, '我的模块', fontsize=14)

    # boxes
    a = rect(ax, 3, 7, 3, 0.6, '输入预处理', fontsize=14, bold=True)
    b = para(ax, 3, 5, 3, 0.55, '中间数据', fontsize=14)
    c = rect(ax, 3, 3, 3, 0.6, '输出模块', fontsize=14)

    # connections
    connect_v(ax, a, b)
    connect_v(ax, b, c)

    plt.savefig('figure1.png', dpi=250, bbox_inches='tight', facecolor='white')
"""

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Polygon

# Configure for Chinese fonts (try several common Chinese fonts)
plt.rcParams['font.sans-serif'] = [
    'Songti SC', 'STSong', 'SimSun',
    'Arial Unicode MS', 'PingFang SC',
]
plt.rcParams['axes.unicode_minus'] = False


# ==================================================================
# Box edge dictionary
# ==================================================================
def make_box(cx, cy, w, h):
    """Return a dict of box edge coordinates so arrows can snap to edges."""
    return {
        'cx': cx, 'cy': cy, 'w': w, 'h': h,
        'L': cx - w / 2, 'R': cx + w / 2,
        'T': cy + h / 2, 'B': cy - h / 2,
    }


# ==================================================================
# Shape primitives
# ==================================================================
def rect(ax, cx, cy, w, h, text,
         fontsize=14, bold=False, lw=1.5, scale=1.0):
    """Solid rectangle (processing module).

    cx, cy: center coordinates
    w, h:   nominal width and height
    text:   label (use \\n for multi-line)
    scale:  multiply width by this factor (e.g. 2/3 to shrink). Returned
            bounding box also reflects the scaled width so arrow connections
            stay aligned.
    """
    w_eff = w * scale
    r = FancyBboxPatch(
        (cx - w_eff / 2, cy - h / 2), w_eff, h,
        boxstyle="square,pad=0",
        facecolor='white', edgecolor='black', linewidth=lw,
    )
    ax.add_patch(r)
    weight = 'bold' if bold else 'normal'
    ax.text(cx, cy, text, ha='center', va='center',
            fontsize=fontsize, fontweight=weight, multialignment='center')
    return make_box(cx, cy, w_eff, h)


def para(ax, cx, cy, w, h, text,
         fontsize=14, skew=0.15, scale=1.0):
    """Parallelogram (data item).

    skew:  horizontal shear (top edge shifted right by skew*w_eff). 0.15 is
           the conventional patent style.
    scale: same as rect().
    """
    w_eff = w * scale
    dx = w_eff * skew
    verts = [
        (cx - w_eff / 2 + dx, cy + h / 2),
        (cx + w_eff / 2 + dx, cy + h / 2),
        (cx + w_eff / 2 - dx, cy - h / 2),
        (cx - w_eff / 2 - dx, cy - h / 2),
    ]
    poly = Polygon(verts, closed=True,
                   facecolor='white', edgecolor='black', linewidth=1.5)
    ax.add_patch(poly)
    ax.text(cx, cy, text, ha='center', va='center',
            fontsize=fontsize, multialignment='center')
    # Caller arrow connections use the bounding box edges; the actual
    # parallelogram extends slightly outside the bbox at the top-right and
    # bottom-left corners due to the skew. Account for this when placing
    # parallelograms near a dashed group border.
    return make_box(cx, cy, w_eff, h)


def diamond(ax, cx, cy, w, h, text, fontsize=14):
    """Diamond shape (decision point)."""
    verts = [
        (cx, cy + h / 2),
        (cx + w / 2, cy),
        (cx, cy - h / 2),
        (cx - w / 2, cy),
    ]
    poly = Polygon(verts, closed=True,
                   facecolor='white', edgecolor='black', linewidth=1.5)
    ax.add_patch(poly)
    ax.text(cx, cy, text, ha='center', va='center',
            fontsize=fontsize, multialignment='center')
    return make_box(cx, cy, w, h)


def dashed_rect(ax, x, y, w, h, label='',
                fontsize=14, label_pos='top'):
    """Dashed rectangle (module group container).

    x, y: bottom-left corner (NOT center, unlike rect/para/diamond)
    label: optional title text placed at the top inside the dashed border
    label_pos: 'top' or 'bottom'
    """
    r = FancyBboxPatch(
        (x, y), w, h, boxstyle="square,pad=0",
        facecolor='none', edgecolor='black',
        linewidth=1.5, linestyle='--',
    )
    ax.add_patch(r)
    if label:
        if label_pos == 'top':
            ax.text(x + w / 2, y + h - 0.18, label,
                    ha='center', va='top',
                    fontsize=fontsize, fontweight='bold')
        else:
            ax.text(x + w / 2, y + 0.08, label,
                    ha='center', va='bottom',
                    fontsize=fontsize, fontweight='bold')


# ==================================================================
# Path primitives.
#
# Convention: use plain `vline`/`hline` for path segments and put an arrow
# head only at the FINAL destination using `arrow_to` (or `connect_h`/
# `connect_v`). Never put an arrow head in the middle of a multi-segment
# path - this is a common bug that produces visually broken flowcharts.
# ==================================================================

def line(ax, x1, y1, x2, y2, lw=1.2, ls='-'):
    """Plain line segment, no arrow head."""
    ax.plot([x1, x2], [y1, y2], color='black', lw=lw, linestyle=ls)


def vline(ax, x, y1, y2, lw=1.2, ls='-'):
    """Plain vertical line segment, no arrow head."""
    ax.plot([x, x], [y1, y2], color='black', lw=lw, linestyle=ls)


def hline(ax, x1, x2, y, lw=1.2, ls='-'):
    """Plain horizontal line segment, no arrow head."""
    ax.plot([x1, x2], [y, y], color='black', lw=lw, linestyle=ls)


def arrow_to(ax, x1, y1, x2, y2, lw=1.2, ls='-'):
    """Single line with an arrow head at (x2, y2). Endpoint should be a
    box edge coordinate (e.g. dst_box['L'], dst_box['T'])."""
    ax.annotate(
        '', xy=(x2, y2), xytext=(x1, y1),
        arrowprops=dict(arrowstyle='->', color='black', lw=lw,
                        mutation_scale=15, linestyle=ls),
    )


def arr_HV(ax, x1, y1, x2, y2, lw=1.2, ls='-'):
    """L-shape: horizontal first then vertical, arrow head at (x2, y2).
    Useful when src and dst have different y values and you want to enter
    the destination from above/below."""
    ax.plot([x1, x2], [y1, y1], color='black', lw=lw, linestyle=ls)
    ax.annotate(
        '', xy=(x2, y2), xytext=(x2, y1),
        arrowprops=dict(arrowstyle='->', color='black', lw=lw,
                        mutation_scale=15, linestyle=ls),
    )


def arr_VH(ax, x1, y1, x2, y2, lw=1.2, ls='-'):
    """L-shape: vertical first then horizontal, arrow head at (x2, y2).
    Useful when src and dst have different x values and you want to enter
    the destination from the left/right."""
    ax.plot([x1, x1], [y1, y2], color='black', lw=lw, linestyle=ls)
    ax.annotate(
        '', xy=(x2, y2), xytext=(x1, y2),
        arrowprops=dict(arrowstyle='->', color='black', lw=lw,
                        mutation_scale=15, linestyle=ls),
    )


# ==================================================================
# Box-to-box connection helpers.
#
# These take two box dicts (returned by rect/para/diamond) and connect
# them edge-to-edge with a clean orthogonal arrow.
# ==================================================================

def connect_v(ax, src, dst, lw=1.2, ls='-'):
    """Vertical arrow from src bottom edge to dst top edge.
    Assumes src is positioned above dst with the same x."""
    arrow_to(ax, src['cx'], src['B'], dst['cx'], dst['T'], lw=lw, ls=ls)


def connect_h(ax, src, dst, lw=1.2, ls='-'):
    """Horizontal arrow from src right edge to dst left edge.
    Assumes src is to the left of dst with the same y."""
    arrow_to(ax, src['R'], src['cy'], dst['L'], dst['cy'], lw=lw, ls=ls)


# ==================================================================
# Common patterns
# ==================================================================
def fork(ax, src_box, dst_boxes, junction_y=None):
    """Fan-out: a single source box splits to multiple destination boxes
    arranged horizontally below it. Uses plain lines for the trunk and
    horizontal split, then a single arrow per destination."""
    if junction_y is None:
        # halfway between source bottom and the highest destination top
        max_top = max(d['T'] for d in dst_boxes)
        junction_y = (src_box['B'] + max_top) / 2
    # vertical stub from source down to junction
    vline(ax, src_box['cx'], src_box['B'], junction_y)
    # horizontal connector spanning all destination centers
    xs = [d['cx'] for d in dst_boxes]
    hline(ax, min(xs), max(xs), junction_y)
    # one arrow per destination
    for d in dst_boxes:
        arrow_to(ax, d['cx'], junction_y, d['cx'], d['T'])


def merge(ax, src_boxes, dst_box, junction_y=None):
    """Fan-in: multiple source boxes converge into a single destination box
    below them. Uses plain lines for each source's vertical stub and the
    horizontal collector, then a single arrow into the destination."""
    if junction_y is None:
        min_bottom = min(s['B'] for s in src_boxes)
        junction_y = (min_bottom + dst_box['T']) / 2
    # plain vertical stubs from each source down to the junction
    for s in src_boxes:
        vline(ax, s['cx'], s['B'], junction_y)
    # horizontal collector
    xs = [s['cx'] for s in src_boxes]
    hline(ax, min(xs), max(xs), junction_y)
    # single arrow from junction to destination top
    arrow_to(ax, dst_box['cx'], junction_y, dst_box['cx'], dst_box['T'])
