"""Example: "search space / path selection" tree figure on the template body slide.

Usage: python3 build_example.py <template.pptx> <out.pptx>
"""
import sys
from pptx.enum.text import PP_ALIGN
from pptx.enum.text import MSO_ANCHOR
from figlib import Fig, open_body_slide, BLACK, DARK, GRAY, RED, GREENL, YELLOW, SALMON

template, out = sys.argv[1], sys.argv[2]
prs = open_body_slide(template, keep=2)
F = Fig(prs.slides[0], ox=0.9, oy=1.3, fs=7)

# ---- geometry (layout inches) ----
PR, G = 0.168, 0.05                      # row pitch, gap between decision groups
XD, XO, XR = 0.62, 1.72, 0.08            # x of decision nodes, option nodes, root node
Y0 = 0.36
DIMS = [("流量拦截", ["页面静态化＋CDN", "网关/接口限流", "验证码＋限购"]),
        ("下单链路", ["MQ异步下单（排队中）", "同步下单"]),
        ("库存扣减", ["Redis预扣＋异步落库", "分段库存", "数据库直接扣减"]),
        ("参与方式", ["预约＋抽签资格", "先到先得"]),
        ("稳定性兜底", ["熔断降级", "库存回补＋对账"])]
yb = [Y0]
for n in [len(o) for _, o in DIMS]:
    yb.append(yb[-1] + n * PR + G)


def opt(b, i):
    return (XO, yb[b] + PR * i)


ROWS = [opt(b, i)[1] for b in range(len(DIMS)) for i in range(len(DIMS[b][1]))]


def yrow(r):
    """y of a fractional option row"""
    i = min(int(r), len(ROWS) - 2)
    return ROWS[i] + (r - i) * (ROWS[i + 1] - ROWS[i])


root = (XR, (yb[0] + yb[-1] - G - PR) / 2)
YLAST = yb[-1] - G - PR

A_SRC = [opt(0, 0), opt(0, 1), opt(0, 2), opt(1, 0), opt(2, 0)]   # correct points (green)
BAD = {opt(1, 1), opt(2, 2), opt(3, 1)}                           # intent-deviation points (red)
COLS = {}
for p in A_SRC:
    COLS[p] = GREENL
for p in BAD:
    COLS[p] = RED

# free channel just past the widest option pill: curves go straight to it, then bend in the gap between boxes
CH = XO + max(F.est(t) + 0.16 for _, o in DIMS for t in o) + 0.05
XL = CH + 0.95
A, B, C, D, E = [(XL, yrow(r)) for r in (0.5, 2.65, 4.8, 6.95, 9.1)]

# which option feeds which solution (keep the row order monotone A<B<C<D<E to avoid crossings)
SOL_PTS = {
    A: [opt(0, 0), opt(0, 1), opt(0, 2), opt(1, 0), opt(2, 0)],
    B: [opt(1, 1), opt(2, 0), opt(2, 1), opt(2, 2), opt(3, 0)],
    C: [opt(2, 2), opt(3, 0), opt(3, 1), opt(4, 0)],
    D: [opt(2, 2), opt(3, 0), opt(3, 1), opt(4, 1)],
    E: [opt(3, 0), opt(3, 1), opt(4, 0), opt(4, 1)],
}
LINKS = {}
for n, pts in SOL_PTS.items():
    for p in pts:
        LINKS.setdefault(p, []).append(n)

# ---- draw ----
RR = 0.16
WD = [F.PILL(XD, yb[b], DIMS[b][0], bold=True) for b in range(len(DIMS))]
for b in range(len(DIMS)):
    F.CURVE((XR + RR, root[1]), (XD, yb[b]), BLACK, 1)
    for i in range(len(DIMS[b][1])):
        F.CURVE((XD + WD[b], yb[b]), opt(b, i), BLACK, 1)
for b in range(len(DIMS)):
    for i, t in enumerate(DIMS[b][1]):
        p = opt(b, i)
        w = F.PILL(XO, p[1], t, COLS.get(p, DARK), COLS.get(p, BLACK), 1.4 if p in BAD else (1 if p in COLS else 0.9))
        for tgt in LINKS.get(p, []):
            F.CURVE((XO + w, p[1]), (tgt[0] - 0.06, tgt[1]), COLS.get(p, BLACK), 1.3, xch=CH)

o = F.O(root, RR, YELLOW)
tf = o.text_frame
tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
r = tf.paragraphs[0].add_run()
r.text = "需求"
F.style(r, 7, True, BLACK)
tf.paragraphs[0].alignment = PP_ALIGN.CENTER

# captions, each centred on its own region
LX, R1, D1 = XR - 1.45, XD - 0.25, XR - RR - 0.04
F.CAP(LX, D1, root[1] - 0.11, "需求描述")
F.CAP(LX, D1, root[1] + 0.13, "开发一个秒杀功能", bold=False, color=GRAY)
F.CAP(LX, R1, 0.175, "模糊需求")
F.CAP(XD - 0.25, CH - 0.04, 0.175, "多维度的技术决策")
F.CAP(CH + 0.04, XL + 1.84, 0.175, "解空间发散")

# solutions A-E top to bottom, then a "..." box on the last row (no blank strip at the bottom)
F.SOL(A, "方案A：高并发安全方案", GREENL)
F.SOL(B, "方案B：简单直扣方案（返工）", RED)
F.SOL(C, "方案C：混合方案（返工）", RED, dash=True, r=0.05)
F.SOL(D, "方案D：简化方案（返工）", RED, dash=True, r=0.05)
F.SOL(E, "方案E：保守方案（返工）", RED, dash=True, r=0.05)
F.card((XL + 0.1, yrow(10.9) - 0.115), (XL + 1.76, yrow(10.9) + 0.115), "......", GRAY, dash=True)
for n, c in ((B, 1.2), (C, 0.9), (D, 0.9), (E, 0.9)):   # crosses = rework
    x, y = n
    for dx, dy in ((-0.035, -0.035), (0.035, -0.035)):
        F.L((x + dx, y + dy), (x - dx, y - dy), BLACK, c)
x, y = A                                                    # tick = correct
F.L((x - 0.04, y), (x - 0.01, y + 0.03), BLACK, 1.2)
F.L((x - 0.01, y + 0.03), (x + 0.045, y - 0.035), BLACK, 1.2)

# dashed stage boxes hug their content (no blank area inside)
BOXB = max(YLAST + 0.1, yrow(10.9) + 0.2)
F.BOX(XD - 0.25, 0.0, CH - 0.04, BOXB)
F.BOX(CH + 0.04, 0.0, XL + 1.84, BOXB)

# legend
yl = BOXB + 0.14
F.O((XD + 0.02, yl), 0.045, SALMON, RED, 1.4)
F.TB(XD + 0.11, yl, 0.8, [("意图偏差发生点", F.fs, False, DARK)])
x1 = XD + 0.95
F.CURVE((x1, yl), (x1 + 0.24, yl), GREENL, 1.6)
F.TB(x1 + 0.3, yl, 0.6, [("正确路径", F.fs, False, DARK)])
x1 = XD + 1.85
F.CURVE((x1, yl), (x1 + 0.24, yl), RED, 1.6)
F.TB(x1 + 0.3, yl, 0.6, [("返工路径", F.fs, False, DARK)])

# timeline
yt = yl + 0.2
F.L((XR - 1.0, yt), (XL + 1.84, yt), BLACK, 1)
F.L((XL + 1.84, yt), (XL + 1.74, yt - 0.045), BLACK, 1)
F.L((XL + 1.84, yt), (XL + 1.74, yt + 0.045), BLACK, 1)
F.CAP(XR - 1.0, XL + 1.84, yt + 0.14, "发现越晚，返工代价越大", color=BLACK)

F.group_fit(13.55, 6.29, fs_out=5, fs_big=7)
prs.save(out)
print("saved", out)
