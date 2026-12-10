# 261209 AMD#1. Run after short_cycle(5000). Requires matplotlib.
import csv
from pathlib import Path

import matplotlib.pyplot as plt
from matplotlib import font_manager

root = Path(__file__).resolve().parent
for font in ("Microsoft YaHei", "Noto Sans CJK SC", "SimHei"):
    if any(f.name == font for f in font_manager.fontManager.ttflist):
        plt.rcParams["font.family"] = font
        break
plt.rcParams["axes.unicode_minus"] = False

with (root / "short_cycle_boundary.csv").open(encoding="utf-8-sig") as f:
    rows = list(csv.DictReader(f))
names = ["原价", "售价 179g", "种价 76g", "种价 72g"]
codes = ["cauliflower", "cauliflower_sale", "cauliflower_seed", "cauliflower_seed72"]
fig, ax = plt.subplots(figsize=(9, 3.9), dpi=160)
for y, (name, code) in enumerate(zip(names, codes)):
    row = next(r for r in rows if r["strategy"] == code and r["cauliflower_tiles"] == "2")
    lo, x, hi = [100 * float(row[k]) for k in ("wilson_low", "share", "wilson_high")]
    color = "#117568" if lo > 95 else "#53687b"
    ax.plot([lo, hi], [y, y], color=color, lw=3, solid_capstyle="round")
    ax.scatter(x, y, s=55, color=color, zorder=3)
    ax.text(hi + .045, y, f"{x:.2f}%", va="center", fontsize=10)
ax.axvline(95, ls="--", lw=1.4, color="#a56f36")
ax.set(yticks=range(4), yticklabels=names, ylim=(3.6, -.65), xlim=(94.2, 96.15),
       xlabel="最终背包购买日与全土豆路线相差至多 1 天的模拟比例（%）")
ax.set_title("14 格中换种 2 格花椰菜，哪种调价能守住 95% 门槛？", loc="left", weight="bold", pad=14)
ax.grid(axis="x", alpha=.14)
for spine in ax.spines.values():
    spine.set_visible(False)
fig.text(.13, .025, "日均 15 条鱼  ·  各方案 50,000 对模拟  ·  横线为 95% Wilson 区间", fontsize=9, color="#53687b")
fig.tight_layout(rect=(0, .08, 1, 1))
fig.savefig(root / "短周期优势检验.png", bbox_inches="tight")
