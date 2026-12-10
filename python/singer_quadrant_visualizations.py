"""
====================================================================================================
Singer Four-Quadrant Visualizations (singer_quadrant_visualizations.py)
====================================================================================================
Generates two complementary 4-quadrant visualizations from the 816 individual singers in
advanced_song_analytics.xlsx ('歌手分群與KNN' tab):

1. Method 1 (singer_quadrant_pca.png):
   PCA 2D Projection of the 9D Standardized Feature Space (85.49% variance explained):
   - X-axis: PC1 (Overall Score Power & Quality Level, 64.57% var)
   - Y-axis: PC2 (Vocal Strength & 5D Consistency Balance, 20.91% var)
   - Colored by the 4 K-Means archetypes with centroids & representative artists annotated.

2. Method 2 (singer_quadrant_quality_impact.png):
   Quality vs. Cumulative Impact 4-Quadrant Map:
   - X-axis: Weighted Mean Score (mu_singer)
   - Y-axis: Cumulative Relative Score (total_relative_score, log10 scale for readability)
   - Crosshairs at population medians (mu = 78.95, total_relative_score = 7.86).

3. Also exports singer_quadrant_positions.xlsx with every singer's exact coordinates and
   quadrant assignments under both methods.
"""

import matplotlib.pyplot as plt
import matplotlib.ticker as ticker
import numpy as np
import pandas as pd
from sklearn.decomposition import PCA
from sklearn.preprocessing import StandardScaler

# Configure Chinese font support on Windows
plt.rcParams["font.sans-serif"] = ["Microsoft JhengHei", "SimHei", "Arial Unicode MS", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False


ARCHETYPE_COLORS = {
    "Balanced Core Legends (全方位殿堂級)": "#D62728",
    "Melodic/Vocal Virtuosos (旋律/美聲實力派)": "#1F77B4",
    "Lyrical/Nostalgia Specialists (敘事/情感氛圍派)": "#2CA02C",
    "Emerging / High-Variance Hitmakers (新興/潛力爆發型)": "#FF7F0E",
}

HIGHLIGHT_ARTISTS = [
    "周華健", "周杰倫", "Taylor Swift", "五月天", "鄧紫棋",
    "郭靜", "YOASOBI", "Ariana Grande", "Ed Sheeran",
    "Bruno Mars", "GIMS", "Drake"
]


def assign_quadrant(x, y, x_cut, y_cut):
    if x >= x_cut and y >= y_cut:
        return "Q1 (右上)"
    elif x < x_cut and y >= y_cut:
        return "Q2 (左上)"
    elif x < x_cut and y < y_cut:
        return "Q3 (左下)"
    else:
        return "Q4 (右下)"


def plot_pca_quadrant(df, var_ratio, out_png="singer_quadrant_pca.png"):
    fig, ax = plt.subplots(figsize=(13, 8.5), dpi=300)
    ax.set_facecolor("#FAFAFA")
    ax.grid(True, linestyle=":", alpha=0.5, color="#CCCCCC")

    # Scatter by archetype
    for arch, color in ARCHETYPE_COLORS.items():
        sub = df[df["archetype"] == arch]
        sizes = np.clip(sub["unique_songs"] * 4.5 + 18, 18, 280)
        ax.scatter(
            sub["PC1_Power"], sub["PC2_Balance"],
            s=sizes, c=color, alpha=0.55, edgecolors="white", linewidth=0.5,
            label=f"{arch} (n={len(sub)})", zorder=3
        )
        # Plot centroid
        cx, cy = sub["PC1_Power"].mean(), sub["PC2_Balance"].mean()
        ax.scatter(cx, cy, s=260, c=color, marker="*", edgecolors="black", linewidth=1.1, zorder=5)

    # Quadrant crosshairs at (0, 0)
    ax.axvline(0.0, color="#333333", linestyle="--", linewidth=1.2, alpha=0.8, zorder=2)
    ax.axhline(0.0, color="#333333", linestyle="--", linewidth=1.2, alpha=0.8, zorder=2)

    # Annotate representative stars
    star_df = df[df["singer"].isin(HIGHLIGHT_ARTISTS)]
    offsets = {
        "周華健": (-48, -6), "周杰倫": (8, -6), "Taylor Swift": (6, 6),
        "五月天": (6, -8), "鄧紫棋": (8, 4), "郭靜": (-36, -12),
        "YOASOBI": (6, -12), "Ariana Grande": (-78, 6), "Ed Sheeran": (8, 8),
        "Bruno Mars": (-70, 6), "GIMS": (6, 6), "Drake": (-45, -10)
    }
    for _, r in star_df.iterrows():
        dx, dy = offsets.get(r["singer"], (5, 5))
        ax.annotate(
            r["singer"], (r["PC1_Power"], r["PC2_Balance"]),
            xytext=(dx, dy), textcoords="offset points",
            fontsize=8.5, fontweight="bold", color="#111111",
            bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="#BBBBBB", alpha=0.85),
            zorder=6
        )

    # Quadrant corner labels
    xlim, ylim = ax.get_xlim(), ax.get_ylim()
    ax.set_ylim(ylim[0], ylim[1] + 0.8)
    xlim, ylim = ax.get_xlim(), ax.get_ylim()
    ax.text(xlim[1] * 0.96, ylim[1] * 0.95, "第一象限：高實力 × 高均衡\n(全方位殿堂級王者)", ha="right", va="top", fontsize=9.5, fontweight="bold", color="#991B1B", bbox=dict(boxstyle="round,pad=0.35", fc="#FEE2E2", ec="#FCA5A5", alpha=0.85))
    ax.text(xlim[0] * 0.96, ylim[1] * 0.93, "第二象限：中實力 × 高均衡\n(穩健質感 / 敘事派)", ha="left", va="top", fontsize=9.5, fontweight="bold", color="#166534", bbox=dict(boxstyle="round,pad=0.35", fc="#DCFCE7", ec="#86EFAC", alpha=0.85))
    ax.text(xlim[0] * 0.96, ylim[0] * 0.93, "第三象限：潛力起步區\n(新興觀察群體)", ha="left", va="bottom", fontsize=9.5, fontweight="bold", color="#9A3412", bbox=dict(boxstyle="round,pad=0.35", fc="#FFEDD5", ec="#FDBA74", alpha=0.85))
    ax.text(xlim[1] * 0.96, ylim[0] * 0.93, "第四象限：中高實力 × 旋律偏科\n(旋律/氛圍取勝型)", ha="right", va="bottom", fontsize=9.5, fontweight="bold", color="#1E40AF", bbox=dict(boxstyle="round,pad=0.35", fc="#DBEAFE", ec="#93C5FD", alpha=0.85))

    ax.set_xlabel(f"PC1：綜合評分強度軸 (解釋變異 {var_ratio[0]*100:.2f}%，向右分數越高)", fontsize=11, fontweight="bold")
    ax.set_ylabel(f"PC2：唱功與五維均衡軸 (解釋變異 {var_ratio[1]*100:.2f}%，向上越均衡)", fontsize=11, fontweight="bold")
    ax.set_title(
        f"方法一：歌手 9D 特徵空間 PCA 四象限分佈圖 (共 {len(df)} 位歌手，雙主軸累積解釋力 {(var_ratio[0]+var_ratio[1])*100:.2f}%)",
        fontsize=13.5, fontweight="bold", pad=14
    )
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, -0.17), ncol=2, frameon=True, fontsize=9)
    plt.tight_layout()
    plt.savefig(out_png, dpi=300, bbox_inches="tight")
    plt.close(fig)
    print(f"[OK] Saved {out_png}")


def plot_quality_impact_quadrant(df, x_cut, y_cut, out_png="singer_quadrant_quality_impact.png"):
    fig, ax = plt.subplots(figsize=(13, 8.5), dpi=300)
    ax.set_facecolor("#FAFAFA")
    ax.grid(True, linestyle=":", alpha=0.5, color="#CCCCCC")

    # Scatter by archetype on (mu_singer, total_relative_score) with log Y-axis
    for arch, color in ARCHETYPE_COLORS.items():
        sub = df[df["archetype"] == arch]
        sizes = np.clip(sub["unique_songs"] * 4.5 + 18, 18, 280)
        ax.scatter(
            sub["mu_singer"], sub["total_relative_score"],
            s=sizes, c=color, alpha=0.58, edgecolors="white", linewidth=0.5,
            label=f"{arch} (n={len(sub)})", zorder=3
        )

    ax.set_yscale("log")
    ax.yaxis.set_major_formatter(ticker.FuncFormatter(lambda y, _: f"{y:g}"))
    ax.set_yticks([1, 5, 10, 20, 50, 100, 300, 1000, 3000, 5000])

    # Crosshairs at medians
    ax.axvline(x_cut, color="#333333", linestyle="--", linewidth=1.3, alpha=0.85, zorder=2)
    ax.axhline(y_cut, color="#333333", linestyle="--", linewidth=1.3, alpha=0.85, zorder=2)

    # Annotate representative stars
    star_df = df[df["singer"].isin(HIGHLIGHT_ARTISTS)]
    offsets = {
        "周華健": (-82, -4), "周杰倫": (-75, -10), "Taylor Swift": (8, -4),
        "五月天": (8, -6), "鄧紫棋": (8, 4), "郭靜": (-68, -6),
        "YOASOBI": (-78, 6), "Ariana Grande": (-98, 4), "Ed Sheeran": (8, -10),
        "Bruno Mars": (8, -8), "GIMS": (8, -4), "Drake": (-55, -10)
    }
    for _, r in star_df.iterrows():
        dx, dy = offsets.get(r["singer"], (5, 5))
        ax.annotate(
            f"{r['singer']} ({r['total_relative_score']:.0f})",
            (r["mu_singer"], r["total_relative_score"]),
            xytext=(dx, dy), textcoords="offset points",
            fontsize=8.2, fontweight="bold", color="#111111",
            bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="#BBBBBB", alpha=0.88),
            zorder=6
        )

    # Quadrant corner labels
    ax.set_ylim(0.15, 16000)
    xlim = ax.get_xlim()
    ax.text(xlim[1] - 0.3, 12500, f"第一象限：質量雙高・殿堂級王者\n(μ >= {x_cut:.2f}, Rel >= {y_cut:.2f})", ha="right", va="top", fontsize=9.5, fontweight="bold", color="#991B1B", bbox=dict(boxstyle="round,pad=0.35", fc="#FEE2E2", ec="#FCA5A5", alpha=0.88))
    ax.text(xlim[0] + 0.3, 12500, f"第二象限：高產長青・穩定刷榜派\n(μ < {x_cut:.2f}, Rel >= {y_cut:.2f})", ha="left", va="top", fontsize=9.5, fontweight="bold", color="#166534", bbox=dict(boxstyle="round,pad=0.35", fc="#DCFCE7", ec="#86EFAC", alpha=0.88))
    ax.text(xlim[0] + 0.3, 0.20, f"第三象限：短期過客・早期試水溫\n(μ < {x_cut:.2f}, Rel < {y_cut:.2f})", ha="left", va="bottom", fontsize=9.5, fontweight="bold", color="#9A3412", bbox=dict(boxstyle="round,pad=0.35", fc="#FFEDD5", ec="#FDBA74", alpha=0.88))
    ax.text(xlim[1] - 0.3, 0.20, f"第四象限：高潛力黑馬・精品小眾\n(μ >= {x_cut:.2f}, Rel < {y_cut:.2f})", ha="right", va="bottom", fontsize=9.5, fontweight="bold", color="#1E40AF", bbox=dict(boxstyle="round,pad=0.35", fc="#DBEAFE", ec="#93C5FD", alpha=0.88))

    ax.set_xlabel(f"歌手加權平均分數 μ_singer (虛線為全體中位數 {x_cut:.2f} 分)", fontsize=11, fontweight="bold")
    ax.set_ylabel(f"歷史累計積分 Total Relative Score [對數尺度] (虛線為中位數 {y_cut:.2f} 分)", fontsize=11, fontweight="bold")
    ax.set_title(
        f"方法二：歌手「單曲品質 × 累計影響力」四象限分佈圖 (共 {len(df)} 位歌手，點大小=不重複歌曲數)",
        fontsize=13.5, fontweight="bold", pad=14
    )
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, -0.17), ncol=2, frameon=True, fontsize=9)
    plt.tight_layout()
    plt.savefig(out_png, dpi=300, bbox_inches="tight")
    plt.close(fig)
    print(f"[OK] Saved {out_png}")


def main():
    df = pd.read_excel("advanced_song_analytics.xlsx", sheet_name="歌手分群與KNN")
    feat_cols = [
        "x_bar_singer", "x_bar_lyrics", "x_bar_melody", "x_bar_memory", "x_bar_feeling",
        "peak_score", "floor_score", "mu_singer", "ci_singer"
    ]
    X = StandardScaler().fit_transform(df[feat_cols].values)
    pca = PCA(n_components=2)
    coords = pca.fit_transform(X)

    # Orient PC1 so positive = higher overall score; PC2 so positive = stronger vocals & higher CI
    pc1 = -coords[:, 0] if pca.components_[0][feat_cols.index("mu_singer")] < 0 else coords[:, 0]
    pc2 = -coords[:, 1] if pca.components_[1][feat_cols.index("x_bar_singer")] < 0 else coords[:, 1]

    df["PC1_Power"] = np.round(pc1, 4)
    df["PC2_Balance"] = np.round(pc2, 4)
    df["pca_quadrant"] = [assign_quadrant(x, y, 0.0, 0.0) for x, y in zip(df["PC1_Power"], df["PC2_Balance"])]

    x_cut = float(df["mu_singer"].median())
    y_cut = float(df["total_relative_score"].median())
    df["quality_impact_quadrant"] = [
        assign_quadrant(x, y, x_cut, y_cut) for x, y in zip(df["mu_singer"], df["total_relative_score"])
    ]

    plot_pca_quadrant(df, pca.explained_variance_ratio_, out_png="singer_quadrant_pca.png")
    plot_quality_impact_quadrant(df, x_cut, y_cut, out_png="singer_quadrant_quality_impact.png")

    out_cols = [
        "singer", "unique_songs", "total_appearances", "mu_singer", "ci_singer",
        "total_relative_score", "archetype", "PC1_Power", "PC2_Balance",
        "pca_quadrant", "quality_impact_quadrant"
    ]
    df[out_cols].to_excel("singer_quadrant_positions.xlsx", index=False, sheet_name="歌手四象限座標")
    print("[OK] Saved singer_quadrant_positions.xlsx")


if __name__ == "__main__":
    main()
