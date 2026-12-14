"""实验图表绘制模块（统一输出 300 DPI PNG 与矢量 SVG，确保中文正常显示且布局无重叠）。"""
from pathlib import Path
from typing import Dict, List, Mapping, Optional, Sequence
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
import networkx as nx
import numpy as np
import pandas as pd


# 横向泳道布局（保持与阶段一网络图一致，便于前后对照）
POSITIONS = {
    "A": (0, 0),
    "B": (1, 0),
    "C": (2, 1),
    "D": (2, -1),
    "E": (3, 1),
    "F": (6, 2.3),
    "G": (4, 0.7),
    "H": (5, 0.7),
    "I": (6, 0.7),
    "J": (3, -1.4),
    "K": (5, -0.8),
    "L": (5, -2),
    "M": (7, 0),
    "N": (8, 1.3),
    "O": (8, 0),
    "Q": (8, -1.3),
    "P": (9, 0.7),
    "R": (10, 0),
}


def _configure_matplotlib() -> Optional[str]:
    """配置中文字体与学术绘图风格。"""
    available = {f.name for f in font_manager.fontManager.ttflist}
    font = next(
        (
            x
            for x in [
                "Microsoft YaHei",
                "SimHei",
                "Noto Sans CJK SC",
                "WenQuanYi Zen Hei",
                "Arial Unicode MS",
                "Noto Sans CJK JP",
                "AR PL SungtiL GB",
            ]
            if x in available
        ),
        None,
    )
    if font:
        plt.rcParams["font.family"] = font
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["svg.fonttype"] = "path"
    plt.rcParams["axes.edgecolor"] = "#334155"
    plt.rcParams["axes.linewidth"] = 0.8
    return font


def _save_figure(fig: plt.Figure, outdir: Path, stem: str, dpi: int = 300) -> None:
    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    for ext in ("png", "svg"):
        fig.savefig(
            outdir / f"{stem}.{ext}",
            dpi=dpi,
            bbox_inches="tight",
            facecolor="white",
        )
    plt.close(fig)


def draw_network(graph: nx.DiGraph, outdir: Path) -> None:
    """绘制阶段一 WBS 任务依赖网络图。"""
    font = _configure_matplotlib()
    pos = (
        POSITIONS
        if set(graph) == set(POSITIONS)
        else {
            n: (i, -j)
            for i, layer in enumerate(nx.topological_generations(graph))
            for j, n in enumerate(layer)
        }
    )
    fig, ax = plt.subplots(figsize=(14.8, 6.4))
    fig.patch.set_facecolor("white")
    ax.set_facecolor("white")
    groups = [
        ("需求与设计", "ABCD", "#dbeafe"),
        ("后端开发", "EFGHI", "#d1fae5"),
        ("前端开发", "JKL", "#fef3c7"),
        ("集成与测试", "MNOP", "#ede9fe"),
        ("交付", "QR", "#fce7f3"),
    ]
    nx.draw_networkx_edges(
        graph,
        pos,
        ax=ax,
        arrows=True,
        arrowstyle="-|>",
        arrowsize=16,
        width=1.4,
        edge_color="#64748b",
        node_size=3200,
        node_shape="s",
        min_source_margin=28,
        min_target_margin=28,
    )
    for name, ids, color in groups:
        nodes = [n for n in graph if n in ids]
        if nodes:
            nx.draw_networkx_nodes(
                graph,
                pos,
                nodelist=nodes,
                node_shape="s",
                node_size=3200,
                node_color=color,
                edgecolors="#64748b",
                linewidths=0.9,
                ax=ax,
                label=name if font else ids,
            )
    for n, (x, y) in pos.items():
        s = graph.nodes[n]["name"]
        if len(s) > 4:
            s = s[:4] + "\n" + s[4:]
        ax.text(
            x,
            y,
            n + "\n" + s if font else n,
            ha="center",
            va="center",
            fontsize=11.0,
            color="#172554",
            linespacing=1.15,
        )
    ax.set_title(
        "工业数字化管理平台｜WBS 任务依赖网络"
        if font
        else "Industrial platform | WBS precedence network",
        fontsize=18,
        loc="left",
        pad=24,
        fontweight="bold",
    )
    ax.text(
        0,
        1.01,
        "A 为起点，R 为交付终点 · 箭头表示完成—开始（FS）依赖（非时间轴）"
        if font
        else "Finish-to-start dependencies; not a time axis",
        transform=ax.transAxes,
        fontsize=11.5,
        color="#475569",
    )
    ax.legend(
        loc="lower center",
        bbox_to_anchor=(0.5, -0.09),
        ncol=5,
        frameon=False,
        fontsize=11.5,
        markerscale=0.45,
    )
    if pos is POSITIONS:
        ax.set_xlim(-0.55, 10.55)
        ax.set_ylim(-2.7, 2.9)
    else:
        ax.margins(0.15)
    ax.axis("off")
    fig.tight_layout(pad=2)
    _save_figure(fig, Path(outdir), "task_network", dpi=300)


def draw_cpm_critical_path(
    graph: nx.DiGraph,
    cpm_m: Mapping[str, object],
    cpm_pert: Mapping[str, object],
    outdir: Path,
) -> None:
    """E1：绘制 CPM 关键路径网络图（主基准 m，附 PERT 期望工期对照说明）。"""
    _configure_matplotlib()
    pos = (
        POSITIONS
        if set(graph) == set(POSITIONS)
        else {
            n: (i, -j)
            for i, layer in enumerate(nx.topological_generations(graph))
            for j, n in enumerate(layer)
        }
    )

    crit_nodes = set(cpm_m["critical_tasks"])
    crit_edges = set(cpm_m["critical_edges"])
    non_crit_nodes = [n for n in graph if n not in crit_nodes]
    non_crit_edges = [e for e in graph.edges() if e not in crit_edges]

    fig, ax = plt.subplots(figsize=(15.2, 6.8))
    fig.patch.set_facecolor("white")
    ax.set_facecolor("white")

    nx.draw_networkx_edges(
        graph,
        pos,
        edgelist=non_crit_edges,
        ax=ax,
        arrows=True,
        arrowstyle="-|>",
        arrowsize=15,
        width=1.25,
        edge_color="#94a3b8",
        style="dashed",
        node_size=3450,
        node_shape="s",
        min_source_margin=29,
        min_target_margin=29,
    )
    nx.draw_networkx_edges(
        graph,
        pos,
        edgelist=list(crit_edges),
        ax=ax,
        arrows=True,
        arrowstyle="-|>",
        arrowsize=18,
        width=2.5,
        edge_color="#dc2626",
        node_size=3450,
        node_shape="s",
        min_source_margin=29,
        min_target_margin=29,
    )

    nx.draw_networkx_nodes(
        graph,
        pos,
        nodelist=non_crit_nodes,
        node_shape="s",
        node_size=3450,
        node_color="#f1f5f9",
        edgecolors="#64748b",
        linewidths=1.0,
        ax=ax,
        label="非关键任务（TF > 0）",
    )
    nx.draw_networkx_nodes(
        graph,
        pos,
        nodelist=list(crit_nodes),
        node_shape="s",
        node_size=3450,
        node_color="#fee2e2",
        edgecolors="#dc2626",
        linewidths=2.0,
        ax=ax,
        label="关键任务（m 基准 TF = 0）",
    )

    tasks_m = cpm_m["tasks"]
    for n, (x, y) in pos.items():
        name = graph.nodes[n]["name"]
        if len(name) > 4:
            name = name[:4] + "\n" + name[4:]
        tm = tasks_m[n]
        tf_str = "0" if tm["TF"] == 0 else f"{tm['TF']:.0f}"
        label = f"{n} (m={tm['duration']:.0f}d)\n{name}\nTF={tf_str}"
        ax.text(
            x,
            y,
            label,
            ha="center",
            va="center",
            fontsize=9.6,
            color="#7f1d1d" if n in crit_nodes else "#1e293b",
            fontweight="bold" if n in crit_nodes else "normal",
            linespacing=1.1,
        )

    cp_m_str = " ; ".join("→".join(p) for p in cpm_m["critical_paths"])
    cp_p_str = " ; ".join("→".join(p) for p in cpm_pert["critical_paths"])
    ax.set_title(
        "E1：传统 CPM 关键路径网络图（主基准：最可能工期 m）",
        fontsize=17,
        loc="left",
        pad=26,
        fontweight="bold",
        color="#0f172a",
    )
    ax.text(
        0,
        1.01,
        f"m 基准总工期 = {cpm_m['total_duration']:.2f} 工作日（关键路径：{cp_m_str}）  |  "
        f"PERT 期望基准 = {cpm_pert['total_duration']:.2f} 工作日（{cp_p_str}）",
        transform=ax.transAxes,
        fontsize=10.4,
        color="#334155",
    )
    ax.legend(
        loc="lower center",
        bbox_to_anchor=(0.5, -0.08),
        ncol=2,
        frameon=False,
        fontsize=11.5,
        markerscale=0.45,
    )
    if pos is POSITIONS:
        ax.set_xlim(-0.6, 10.6)
        ax.set_ylim(-2.75, 2.95)
    else:
        ax.margins(0.15)
    ax.axis("off")
    fig.tight_layout(pad=2)
    _save_figure(fig, Path(outdir), "cpm_critical_path", dpi=300)


def draw_mc_distribution(
    t_samples: np.ndarray,
    cpm_m_total: float,
    cpm_pert_total: float,
    summary: Mapping[str, object],
    outdir: Path,
) -> None:
    """E2：绘制蒙特卡洛项目总工期分布直方图与累积分布曲线（CDF）。"""
    _configure_matplotlib()
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.5, 5.4))
    fig.patch.set_facecolor("white")

    mean_v = float(summary["mean"])
    p50 = float(summary["P50"])
    p80 = float(summary["P80"])
    p90 = float(summary["P90"])
    p95 = float(summary["P95"])
    d0 = float(summary["primary_deadline"])
    p_d0 = float(summary["primary_on_time_prob"])

    # 左图：直方图
    bins = np.linspace(float(np.min(t_samples)), float(np.max(t_samples)), 55)
    ax1.hist(
        t_samples,
        bins=bins,
        density=True,
        color="#3b82f6",
        alpha=0.58,
        edgecolor="white",
        linewidth=0.5,
        label="仿真工期密度 (N=50,000)",
    )
    ax1.axvline(cpm_m_total, color="#0f766e", linestyle="--", linewidth=1.8, label=f"CPM (m) = {cpm_m_total:.2f} 天")
    ax1.axvline(cpm_pert_total, color="#6366f1", linestyle=":", linewidth=1.9, label=f"CPM (PERT) = {cpm_pert_total:.2f} 天")
    ax1.axvline(mean_v, color="#1d4ed8", linestyle="-", linewidth=2.0, label=f"MC 均值 = {mean_v:.2f} 天")
    ax1.axvline(d0, color="#d97706", linestyle="-.", linewidth=1.9, label=f"主截止期限 D0 = {d0:.0f} 天")
    ax1.axvline(p90, color="#dc2626", linestyle="--", linewidth=1.9, label=f"P90 = {p90:.2f} 天")

    ax1.set_title("项目总工期概率分布直方图", fontsize=13, fontweight="bold", pad=10)
    ax1.set_xlabel("项目总工期（工作日）", fontsize=11)
    ax1.set_ylabel("概率密度", fontsize=11)
    ax1.grid(True, linestyle="--", alpha=0.35)
    ax1.legend(loc="upper right", fontsize=8.8, frameon=True, facecolor="white", framealpha=0.92)

    # 右图：经验 CDF
    sorted_t = np.sort(t_samples)
    cdf_y = np.arange(1, len(sorted_t) + 1) / len(sorted_t)
    # 采样绘图点保持 SVG/PNG 清晰轻便
    idx = np.linspace(0, len(sorted_t) - 1, 1500, dtype=int)
    ax2.plot(sorted_t[idx], cdf_y[idx] * 100.0, color="#1d4ed8", linewidth=2.2, label="经验累积分布 CDF")

    markers = [
        (p50, 50.0, "#475569", f"P50={p50:.2f}天"),
        (p80, 80.0, "#0284c7", f"P80={p80:.2f}天"),
        (p90, 90.0, "#dc2626", f"P90={p90:.2f}天"),
        (p95, 95.0, "#7c3aed", f"P95={p95:.2f}天"),
    ]
    for xv, yv, col, txt in markers:
        ax2.scatter([xv], [yv], color=col, s=36, zorder=5)
        ax2.hlines(yv, float(sorted_t[0]), xv, colors=col, linestyles=":", linewidth=1.0, alpha=0.7)
        ax2.annotate(
            txt,
            xy=(xv, yv),
            xytext=(xv + 0.65, yv - 5.5 if yv > 85 else yv - 4.5),
            fontsize=8.6,
            color=col,
            fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.18", facecolor="white", edgecolor="none", alpha=0.82),
        )

    ax2.axvline(d0, color="#d97706", linestyle="-.", linewidth=1.8, label=f"主截止期限 D0={d0:.0f}天 (按期率 {p_d0*100:.1f}%)")
    ax2.scatter([d0], [p_d0 * 100.0], color="#d97706", s=50, zorder=6)

    ax2.set_title("项目总工期累积分布曲线（CDF）", fontsize=13, fontweight="bold", pad=10)
    ax2.set_xlabel("项目总工期（工作日）", fontsize=11)
    ax2.set_ylabel("按期完工累计概率（%）", fontsize=11)
    ax2.set_ylim(0, 103)
    ax2.grid(True, linestyle="--", alpha=0.35)
    ax2.legend(loc="lower right", fontsize=8.8, frameon=True, facecolor="white", framealpha=0.92)

    fig.suptitle("E2：Beta-PERT 蒙特卡洛仿真工期分布与关键分位数（N = 50,000）", fontsize=14.5, fontweight="bold", y=1.02)
    fig.tight_layout()
    _save_figure(fig, Path(outdir), "mc_duration_distribution", dpi=300)


def draw_deadline_probability_curve(
    t_samples: np.ndarray,
    cpm_m_total: float,
    deadline_df: pd.DataFrame,
    p90_val: float,
    outdir: Path,
) -> None:
    """E2：绘制不同截止工期下的按期完工概率曲线。"""
    _configure_matplotlib()
    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    fig.patch.set_facecolor("white")

    d_min = int(np.floor(np.min(t_samples)))
    d_max = int(np.ceil(np.max(t_samples)))
    d_grid = np.arange(d_min, d_max + 1)
    probs = np.array([float(np.mean(t_samples <= d)) * 100.0 for d in d_grid])

    ax.plot(d_grid, probs, color="#2563eb", linewidth=2.3, label="按期完工概率 P(T ≤ D)")
    ax.fill_between(d_grid, 0, probs, color="#93c5fd", alpha=0.22)
    ax.axhline(90.0, color="#dc2626", linestyle="--", linewidth=1.3, label="90% 置信阈值（P90）")
    ax.axvline(cpm_m_total, color="#0f766e", linestyle=":", linewidth=1.6, label=f"CPM (m) = {cpm_m_total:.0f} 天")

    for _, row in deadline_df.iterrows():
        d_val = float(row["deadline"])
        p_val = float(row["on_time_prob"]) * 100.0
        is_p = bool(row["is_primary"])
        col = "#d97706" if is_p else "#1e3a8a"
        ax.scatter([d_val], [p_val], color=col, s=65 if is_p else 45, zorder=5)
        offset_y = -9.5 if p_val > 88 else 5.5
        offset_x = -0.35 if d_val < p90_val else 0.45
        if abs(d_val - cpm_m_total) < 0.5:
            offset_x = -1.25
            offset_y = 6.5
        if is_p:
            offset_x = -1.45
            offset_y = 3.5
        prefix = "D0=" if is_p else "D="
        ax.annotate(
            f"{prefix}{d_val:.0f}天\n({p_val:.1f}%)",
            xy=(d_val, p_val),
            xytext=(d_val + offset_x, max(3.0, min(96.0, p_val + offset_y))),
            fontsize=8.8,
            fontweight="bold" if is_p else "normal",
            color=col,
            ha="center",
            bbox=dict(boxstyle="round,pad=0.18", facecolor="white", edgecolor="none", alpha=0.82),
        )

    ax.set_title("E2：不同承诺截止工期下的项目按期完工概率", fontsize=13.5, fontweight="bold", pad=10)
    ax.set_xlabel("承诺截止工期 D（工作日）", fontsize=11)
    ax.set_ylabel("按期完工概率（%）", fontsize=11)
    ax.set_ylim(0, 105)
    ax.grid(True, linestyle="--", alpha=0.35)
    ax.legend(loc="lower right", fontsize=9.5, frameon=True, facecolor="white")
    fig.tight_layout()
    _save_figure(fig, Path(outdir), "deadline_probability_curve", dpi=300)


def draw_sensitivity_and_criticality(
    sens_df: pd.DataFrame,
    selected_top3: Sequence[str],
    outdir: Path,
) -> None:
    """E3：分别绘制任务敏感度排名水平条形图与关键度指数（CI）水平条形图。"""
    _configure_matplotlib()

    # 图 5：敏感度排名（Spearman |ρ| 与 Pearson |r|）
    df_s = sens_df.copy()
    df_s["spearman_plot"] = df_s["spearman_rho"].fillna(0.0).abs()
    df_s["pearson_plot"] = df_s["pearson_r"].fillna(0.0).abs()
    df_s = df_s.sort_values(by=["spearman_plot", "task_id"], ascending=[True, False])

    fig, ax = plt.subplots(figsize=(9.8, 6.4))
    fig.patch.set_facecolor("white")
    y = np.arange(len(df_s))
    height = 0.38

    top_set = set(selected_top3)
    colors_s = ["#dc2626" if tid in top_set else "#2563eb" for tid in df_s["task_id"]]
    colors_p = ["#fca5a5" if tid in top_set else "#93c5fd" for tid in df_s["task_id"]]

    ax.barh(y + height / 2, df_s["spearman_plot"], height=height, color=colors_s, label=f"Spearman 秩相关 |ρ|（红标为 E4 筛选 Top-3: {','.join(selected_top3)}）")
    ax.barh(y - height / 2, df_s["pearson_plot"], height=height, color=colors_p, label="Pearson 线性相关 |r|")

    labels = [f"{tid} {name}" for tid, name in zip(df_s["task_id"], df_s["task_name"])]
    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=10.5)
    for yi, sv in zip(y, df_s["spearman_plot"]):
        ax.text(sv + 0.008, yi + height / 2, f"{sv:.3f}", va="center", fontsize=9.2, color="#1e293b")

    ax.set_xlim(0, max(df_s["spearman_plot"].max(), df_s["pearson_plot"].max()) * 1.16)
    ax.set_title("E3：WBS 任务工期敏感度排名（Spearman |ρ| 与 Pearson |r|）", fontsize=13.5, fontweight="bold", pad=10)
    ax.set_xlabel("相关系数绝对值", fontsize=11)
    ax.grid(True, axis="x", linestyle="--", alpha=0.35)
    ax.legend(loc="lower right", fontsize=9.5, frameon=True, facecolor="white")
    fig.tight_layout()
    _save_figure(fig, Path(outdir), "sensitivity_ranking", dpi=300)

    # 图 6：关键度指数 CI
    df_c = sens_df.sort_values(by=["criticality_index", "task_id"], ascending=[True, False]).copy()
    fig2, ax2 = plt.subplots(figsize=(9.8, 6.4))
    fig2.patch.set_facecolor("white")
    y2 = np.arange(len(df_c))
    ci_vals = df_c["criticality_index"].to_numpy() * 100.0
    ci_cols = [
        "#b91c1c" if v >= 99.9 else ("#f59e0b" if v >= 20.0 else "#64748b")
        for v in ci_vals
    ]
    ax2.barh(y2, ci_vals, height=0.62, color=ci_cols)
    labels_c = [f"{tid} {name}" for tid, name in zip(df_c["task_id"], df_c["task_name"])]
    ax2.set_yticks(y2)
    ax2.set_yticklabels(labels_c, fontsize=10.5)
    for yi, cv in zip(y2, ci_vals):
        if cv == 0.0:
            txt = "0.00%（真实为0）"
        elif cv < 0.01:
            txt = f"{cv:.3f}%"
        elif 99.9 < cv < 100.0:
            txt = f"{cv:.3f}%"
        else:
            txt = f"{cv:.2f}%"
        ax2.text(cv + 1.2, yi, txt, va="center", fontsize=9.2, color="#1e293b")

    ax2.set_xlim(0, 118)
    ax2.set_title("E3：任务关键度指数（Criticality Index, CI）分布", fontsize=13.5, fontweight="bold", pad=10)
    ax2.set_xlabel("在 50,000 次仿真中处于关键路径的频率（%）", fontsize=11)
    ax2.grid(True, axis="x", linestyle="--", alpha=0.35)
    from matplotlib.patches import Patch
    legend_handles = [
        Patch(facecolor="#b91c1c", label="必经瓶颈任务（CI ≈ 100%）"),
        Patch(facecolor="#f59e0b", label="竞争关键任务（20% ≤ CI < 100%）"),
        Patch(facecolor="#64748b", label="低频/非关键任务（CI < 20%）"),
    ]
    ax2.legend(handles=legend_handles, loc="lower right", fontsize=9.2, frameon=True, facecolor="white")
    fig2.tight_layout()
    _save_figure(fig2, Path(outdir), "criticality_index", dpi=300)


def draw_risk_control_comparison(rc_res: Mapping[str, object], outdir: Path) -> None:
    """E4：绘制风险缓解前后工期分布与 S0–S3 管控方案对比图。"""
    _configure_matplotlib()
    t_s0 = rc_res["T_S0"]
    t_s2 = rc_res["T_S2"]
    d0 = float(rc_res["D0"])
    d_buf = float(rc_res["D_buffer_S1"])
    comp_df: pd.DataFrame = rc_res["comparison_table"]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.8, 5.5))
    fig.patch.set_facecolor("white")

    # 左图：S0/S1 原始分布 vs S2/S3 缓解后分布
    bins = np.linspace(float(min(np.min(t_s0), np.min(t_s2))), float(max(np.max(t_s0), np.max(t_s2))), 50)
    ax1.hist(t_s0, bins=bins, density=True, histtype="stepfilled", alpha=0.35, color="#64748b", edgecolor="#334155", linewidth=1.2, label="S0/S1 原始工期分布")
    ax1.hist(t_s2, bins=bins, density=True, histtype="stepfilled", alpha=0.40, color="#059669", edgecolor="#047857", linewidth=1.4, label=f"S2/S3 缓解后分布（Top-3: {','.join(rc_res['target_task_ids'])}）")
    ax1.axvline(d0, color="#d97706", linestyle="-.", linewidth=1.8, label=f"原截止期限 D0 = {d0:.0f} 天")
    ax1.axvline(d_buf, color="#dc2626", linestyle="--", linewidth=1.8, label=f"缓冲后期限 D_buf = {d_buf:.0f} 天")

    ax1.set_title("风险缓解前后项目工期分布对比", fontsize=13, fontweight="bold", pad=10)
    ax1.set_xlabel("项目总工期（工作日）", fontsize=11)
    ax1.set_ylabel("概率密度", fontsize=11)
    ax1.grid(True, linestyle="--", alpha=0.35)
    ax1.legend(loc="upper right", fontsize=8.8, frameon=True, facecolor="white")

    # 右图：S0–S3 承诺期限按期完工概率与 P90 对比
    x = np.arange(len(comp_df))
    probs = comp_df["on_time_prob_at_committed"].to_numpy() * 100.0
    bar_colors = ["#64748b", "#0284c7", "#059669", "#7c3aed"]
    bars = ax2.bar(x, probs, width=0.52, color=bar_colors, alpha=0.88)
    for bar, (_, row) in zip(bars, comp_df.iterrows()):
        h = bar.get_height()
        ax2.text(
            bar.get_x() + bar.get_width() / 2,
            h + 1.5,
            f"{h:.1f}%\n(P90={row['P90']:.2f}天)",
            ha="center",
            va="bottom",
            fontsize=8.6,
            color="#0f172a",
        )
    ax2.axhline(90.0, color="#dc2626", linestyle=":", linewidth=1.4, label="90% 目标保障线")
    ax2.set_xticks(x)
    ax2.set_xticklabels(
        [f"{r['scenario_id']}\n(D={r['committed_deadline']:.0f}天)" for _, r in comp_df.iterrows()],
        fontsize=9.5,
    )
    ax2.set_ylim(0, 114)
    ax2.set_ylabel("承诺期限下按期完工概率（%）", fontsize=11)
    ax2.set_title("S0–S3 四种风险管控情景交付保障对比", fontsize=13, fontweight="bold", pad=10)
    ax2.grid(True, axis="y", linestyle="--", alpha=0.35)
    ax2.legend(loc="lower right", fontsize=9.2, frameon=True, facecolor="white")

    fig.suptitle("E4：工期缓冲与高风险任务不确定性缓解效果对比（CRN 配对）", fontsize=14.5, fontweight="bold", y=1.02)
    fig.tight_layout()
    _save_figure(fig, Path(outdir), "risk_control_comparison", dpi=300)


def draw_simulation_stability(stability_df: pd.DataFrame, outdir: Path) -> None:
    """E5：绘制不同模拟次数下的均值、P90 及按期概率经验稳定性趋势图。"""
    _configure_matplotlib()
    main_df = stability_df[stability_df["seed"] == 20261214].sort_values("n_sim")
    rep_df = stability_df[stability_df["seed"] != 20261214]

    n_vals = main_df["n_sim"].to_numpy()
    fig, axes = plt.subplots(1, 3, figsize=(14.5, 4.6))
    fig.patch.set_facecolor("white")

    # 子图 1：平均工期
    axes[0].plot(n_vals, main_df["mean"], marker="o", linewidth=2.0, color="#1d4ed8", label="主种子 (20261214)")
    if not rep_df.empty:
        axes[0].scatter([50000], rep_df["mean"], color="#dc2626", marker="D", s=55, zorder=5, label=f"复核种子 ({int(rep_df['seed'].iloc[0])})")
    axes[0].set_xscale("log")
    axes[0].set_xticks(n_vals)
    axes[0].set_xticklabels([f"{n:,}" for n in n_vals], fontsize=9)
    axes[0].set_title("平均工期稳定性", fontsize=12, fontweight="bold")
    axes[0].set_xlabel("模拟次数 N（对数刻度）", fontsize=10)
    axes[0].set_ylabel("平均工期（工作日）", fontsize=10)
    axes[0].grid(True, linestyle="--", alpha=0.35)
    axes[0].legend(fontsize=8.5)

    # 子图 2：P90 工期
    axes[1].plot(n_vals, main_df["P90"], marker="s", linewidth=2.0, color="#0f766e", label="主种子 (20261214)")
    if not rep_df.empty:
        axes[1].scatter([50000], rep_df["P90"], color="#dc2626", marker="D", s=55, zorder=5, label=f"复核种子 ({int(rep_df['seed'].iloc[0])})")
    axes[1].set_xscale("log")
    axes[1].set_xticks(n_vals)
    axes[1].set_xticklabels([f"{n:,}" for n in n_vals], fontsize=9)
    axes[1].set_title("P90 工期稳定性", fontsize=12, fontweight="bold")
    axes[1].set_xlabel("模拟次数 N（对数刻度）", fontsize=10)
    axes[1].set_ylabel("P90 工期（工作日）", fontsize=10)
    axes[1].grid(True, linestyle="--", alpha=0.35)
    axes[1].legend(fontsize=8.5)

    # 子图 3：按期完工概率及 Wilson 95% 区间
    p_pct = main_df["on_time_prob_D0"].to_numpy() * 100.0
    err_low = p_pct - main_df["wilson_95_low"].to_numpy() * 100.0
    err_high = main_df["wilson_95_high"].to_numpy() * 100.0 - p_pct
    axes[2].errorbar(
        n_vals,
        p_pct,
        yerr=[err_low, err_high],
        marker="^",
        linewidth=2.0,
        capsize=4,
        color="#d97706",
        label="主种子 + Wilson 95% 区间",
    )
    if not rep_df.empty:
        axes[2].scatter(
            [50000],
            rep_df["on_time_prob_D0"].to_numpy() * 100.0,
            color="#dc2626",
            marker="D",
            s=55,
            zorder=5,
            label=f"复核种子 ({int(rep_df['seed'].iloc[0])})",
        )
    axes[2].set_xscale("log")
    axes[2].set_xticks(n_vals)
    axes[2].set_xticklabels([f"{n:,}" for n in n_vals], fontsize=9)
    axes[2].set_title("按期完工概率 P(T≤D0) 稳定性", fontsize=12, fontweight="bold")
    axes[2].set_xlabel("模拟次数 N（对数刻度）", fontsize=10)
    axes[2].set_ylabel("按期完工概率（%）", fontsize=10)
    axes[2].grid(True, linestyle="--", alpha=0.35)
    axes[2].legend(loc="lower right", fontsize=8.5)

    fig.suptitle("E5：固定随机种子下不同模拟规模的经验稳定性检验", fontsize=14, fontweight="bold", y=1.03)
    fig.tight_layout()
    _save_figure(fig, Path(outdir), "simulation_stability", dpi=300)
