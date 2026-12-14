"""E2 & E5：向量化蒙特卡洛工期仿真与经验稳定性检验模块。"""
import math
from typing import Dict, Iterable, List, Mapping, Optional, Sequence, Tuple
import networkx as nx
import numpy as np
import pandas as pd

from src.pert import sample_beta_pert_from_uniform


def wilson_interval(k: int, n: int, z: float = 1.959963984540054) -> Tuple[float, float, float]:
    """计算二项比例 Wilson 95% 置信区间（反映有限次数模拟的抽样误差）。"""
    if n <= 0:
        raise ValueError("样本量 n 必须为正整数")
    p = k / n
    z2 = z * z
    denom = 1.0 + z2 / n
    center = (p + z2 / (2.0 * n)) / denom
    half = (z * math.sqrt((p * (1.0 - p) + z2 / (4.0 * n)) / n)) / denom
    return p, max(0.0, center - half), min(1.0, center + half)


def build_topology_indices(
    graph: nx.DiGraph, order: List[str]
) -> Tuple[List[List[int]], List[List[int]]]:
    """构建与拓扑序一致的前置/后续任务索引表，供 NumPy 向量化递推使用。"""
    idx_map = {tid: idx for idx, tid in enumerate(order)}
    preds = [[idx_map[p] for p in graph.predecessors(tid)] for tid in order]
    succs = [[idx_map[s] for s in graph.successors(tid)] for tid in order]
    return preds, succs


def vectorized_cpm_matrix(
    preds_idx: List[List[int]],
    succs_idx: List[List[int]],
    durations: np.ndarray,
    tol: float = 1e-8,
) -> Dict[str, np.ndarray]:
    """对 (N, K) 随机工期矩阵按拓扑序执行向量化正/反向 CPM 计算。

    禁止仅沿固定确定性关键路径累加；每轮均重新识别所有依赖约束并计算 ES/EF/LS/LF/TF。
    """
    n_sim, n_tasks = durations.shape
    es = np.zeros((n_sim, n_tasks), dtype=np.float64)
    ef = np.zeros((n_sim, n_tasks), dtype=np.float64)

    for j in range(n_tasks):
        p_list = preds_idx[j]
        if p_list:
            es[:, j] = np.max(ef[:, p_list], axis=1)
        ef[:, j] = es[:, j] + durations[:, j]

    total_duration = np.max(ef, axis=1)

    ls = np.zeros((n_sim, n_tasks), dtype=np.float64)
    lf = np.zeros((n_sim, n_tasks), dtype=np.float64)

    for j in range(n_tasks - 1, -1, -1):
        s_list = succs_idx[j]
        if s_list:
            lf[:, j] = np.min(ls[:, s_list], axis=1)
        else:
            lf[:, j] = total_duration
        ls[:, j] = lf[:, j] - durations[:, j]

    tf = ls - es
    if np.min(tf) < -tol:
        raise ValueError(f"蒙特卡洛向量化 CPM 出现负总时差: min(TF)={np.min(tf)}")

    return {
        "total_duration": total_duration,
        "ES": es,
        "EF": ef,
        "LS": ls,
        "LF": lf,
        "TF": tf,
    }


def summarize_durations(
    total_durations: np.ndarray,
    deadlines: Sequence[float],
    primary_deadline: float,
) -> Dict[str, object]:
    """汇总工期分布统计量及各截止期限按期完工概率（含 Wilson 95% 区间）。"""
    t = np.asarray(total_durations, dtype=np.float64)
    n = int(t.shape[0])
    mean_val = float(np.mean(t))
    std_val = float(np.std(t, ddof=1)) if n > 1 else 0.0
    p50, p80, p90, p95 = (
        float(x) for x in np.percentile(t, [50.0, 80.0, 90.0, 95.0], method="linear")
    )

    deadline_rows = []
    for d in deadlines:
        k = int(np.sum(t <= d))
        p_on, ci_low, ci_high = wilson_interval(k, n)
        deadline_rows.append(
            {
                "deadline": float(d),
                "is_primary": bool(abs(d - primary_deadline) <= 1e-9),
                "on_time_count": k,
                "n_sim": n,
                "on_time_prob": p_on,
                "delay_prob": 1.0 - p_on,
                "wilson_95_low": ci_low,
                "wilson_95_high": ci_high,
            }
        )

    primary_row = next(r for r in deadline_rows if r["is_primary"])
    return {
        "n_sim": n,
        "mean": mean_val,
        "std": std_val,
        "min": float(np.min(t)),
        "max": float(np.max(t)),
        "P50": p50,
        "P80": p80,
        "P90": p90,
        "P95": p95,
        "primary_deadline": float(primary_deadline),
        "primary_on_time_prob": primary_row["on_time_prob"],
        "primary_delay_prob": primary_row["delay_prob"],
        "primary_wilson_95_low": primary_row["wilson_95_low"],
        "primary_wilson_95_high": primary_row["wilson_95_high"],
        "deadline_table": pd.DataFrame(deadline_rows),
    }


def run_monte_carlo(
    rows: Iterable[Mapping[str, str]],
    order: List[str],
    graph: nx.DiGraph,
    n_sim: int = 50000,
    seed: int = 20261214,
    lam: float = 4.0,
    deadlines: Optional[Sequence[float]] = None,
    primary_deadline: Optional[float] = None,
    u_matrix: Optional[np.ndarray] = None,
    tol: float = 1e-8,
) -> Dict[str, object]:
    """执行完整 Beta-PERT 蒙特卡洛仿真并返回原始样本与统计汇总。"""
    row_map = {r["task_id"].strip(): r for r in rows}
    a_arr = np.array([float(row_map[tid]["optimistic"]) for tid in order], dtype=np.float64)
    m_arr = np.array([float(row_map[tid]["most_likely"]) for tid in order], dtype=np.float64)
    b_arr = np.array([float(row_map[tid]["pessimistic"]) for tid in order], dtype=np.float64)

    if u_matrix is None:
        rng = np.random.default_rng(seed)
        # 避免严格等于 0 或 1 导致潜在边界浮点误差
        u_matrix = rng.random((n_sim, len(order)))
    else:
        n_sim = int(u_matrix.shape[0])

    durations = sample_beta_pert_from_uniform(u_matrix, a_arr, m_arr, b_arr, lam=lam)
    preds_idx, succs_idx = build_topology_indices(graph, order)
    cpm_mat = vectorized_cpm_matrix(preds_idx, succs_idx, durations, tol=tol)

    if deadlines is None:
        cpm_m_est = float(vectorized_cpm_matrix(preds_idx, succs_idx, m_arr[None, :], tol=tol)["total_duration"][0])
        base = math.ceil(cpm_m_est)
        deadlines = [float(base + off) for off in (0, 3, 5, 10)]
        if primary_deadline is None:
            primary_deadline = float(base + 5)
    elif primary_deadline is None:
        primary_deadline = float(deadlines[0])

    summary = summarize_durations(cpm_mat["total_duration"], deadlines, primary_deadline)
    return {
        "seed": seed,
        "n_sim": n_sim,
        "lam": lam,
        "order": list(order),
        "a": a_arr,
        "m": m_arr,
        "b": b_arr,
        "U": u_matrix,
        "D": durations,
        "T": cpm_mat["total_duration"],
        "ES": cpm_mat["ES"],
        "EF": cpm_mat["EF"],
        "LS": cpm_mat["LS"],
        "LF": cpm_mat["LF"],
        "TF": cpm_mat["TF"],
        "summary": summary,
    }


def run_stability_experiment(
    t_formal: np.ndarray,
    counts: Sequence[int],
    primary_deadline: float,
    rows: Iterable[Mapping[str, str]],
    order: List[str],
    graph: nx.DiGraph,
    lam: float = 4.0,
    replication_seed: int = 20261216,
) -> pd.DataFrame:
    """E5：基于正式模拟结果的嵌套前缀检验经验稳定性，并附加独立随机种子复核。"""
    n_total = len(t_formal)
    ref_mean = float(np.mean(t_formal))
    ref_p90 = float(np.percentile(t_formal, 90.0, method="linear"))
    ref_prob = float(np.mean(t_formal <= primary_deadline))

    records = []
    for n in counts:
        if n > n_total:
            raise ValueError(f"稳定性子样本规模 {n} 超过总模拟次数 {n_total}")
        sub = t_formal[:n]
        mean_val = float(np.mean(sub))
        std_val = float(np.std(sub, ddof=1))
        p50 = float(np.percentile(sub, 50.0, method="linear"))
        p90 = float(np.percentile(sub, 90.0, method="linear"))
        k = int(np.sum(sub <= primary_deadline))
        prob, ci_low, ci_high = wilson_interval(k, n)
        records.append(
            {
                "sample_type": "主种子嵌套前缀 (20261214)",
                "seed": 20261214,
                "n_sim": int(n),
                "mean": mean_val,
                "std": std_val,
                "P50": p50,
                "P90": p90,
                "on_time_prob_D0": prob,
                "wilson_95_low": ci_low,
                "wilson_95_high": ci_high,
                "diff_mean_vs_50k": mean_val - ref_mean,
                "diff_P90_vs_50k": p90 - ref_p90,
                "diff_prob_vs_50k": prob - ref_prob,
            }
        )

    # 独立随机种子复核（50000 次）以检查经验稳定性
    rep = run_monte_carlo(
        rows=rows,
        order=order,
        graph=graph,
        n_sim=n_total,
        seed=replication_seed,
        lam=lam,
        deadlines=[primary_deadline],
        primary_deadline=primary_deadline,
    )
    t_rep = rep["T"]
    rep_mean = float(np.mean(t_rep))
    rep_std = float(np.std(t_rep, ddof=1))
    rep_p50 = float(np.percentile(t_rep, 50.0, method="linear"))
    rep_p90 = float(np.percentile(t_rep, 90.0, method="linear"))
    rep_k = int(np.sum(t_rep <= primary_deadline))
    rep_prob, rep_low, rep_high = wilson_interval(rep_k, n_total)
    records.append(
        {
            "sample_type": f"独立种子复核 ({replication_seed})",
            "seed": replication_seed,
            "n_sim": int(n_total),
            "mean": rep_mean,
            "std": rep_std,
            "P50": rep_p50,
            "P90": rep_p90,
            "on_time_prob_D0": rep_prob,
            "wilson_95_low": rep_low,
            "wilson_95_high": rep_high,
            "diff_mean_vs_50k": rep_mean - ref_mean,
            "diff_P90_vs_50k": rep_p90 - ref_p90,
            "diff_prob_vs_50k": rep_prob - ref_prob,
        }
    )

    return pd.DataFrame(records)
