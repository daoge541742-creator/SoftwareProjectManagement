"""E3：任务敏感度（Pearson / Spearman）与关键度指数（Criticality Index）分析模块。"""
from typing import Iterable, List, Mapping
import numpy as np
import pandas as pd
from scipy.stats import pearsonr, spearmanr


def compute_sensitivity_and_criticality(
    rows: Iterable[Mapping[str, str]],
    order: List[str],
    durations: np.ndarray,
    total_duration: np.ndarray,
    total_float: np.ndarray,
    tol: float = 1e-8,
) -> pd.DataFrame:
    """计算 18 项任务的 Pearson r、Spearman ρ 及每轮动态关键路径上的关键度指数 CI。

    常量任务（a=m=b）的方差为零，相关系数记为 NaN（输出表中标记为 NA）。
    """
    row_map = {r["task_id"].strip(): r for r in rows}
    if np.min(total_float) < -tol:
        raise ValueError(f"检测到负总时差: min(TF)={np.min(total_float)}")

    records = []
    for j, tid in enumerate(order):
        d_col = durations[:, j]
        tf_col = total_float[:, j]
        ci = float(np.mean(np.abs(tf_col) <= tol))
        if not (0.0 <= ci <= 1.0):
            raise ValueError(f"任务 {tid} 关键度指数越界: {ci}")

        is_const = bool(np.ptp(d_col) <= 1e-12)
        if is_const:
            p_r = float("nan")
            p_pval = float("nan")
            s_rho = float("nan")
            s_pval = float("nan")
        else:
            p_res = pearsonr(d_col, total_duration)
            s_res = spearmanr(d_col, total_duration)
            p_r = float(p_res.statistic)
            p_pval = float(p_res.pvalue)
            s_rho = float(s_res.statistic)
            s_pval = float(s_res.pvalue)

        r_meta = row_map[tid]
        records.append(
            {
                "task_id": tid,
                "task_name": r_meta["task_name"],
                "wbs_category": r_meta["wbs_category"],
                "a": float(r_meta["optimistic"]),
                "m": float(r_meta["most_likely"]),
                "b": float(r_meta["pessimistic"]),
                "range_width": float(r_meta["pessimistic"]) - float(r_meta["optimistic"]),
                "sample_mean": float(np.mean(d_col)),
                "sample_std": float(np.std(d_col, ddof=1)),
                "pearson_r": p_r,
                "abs_pearson_r": abs(p_r) if np.isfinite(p_r) else -1.0,
                "pearson_pvalue": p_pval,
                "spearman_rho": s_rho,
                "abs_spearman_rho": abs(s_rho) if np.isfinite(s_rho) else -1.0,
                "spearman_pvalue": s_pval,
                "criticality_index": ci,
            }
        )

    df = pd.DataFrame(records)

    # Spearman 降序排名（NA 置末，同值按 task_id 升序）
    spearman_sorted = df.sort_values(
        by=["abs_spearman_rho", "task_id"], ascending=[False, True]
    ).reset_index(drop=True)
    spearman_rank_map = {
        tid: (idx + 1 if np.isfinite(val) else None)
        for idx, (tid, val) in enumerate(
            zip(spearman_sorted["task_id"], spearman_sorted["spearman_rho"])
        )
    }

    # Pearson 降序排名
    pearson_sorted = df.sort_values(
        by=["abs_pearson_r", "task_id"], ascending=[False, True]
    ).reset_index(drop=True)
    pearson_rank_map = {
        tid: (idx + 1 if np.isfinite(val) else None)
        for idx, (tid, val) in enumerate(
            zip(pearson_sorted["task_id"], pearson_sorted["pearson_r"])
        )
    }

    # CI 降序排名（同值按 task_id 升序）
    ci_sorted = df.sort_values(
        by=["criticality_index", "task_id"], ascending=[False, True]
    ).reset_index(drop=True)
    ci_rank_map = {tid: idx + 1 for idx, tid in enumerate(ci_sorted["task_id"])}

    df["spearman_rank"] = df["task_id"].map(spearman_rank_map)
    df["pearson_rank"] = df["task_id"].map(pearson_rank_map)
    df["criticality_rank"] = df["task_id"].map(ci_rank_map)

    # 按 Spearman 敏感度降序返回主表
    df = df.sort_values(
        by=["abs_spearman_rho", "task_id"], ascending=[False, True]
    ).reset_index(drop=True)
    return df
