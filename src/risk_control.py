"""E4：风险管控与缓解情景对比实验模块（含独立筛选样本及共同随机数配对对比）。"""
import copy
import math
from typing import Dict, Iterable, List, Mapping, Sequence
import networkx as nx
import numpy as np
import pandas as pd

from src.monte_carlo import run_monte_carlo, summarize_durations, wilson_interval
from src.sensitivity import compute_sensitivity_and_criticality


def select_top_risk_tasks(
    rows: Iterable[Mapping[str, str]],
    order: List[str],
    graph: nx.DiGraph,
    top_k: int = 3,
    selection_n: int = 50000,
    selection_seed: int = 20261215,
    lam: float = 4.0,
) -> Dict[str, object]:
    """使用独立筛选样本识别 Spearman |ρ| 最高的 top_k 项任务，避免选择偏差。"""
    mc_sel = run_monte_carlo(
        rows=rows,
        order=order,
        graph=graph,
        n_sim=selection_n,
        seed=selection_seed,
        lam=lam,
    )
    sens_df = compute_sensitivity_and_criticality(
        rows=rows,
        order=order,
        durations=mc_sel["D"],
        total_duration=mc_sel["T"],
        total_float=mc_sel["TF"],
    )
    valid_df = sens_df[sens_df["spearman_rho"].notna()].copy()
    selected_ids = list(valid_df["task_id"].head(top_k))
    return {
        "selection_seed": selection_seed,
        "selection_n": selection_n,
        "selected_task_ids": selected_ids,
        "selection_table": sens_df,
    }


def build_mitigated_tasks(
    rows: Iterable[Mapping[str, str]],
    target_ids: Sequence[str],
    uncertainty_scale: float = 0.5,
) -> List[Dict[str, str]]:
    """在不修改原始任务数据的前提下，构造缓解情景的新三点估算副本。

    规则：a' = m + scale * (a - m), b' = m + scale * (b - m), m 保持不变。
    """
    target_set = set(target_ids)
    new_rows: List[Dict[str, str]] = []
    for row in rows:
        r_copy = copy.deepcopy(dict(row))
        tid = r_copy["task_id"].strip()
        if tid in target_set:
            a = float(r_copy["optimistic"])
            m = float(r_copy["most_likely"])
            b = float(r_copy["pessimistic"])
            a_new = m + uncertainty_scale * (a - m)
            b_new = m + uncertainty_scale * (b - m)
            r_copy["optimistic"] = f"{a_new:.6g}"
            r_copy["pessimistic"] = f"{b_new:.6g}"
        new_rows.append(r_copy)
    return new_rows


def run_risk_control_experiment(
    rows: List[Mapping[str, str]],
    order: List[str],
    graph: nx.DiGraph,
    formal_mc: Dict[str, object],
    config: Mapping[str, object],
) -> Dict[str, object]:
    """运行 S0/S1/S2/S3 四种风险管控情景对比实验。

    - S0：原始基准情景（主截止工期 D0）
    - S1：仅设置工期缓冲（分布与 S0 完全一致，承诺期限调整为 D_buffer = ceil(P90_S0)）
    - S2：对独立筛选出的高敏感度前三任务缩减 50% 不确定性区间（共同随机数 CRN 配对，期限仍为 D0）
    - S3：联合采用不确定性缓解（S2）与工期缓冲（D_buffer）
    """
    rc_cfg = config["risk_scenario"]
    top_k = int(rc_cfg["top_k_by_spearman"])
    sel_seed = int(rc_cfg["selection_seed"])
    sel_n = int(rc_cfg["selection_n"])
    scale = float(rc_cfg["uncertainty_scale"])
    lam = float(config["beta_pert_lambda"])

    selection = select_top_risk_tasks(
        rows=rows,
        order=order,
        graph=graph,
        top_k=top_k,
        selection_n=sel_n,
        selection_seed=sel_seed,
        lam=lam,
    )
    target_ids = selection["selected_task_ids"]

    t_s0 = formal_mc["T"]
    s0_summary = formal_mc["summary"]
    d0 = float(s0_summary["primary_deadline"])
    deadlines = list(s0_summary["deadline_table"]["deadline"])
    d_buffer = float(math.ceil(s0_summary["P90"]))
    all_deadlines = sorted(set(deadlines + [d_buffer]))

    mitigated_rows = build_mitigated_tasks(rows, target_ids, uncertainty_scale=scale)

    # 记录被干预任务的新旧三点工期与 PERT 均值变化
    orig_map = {r["task_id"].strip(): r for r in rows}
    mit_map = {r["task_id"].strip(): r for r in mitigated_rows}
    mitigated_param_rows = []
    for tid in target_ids:
        ro = orig_map[tid]
        rm = mit_map[tid]
        ao, mo, bo = float(ro["optimistic"]), float(ro["most_likely"]), float(ro["pessimistic"])
        am, mm, bm = float(rm["optimistic"]), float(rm["most_likely"]), float(rm["pessimistic"])
        pert_o = (ao + lam * mo + bo) / (lam + 2.0)
        pert_m = (am + lam * mm + bm) / (lam + 2.0)
        mitigated_param_rows.append(
            {
                "task_id": tid,
                "task_name": ro["task_name"],
                "a_orig": ao,
                "m_orig": mo,
                "b_orig": bo,
                "pert_mean_orig": pert_o,
                "a_new": am,
                "m_new": mm,
                "b_new": bm,
                "pert_mean_new": pert_m,
                "delta_pert_mean": pert_m - pert_o,
                "range_orig": bo - ao,
                "range_new": bm - am,
            }
        )

    # S2 与 S0 共享同一组均匀随机数矩阵 U（共同随机数 CRN 配对降噪）
    mc_s2 = run_monte_carlo(
        rows=mitigated_rows,
        order=order,
        graph=graph,
        n_sim=formal_mc["n_sim"],
        seed=formal_mc["seed"],
        lam=lam,
        deadlines=all_deadlines,
        primary_deadline=d0,
        u_matrix=formal_mc["U"],
    )
    t_s2 = mc_s2["T"]

    s0_ext = summarize_durations(t_s0, all_deadlines, d0)
    s1_ext = summarize_durations(t_s0, all_deadlines, d_buffer)
    s2_ext = summarize_durations(t_s2, all_deadlines, d0)
    s3_ext = summarize_durations(t_s2, all_deadlines, d_buffer)

    # 配对均值差与标准误
    diff_t = t_s2 - t_s0
    diff_mean = float(np.mean(diff_t))
    diff_se = float(np.std(diff_t, ddof=1) / math.sqrt(len(diff_t)))
    diff_ci_low = diff_mean - 1.959963984540054 * diff_se
    diff_ci_high = diff_mean + 1.959963984540054 * diff_se

    def _prob_at(summary_obj: Dict[str, object], deadline_val: float) -> float:
        tbl = summary_obj["deadline_table"]
        row = tbl[tbl["deadline"] == deadline_val].iloc[0]
        return float(row["on_time_prob"])

    scenarios = [
        ("S0", "原始基准情景", s0_ext, d0, "无缓解、主截止期限 D0"),
        ("S1", "仅设置工期缓冲", s1_ext, d_buffer, f"工期分布不变，承诺期限缓冲至 ceil(P90_S0)={d_buffer:.0f}日"),
        ("S2", "降低高风险任务不确定性", s2_ext, d0, f"Top-{top_k}任务({','.join(target_ids)})不确定性缩减50%，期限仍为D0"),
        ("S3", "缓解措施+工期缓冲联合", s3_ext, d_buffer, f"Top-{top_k}不确定性缩减50% + 承诺期限缓冲至{d_buffer:.0f}日"),
    ]

    comp_rows = []
    for code, name, summ, d_commit, desc in scenarios:
        p_at_d0 = _prob_at(summ, d0)
        p_at_commit = _prob_at(summ, d_commit)
        k_commit = int(round(p_at_commit * summ["n_sim"]))
        _, ci_l, ci_h = wilson_interval(k_commit, summ["n_sim"])
        comp_rows.append(
            {
                "scenario_id": code,
                "scenario_name": name,
                "committed_deadline": d_commit,
                "mean": summ["mean"],
                "std": summ["std"],
                "P50": summ["P50"],
                "P80": summ["P80"],
                "P90": summ["P90"],
                "P95": summ["P95"],
                "on_time_prob_at_D0": p_at_d0,
                "on_time_prob_at_committed": p_at_commit,
                "delay_prob_at_committed": 1.0 - p_at_commit,
                "committed_wilson_95_low": ci_l,
                "committed_wilson_95_high": ci_h,
                "delta_mean_vs_S0": summ["mean"] - s0_ext["mean"],
                "delta_std_vs_S0": summ["std"] - s0_ext["std"],
                "delta_P90_vs_S0": summ["P90"] - s0_ext["P90"],
                "delta_prob_D0_vs_S0": p_at_d0 - _prob_at(s0_ext, d0),
                "delta_prob_committed_vs_S0": p_at_commit - _prob_at(s0_ext, d0),
                "description": desc,
            }
        )

    return {
        "selection": selection,
        "target_task_ids": target_ids,
        "mitigated_params": pd.DataFrame(mitigated_param_rows),
        "D0": d0,
        "D_buffer_S1": d_buffer,
        "D_buffer_S2_P90_ceil": float(math.ceil(s2_ext["P90"])),
        "comparison_table": pd.DataFrame(comp_rows),
        "T_S0": t_s0,
        "T_S2": t_s2,
        "paired_diff_mean": diff_mean,
        "paired_diff_se": diff_se,
        "paired_diff_95_ci": [diff_ci_low, diff_ci_high],
        "mc_S2": mc_s2,
    }
