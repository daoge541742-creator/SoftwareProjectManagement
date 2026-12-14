"""统一实验入口：执行阶段一校验及 E1–E5 全部正式仿真实验并导出表格与图表。"""
import json
import math
import platform
from pathlib import Path
import matplotlib
import networkx as nx
import numpy as np
import pandas as pd
import scipy
import yaml

from src.cpm import run_cpm_benchmarks
from src.monte_carlo import run_monte_carlo, run_stability_experiment
from src.risk_control import run_risk_control_experiment
from src.sensitivity import compute_sensitivity_and_criticality
from src.task_validation import load_tasks, validate_tasks
from src.visualization import (
    draw_cpm_critical_path,
    draw_deadline_probability_curve,
    draw_mc_distribution,
    draw_network,
    draw_risk_control_comparison,
    draw_sensitivity_and_criticality,
    draw_simulation_stability,
)

ROOT = Path(__file__).resolve().parent


def load_config(path: Path) -> dict:
    with Path(path).open(encoding="utf-8") as f:
        return yaml.safe_load(f)


def main() -> dict:
    cfg = load_config(ROOT / "configs/experiment_config.yaml")
    rows = load_tasks(ROOT / "data/tasks.csv")
    graph, order = validate_tasks(rows)

    tables_dir = ROOT / "results/tables"
    figures_dir = ROOT / "results/figures"
    tables_dir.mkdir(parents=True, exist_ok=True)
    figures_dir.mkdir(parents=True, exist_ok=True)

    # 1. 阶段一结构校验与基础网络图
    draw_network(graph, figures_dir)
    validation_result = {
        "status": "PASS",
        "tasks": len(graph),
        "edges": graph.number_of_edges(),
        "start": [n for n in graph if graph.in_degree(n) == 0],
        "finish": [n for n in graph if graph.out_degree(n) == 0],
        "topological_order": order,
        "parallel_ready_groups": [list(x) for x in nx.topological_generations(graph)],
        "formal_simulation_run": True,
    }
    (tables_dir / "phase1_validation.json").write_text(
        json.dumps(validation_result, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    # 2. E1：传统 CPM 基准实验（m 主基准 + PERT 期望工期辅助基准）
    e1 = run_cpm_benchmarks(rows, graph, order)
    e1["table"].to_csv(tables_dir / "e1_cpm_tasks.csv", index=False, encoding="utf-8-sig")
    cpm_m_total = e1["m_baseline"]["total_duration"]
    cpm_pert_total = e1["pert_baseline"]["total_duration"]
    e1_summary = {
        "m_baseline": {
            "total_duration": cpm_m_total,
            "critical_tasks": e1["m_baseline"]["critical_tasks"],
            "critical_paths": e1["m_baseline"]["critical_paths"],
        },
        "pert_baseline": {
            "total_duration": cpm_pert_total,
            "critical_tasks": e1["pert_baseline"]["critical_tasks"],
            "critical_paths": e1["pert_baseline"]["critical_paths"],
        },
        "all_optimistic_duration": e1["all_optimistic_duration"],
        "all_pessimistic_duration": e1["all_pessimistic_duration"],
    }
    (tables_dir / "e1_cpm_summary.json").write_text(
        json.dumps(e1_summary, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    draw_cpm_critical_path(graph, e1["m_baseline"], e1["pert_baseline"], figures_dir)

    # 3. E2：Beta-PERT 蒙特卡洛仿真（N=50000，seed=20261214，λ=4）
    base_deadline = math.ceil(cpm_m_total)
    deadlines = [float(base_deadline + off) for off in cfg["deadline_offsets"]]
    primary_deadline = float(base_deadline + int(cfg["primary_deadline_offset"]))

    e2 = run_monte_carlo(
        rows=rows,
        order=order,
        graph=graph,
        n_sim=int(cfg["simulation_count"]),
        seed=int(cfg["seed"]),
        lam=float(cfg["beta_pert_lambda"]),
        deadlines=deadlines,
        primary_deadline=primary_deadline,
    )
    e2_sum = e2["summary"]
    e2_sum["deadline_table"].to_csv(
        tables_dir / "e2_deadlines.csv", index=False, encoding="utf-8-sig"
    )
    e2_stats_out = {k: v for k, v in e2_sum.items() if k != "deadline_table"}
    e2_stats_out["seed"] = int(cfg["seed"])
    e2_stats_out["beta_pert_lambda"] = float(cfg["beta_pert_lambda"])
    e2_stats_out["cpm_m_total"] = cpm_m_total
    e2_stats_out["cpm_pert_total"] = cpm_pert_total
    e2_stats_out["mean_minus_cpm_m"] = e2_sum["mean"] - cpm_m_total
    e2_stats_out["mean_minus_cpm_pert"] = e2_sum["mean"] - cpm_pert_total
    (tables_dir / "e2_mc_summary.json").write_text(
        json.dumps(e2_stats_out, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    # 保存 CPM vs 蒙特卡洛对照表
    cpm_vs_mc_df = pd.DataFrame(
        [
            {
                "method": "传统 CPM（最可能工期 m）",
                "mean_or_point": cpm_m_total,
                "std": 0.0,
                "P50": cpm_m_total,
                "P90": cpm_m_total,
                "on_time_prob_at_D0": 1.0 if cpm_m_total <= primary_deadline else 0.0,
                "note": f"固定单点估计；临界任务数为 {len(e1['m_baseline']['critical_tasks'])}",
            },
            {
                "method": "PERT 期望工期 CPM（E(T)）",
                "mean_or_point": cpm_pert_total,
                "std": 0.0,
                "P50": cpm_pert_total,
                "P90": cpm_pert_total,
                "on_time_prob_at_D0": 1.0 if cpm_pert_total <= primary_deadline else 0.0,
                "note": "仅沿确定性均值路径，忽略并行汇合偏倚",
            },
            {
                "method": "Beta-PERT 蒙特卡洛（N=50,000）",
                "mean_or_point": e2_sum["mean"],
                "std": e2_sum["std"],
                "P50": e2_sum["P50"],
                "P90": e2_sum["P90"],
                "on_time_prob_at_D0": e2_sum["primary_on_time_prob"],
                "note": f"动态关键路径；区间 [{e2_sum['min']:.2f}, {e2_sum['max']:.2f}] 天",
            },
        ]
    )
    cpm_vs_mc_df.to_csv(tables_dir / "e2_cpm_vs_mc.csv", index=False, encoding="utf-8-sig")

    draw_mc_distribution(e2["T"], cpm_m_total, cpm_pert_total, e2_sum, figures_dir)
    draw_deadline_probability_curve(
        e2["T"], cpm_m_total, e2_sum["deadline_table"], e2_sum["P90"], figures_dir
    )

    # 4. E3：敏感度与关键度指数分析
    e3_df = compute_sensitivity_and_criticality(
        rows=rows,
        order=order,
        durations=e2["D"],
        total_duration=e2["T"],
        total_float=e2["TF"],
    )
    e3_df.to_csv(tables_dir / "e3_sensitivity_criticality.csv", index=False, encoding="utf-8-sig")

    # 5. E4：风险管控与缓解对比实验（含独立筛选样本 20261215 与 CRN 配对）
    e4 = run_risk_control_experiment(rows, order, graph, e2, cfg)
    e4["selection"]["selection_table"].to_csv(
        tables_dir / "e4_selection_sensitivity.csv", index=False, encoding="utf-8-sig"
    )
    e4["mitigated_params"].to_csv(
        tables_dir / "e4_mitigated_tasks.csv", index=False, encoding="utf-8-sig"
    )
    e4["comparison_table"].to_csv(
        tables_dir / "e4_risk_control_comparison.csv", index=False, encoding="utf-8-sig"
    )
    e4_summary = {
        "selection_seed": int(e4["selection"]["selection_seed"]),
        "selection_n": int(e4["selection"]["selection_n"]),
        "selected_task_ids": e4["target_task_ids"],
        "formal_e3_top3_by_spearman": list(e3_df["task_id"].head(3)),
        "D0": e4["D0"],
        "D_buffer_S1": e4["D_buffer_S1"],
        "D_buffer_S2_P90_ceil": e4["D_buffer_S2_P90_ceil"],
        "paired_diff_S2_minus_S0_mean": e4["paired_diff_mean"],
        "paired_diff_S2_minus_S0_se": e4["paired_diff_se"],
        "paired_diff_S2_minus_S0_95_ci": e4["paired_diff_95_ci"],
    }
    (tables_dir / "e4_risk_control_summary.json").write_text(
        json.dumps(e4_summary, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    draw_sensitivity_and_criticality(e3_df, e4["target_task_ids"], figures_dir)
    draw_risk_control_comparison(e4, figures_dir)

    # 6. E5：模拟稳定性检验（嵌套前缀 + 独立种子 20261216 复核）
    e5_df = run_stability_experiment(
        t_formal=e2["T"],
        counts=cfg["convergence_counts"],
        primary_deadline=primary_deadline,
        rows=rows,
        order=order,
        graph=graph,
        lam=float(cfg["beta_pert_lambda"]),
        replication_seed=20261216,
    )
    e5_df.to_csv(tables_dir / "e5_stability.csv", index=False, encoding="utf-8-sig")
    draw_simulation_stability(e5_df, figures_dir)

    # 7. 记录真实运行环境与依赖版本
    env_info = {
        "python": platform.python_version(),
        "platform": platform.platform(),
        "networkx": nx.__version__,
        "matplotlib": matplotlib.__version__,
        "numpy": np.__version__,
        "scipy": scipy.__version__,
        "pandas": pd.__version__,
        "pyyaml": yaml.__version__,
    }
    (tables_dir / "environment.json").write_text(
        json.dumps(env_info, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    overview = {
        "status": "PASS",
        "e1": e1_summary,
        "e2": e2_stats_out,
        "e3_top5_spearman": e3_df[["task_id", "task_name", "spearman_rho", "pearson_r", "criticality_index"]].head(5).to_dict(orient="records"),
        "e4": e4_summary,
    }
    (tables_dir / "experiment_overview.json").write_text(
        json.dumps(overview, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    print(json.dumps(overview, ensure_ascii=False, indent=2))
    return overview


if __name__ == "__main__":
    main()
