"""E1：通用关键路径法（CPM）计算模块。"""
from typing import Dict, Iterable, List, Mapping, Tuple
import networkx as nx
import pandas as pd


def compute_cpm(
    graph: nx.DiGraph,
    order: List[str],
    durations: Mapping[str, float],
    tol: float = 1e-8,
) -> Dict[str, object]:
    """基于拓扑序执行 CPM 正向/反向递推，返回工期参数及全部关键路径。"""
    es: Dict[str, float] = {}
    ef: Dict[str, float] = {}
    for tid in order:
        preds = list(graph.predecessors(tid))
        es[tid] = max((ef[p] for p in preds), default=0.0)
        ef[tid] = es[tid] + float(durations[tid])

    total_duration = max(ef.values()) if ef else 0.0

    ls: Dict[str, float] = {}
    lf: Dict[str, float] = {}
    for tid in reversed(order):
        succs = list(graph.successors(tid))
        lf[tid] = min((ls[s] for s in succs), default=total_duration)
        ls[tid] = lf[tid] - float(durations[tid])

    tf: Dict[str, float] = {tid: ls[tid] - es[tid] for tid in order}
    if any(val < -tol for val in tf.values()):
        raise ValueError("CPM 计算出现负总时差，请检查依赖或数值精度")

    critical_set = {tid for tid, val in tf.items() if abs(val) <= tol}

    # 仅保留节点均关键且边处于紧约束（EF_u == ES_v）的关键子图来枚举全部关键路径
    crit_graph = nx.DiGraph()
    for tid in critical_set:
        crit_graph.add_node(tid)
    for u, v in graph.edges():
        if u in critical_set and v in critical_set and abs(es[v] - ef[u]) <= tol:
            crit_graph.add_edge(u, v)

    starts = [n for n in order if graph.in_degree(n) == 0 and n in critical_set]
    ends = [n for n in order if graph.out_degree(n) == 0 and n in critical_set]
    critical_paths: List[List[str]] = []
    for s in starts:
        for e in ends:
            if s == e:
                critical_paths.append([s])
            elif nx.has_path(crit_graph, s, e):
                for path in nx.all_simple_paths(crit_graph, s, e):
                    critical_paths.append(list(path))

    # 排序保证输出确定性
    critical_paths.sort()
    critical_tasks = [tid for tid in order if tid in critical_set]

    records = {}
    for tid in order:
        records[tid] = {
            "task_id": tid,
            "duration": float(durations[tid]),
            "ES": es[tid],
            "EF": ef[tid],
            "LS": ls[tid],
            "LF": lf[tid],
            "TF": 0.0 if abs(tf[tid]) <= tol else tf[tid],
            "is_critical": tid in critical_set,
        }

    return {
        "total_duration": float(total_duration),
        "tasks": records,
        "critical_tasks": critical_tasks,
        "critical_paths": critical_paths,
        "critical_edges": list(crit_graph.edges()),
    }


def run_cpm_benchmarks(
    rows: Iterable[Mapping[str, str]],
    graph: nx.DiGraph,
    order: List[str],
    tol: float = 1e-8,
) -> Dict[str, object]:
    """分别以最可能工期 m（主基准）和 PERT 期望工期（辅助基准）运行 E1 CPM。"""
    row_map = {r["task_id"].strip(): r for r in rows}

    dur_m = {tid: float(row_map[tid]["most_likely"]) for tid in order}
    dur_pert = {
        tid: (
            float(row_map[tid]["optimistic"])
            + 4.0 * float(row_map[tid]["most_likely"])
            + float(row_map[tid]["pessimistic"])
        )
        / 6.0
        for tid in order
    }
    dur_a = {tid: float(row_map[tid]["optimistic"]) for tid in order}
    dur_b = {tid: float(row_map[tid]["pessimistic"]) for tid in order}

    res_m = compute_cpm(graph, order, dur_m, tol=tol)
    res_pert = compute_cpm(graph, order, dur_pert, tol=tol)
    res_a = compute_cpm(graph, order, dur_a, tol=tol)
    res_b = compute_cpm(graph, order, dur_b, tol=tol)

    table_rows = []
    for tid in order:
        rm = res_m["tasks"][tid]
        rp = res_pert["tasks"][tid]
        table_rows.append(
            {
                "task_id": tid,
                "task_name": row_map[tid]["task_name"],
                "wbs_category": row_map[tid]["wbs_category"],
                "a": dur_a[tid],
                "m": dur_m[tid],
                "b": dur_b[tid],
                "pert_mean": dur_pert[tid],
                "ES_m": rm["ES"],
                "EF_m": rm["EF"],
                "LS_m": rm["LS"],
                "LF_m": rm["LF"],
                "TF_m": rm["TF"],
                "is_critical_m": rm["is_critical"],
                "ES_pert": rp["ES"],
                "EF_pert": rp["EF"],
                "LS_pert": rp["LS"],
                "LF_pert": rp["LF"],
                "TF_pert": rp["TF"],
                "is_critical_pert": rp["is_critical"],
            }
        )

    df = pd.DataFrame(table_rows)
    return {
        "m_baseline": res_m,
        "pert_baseline": res_pert,
        "all_optimistic_duration": res_a["total_duration"],
        "all_pessimistic_duration": res_b["total_duration"],
        "table": df,
    }
