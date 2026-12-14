"""阶段一：读取并校验任务表；不执行工期仿真。"""
import csv
import math
from pathlib import Path
import networkx as nx

REQUIRED = ('task_id','task_name','wbs_category','description','predecessors',
            'optimistic','most_likely','pessimistic','estimation_basis','deliverable','risk_factors')


def load_tasks(path):
    with Path(path).open(encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        if not set(REQUIRED).issubset(reader.fieldnames or []):
            raise ValueError('任务表缺少必要字段')
        return list(reader)


def validate_tasks(rows):
    """返回通过检查的 DAG 及拓扑序；业务合理性仍需人工评审。"""
    if not rows:
        raise ValueError('任务表为空')
    graph = nx.DiGraph()
    for row in rows:
        if any(not str(row.get(k) or '').strip() for k in REQUIRED if k != 'predecessors'):
            raise ValueError('存在缺失或空白必填字段')
        tid = row['task_id'].strip()
        if tid in graph:
            raise ValueError('重复任务编号: '+tid)
        try:
            a,m,b = (float(row[k]) for k in ('optimistic','most_likely','pessimistic'))
        except (TypeError, ValueError) as exc:
            raise ValueError('非法工期: '+tid) from exc
        if not all(math.isfinite(x) for x in (a,m,b)) or not 0<a<=m<=b:
            raise ValueError('非法工期: '+tid)
        graph.add_node(tid, name=row['task_name'])
    for row in rows:
        tid = row['task_id'].strip()
        preds = [x.strip() for x in (row.get('predecessors') or '').split(';') if x.strip()]
        if len(set(preds)) != len(preds):
            raise ValueError('重复前置任务: '+tid)
        for pred in preds:
            if pred == tid:
                raise ValueError('自身依赖: '+tid)
            if pred not in graph:
                raise ValueError('缺失前置任务: '+pred)
            graph.add_edge(pred,tid)
    if not nx.is_directed_acyclic_graph(graph):
        raise ValueError('循环依赖')
    starts = [n for n in graph if graph.in_degree(n)==0]
    ends = [n for n in graph if graph.out_degree(n)==0]
    # 本案例明确采用单一开始和验收任务，禁止脱离交付网络的孤立工作包。
    if len(starts)!=1 or len(ends)!=1:
        raise ValueError('本案例要求唯一开始及唯一交付终点')
    if nx.descendants(graph,starts[0]) | {starts[0]} != set(graph) or nx.ancestors(graph,ends[0]) | {ends[0]} != set(graph):
        raise ValueError('存在未纳入交付流程的任务')
    return graph, list(nx.lexicographical_topological_sort(graph))
