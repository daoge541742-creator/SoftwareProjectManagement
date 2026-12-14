"""E1–E5 实验算法单元测试（覆盖人工可核验小型网络、边界条件、性质不变性与可复现性）。"""
import copy
import math
from pathlib import Path
import unittest
import networkx as nx
import numpy as np

from src.cpm import compute_cpm, run_cpm_benchmarks
from src.monte_carlo import run_monte_carlo, wilson_interval
from src.pert import pert_alpha_beta, pert_expected, pert_variance, sample_beta_pert_from_uniform
from src.risk_control import build_mitigated_tasks
from src.sensitivity import compute_sensitivity_and_criticality
from src.task_validation import load_tasks, validate_tasks

ROOT = Path(__file__).resolve().parents[1]


def _make_row(tid, name, preds, a, m, b):
    return {
        "task_id": tid,
        "task_name": name,
        "wbs_category": "测试",
        "description": "测试任务",
        "predecessors": preds,
        "optimistic": str(a),
        "most_likely": str(m),
        "pessimistic": str(b),
        "estimation_basis": "测试",
        "deliverable": "测试交付",
        "risk_factors": "无",
    }


class TestExperiments(unittest.TestCase):
    def test_serial_network_cpm_exact(self):
        """串行网络 A->B->C 的 CPM 正反向计算应精确匹配手工解。"""
        rows = [
            _make_row("A", "任务A", "", 1, 2, 3),
            _make_row("B", "任务B", "A", 2, 4, 6),
            _make_row("C", "任务C", "B", 3, 3, 3),
        ]
        g, order = validate_tasks(rows)
        res = compute_cpm(g, order, {"A": 2, "B": 4, "C": 3})
        self.assertAlmostEqual(res["total_duration"], 9.0)
        self.assertEqual(res["critical_paths"], [["A", "B", "C"]])
        self.assertEqual(res["tasks"]["B"]["ES"], 2.0)
        self.assertEqual(res["tasks"]["B"]["EF"], 6.0)
        self.assertEqual(res["tasks"]["B"]["LS"], 2.0)
        self.assertEqual(res["tasks"]["B"]["LF"], 6.0)
        self.assertEqual(res["tasks"]["B"]["TF"], 0.0)

    def test_parallel_merge_and_multiple_critical_paths(self):
        """并行汇合网络：多条关键路径需全部枚举，且随机仿真均值大于确定性路径最大值（汇合偏倚）。"""
        rows = [
            _make_row("A", "起点", "", 1, 1, 1),
            _make_row("B", "分支1", "A", 2, 4, 6),
            _make_row("C", "分支2", "A", 2, 4, 6),
            _make_row("D", "汇合", "B;C", 1, 1, 1),
        ]
        g, order = validate_tasks(rows)
        e1 = run_cpm_benchmarks(rows, g, order)
        self.assertAlmostEqual(e1["m_baseline"]["total_duration"], 6.0)
        self.assertEqual(
            e1["m_baseline"]["critical_paths"],
            [["A", "B", "D"], ["A", "C", "D"]],
        )
        mc = run_monte_carlo(rows, order, g, n_sim=20000, seed=12345)
        # E[1 + max(B, C) + 1] > 1 + 4 + 1 = 6.0
        self.assertGreater(mc["summary"]["mean"], 6.3)

    def test_critical_path_switching(self):
        """对称/近对称并行分支下，两条分支在模拟中应发生关键路径切换，CI 均处于 (0, 1)。"""
        rows = [
            _make_row("S", "开始", "", 1, 1, 1),
            _make_row("P1", "路径1", "S", 2, 5, 9),
            _make_row("P2", "路径2", "S", 2, 5, 9),
            _make_row("E", "结束", "P1;P2", 1, 1, 1),
        ]
        g, order = validate_tasks(rows)
        mc = run_monte_carlo(rows, order, g, n_sim=10000, seed=99)
        sens = compute_sensitivity_and_criticality(rows, order, mc["D"], mc["T"], mc["TF"])
        ci_map = dict(zip(sens["task_id"], sens["criticality_index"]))
        self.assertAlmostEqual(ci_map["S"], 1.0)
        self.assertAlmostEqual(ci_map["E"], 1.0)
        self.assertTrue(0.35 < ci_map["P1"] < 0.65)
        self.assertTrue(0.35 < ci_map["P2"] < 0.65)
        # 连续型分布下几乎不出现严格平局，两条并行分支 CI 之和接近 1
        self.assertAlmostEqual(ci_map["P1"] + ci_map["P2"], 1.0, places=2)

    def test_deterministic_task_no_zero_division(self):
        """a=m=b 的确定性任务不得出现除零，采样恒定且相关系数记为 NaN。"""
        alpha, beta_p = pert_alpha_beta(3.0, 3.0, 3.0)
        self.assertIsNone(alpha)
        self.assertIsNone(beta_p)
        u = np.array([[0.1, 0.5], [0.9, 0.2]])
        d = sample_beta_pert_from_uniform(
            u, np.array([3.0, 1.0]), np.array([3.0, 2.0]), np.array([3.0, 4.0])
        )
        self.assertTrue(np.all(d[:, 0] == 3.0))
        self.assertTrue(np.all((d[:, 1] >= 1.0) & (d[:, 1] <= 4.0)))

        rows = [
            _make_row("A", "固定任务", "", 3, 3, 3),
            _make_row("B", "随机任务", "A", 1, 2, 4),
        ]
        g, order = validate_tasks(rows)
        mc = run_monte_carlo(rows, order, g, n_sim=1000, seed=7)
        sens = compute_sensitivity_and_criticality(rows, order, mc["D"], mc["T"], mc["TF"])
        row_a = sens[sens["task_id"] == "A"].iloc[0]
        self.assertTrue(math.isnan(row_a["spearman_rho"]))
        self.assertTrue(math.isnan(row_a["pearson_r"]))
        self.assertAlmostEqual(row_a["criticality_index"], 1.0)

    def test_beta_pert_sample_mean_matches_theory(self):
        """大样本 Beta-PERT 采样均值应接近理论期望 (a+4m+b)/6（按 4 倍标准误检验）。"""
        a, m, b = 2.0, 4.0, 9.0
        n = 40000
        rng = np.random.default_rng(2026)
        u = rng.random((n, 1))
        d = sample_beta_pert_from_uniform(u, np.array([a]), np.array([m]), np.array([b]))[:, 0]
        theo_mean = pert_expected(a, m, b)
        theo_se = math.sqrt(pert_variance(a, m, b) / n)
        self.assertLess(abs(float(np.mean(d)) - theo_mean), 4.0 * theo_se)

    def test_real_case_invariants_and_reproducibility(self):
        """核验本案例真实数据下的边界、单调性、行序无关性与随机种子可复现性。"""
        rows = load_tasks(ROOT / "data/tasks.csv")
        g, order = validate_tasks(rows)
        e1 = run_cpm_benchmarks(rows, g, order)
        low_bound = e1["all_optimistic_duration"]
        high_bound = e1["all_pessimistic_duration"]

        # 1. 行顺序打乱不影响 CPM 与拓扑序结果
        reversed_rows = list(reversed(copy.deepcopy(rows)))
        g2, order2 = validate_tasks(reversed_rows)
        self.assertEqual(order, order2)
        e1_rev = run_cpm_benchmarks(reversed_rows, g2, order2)
        self.assertAlmostEqual(
            e1["m_baseline"]["total_duration"], e1_rev["m_baseline"]["total_duration"]
        )

        # 2. 随机种子可复现性与边界检查
        mc1 = run_monte_carlo(rows, order, g, n_sim=2000, seed=20261214)
        mc2 = run_monte_carlo(rows, order, g, n_sim=2000, seed=20261214)
        np.testing.assert_allclose(mc1["T"], mc2["T"], rtol=0, atol=0)
        self.assertTrue(np.all(mc1["T"] >= low_bound - 1e-8))
        self.assertTrue(np.all(mc1["T"] <= high_bound + 1e-8))

        # 3. 截止工期单调性
        deadlines = [28.0, 32.0, 36.0, 40.0, 45.0]
        probs = [float(np.mean(mc1["T"] <= d)) for d in deadlines]
        self.assertTrue(all(probs[i] <= probs[i + 1] for i in range(len(probs) - 1)))

        # 4. 风险缓解构造不改动原始数据
        orig_snapshot = copy.deepcopy(rows)
        mit = build_mitigated_tasks(rows, ["F", "P", "M"], uncertainty_scale=0.5)
        self.assertEqual(rows, orig_snapshot)
        f_orig = next(r for r in rows if r["task_id"] == "F")
        f_mit = next(r for r in mit if r["task_id"] == "F")
        self.assertEqual(float(f_orig["most_likely"]), float(f_mit["most_likely"]))
        self.assertGreater(float(f_mit["optimistic"]), float(f_orig["optimistic"]))
        self.assertLess(float(f_mit["pessimistic"]), float(f_orig["pessimistic"]))

        # 5. Wilson 置信区间合法性
        p, lo, hi = wilson_interval(85, 100)
        self.assertTrue(0.0 <= lo <= p <= hi <= 1.0)


if __name__ == "__main__":
    unittest.main()
