import copy
from pathlib import Path
import unittest
from src.task_validation import load_tasks, validate_tasks

ROOT=Path(__file__).resolve().parents[1]

class TestTaskValidation(unittest.TestCase):
    def setUp(self):
        self.rows=load_tasks(ROOT/'data/tasks.csv')
    def row(self,tid):
        return next(r for r in self.rows if r['task_id']==tid)
    def test_valid(self):
        g,order=validate_tasks(self.rows)
        self.assertEqual(len(g),18)
        self.assertEqual(order[0],'A')
        self.assertEqual(order[-1],'R')
        self.assertTrue(all(order.index(a)<order.index(b) for a,b in g.edges))
    def test_cycle(self):
        self.row('A')['predecessors']='R'
        with self.assertRaisesRegex(ValueError,'循环依赖'): validate_tasks(self.rows)
    def test_missing(self):
        self.row('B')['predecessors']='Z'
        with self.assertRaisesRegex(ValueError,'缺失前置'): validate_tasks(self.rows)
    def test_self(self):
        self.row('B')['predecessors']='B'
        with self.assertRaisesRegex(ValueError,'自身依赖'): validate_tasks(self.rows)
    def test_duplicate(self):
        self.rows.append(copy.deepcopy(self.rows[0]))
        with self.assertRaisesRegex(ValueError,'重复任务编号'): validate_tasks(self.rows)
    def test_invalid_duration(self):
        for v in ['0','100','nan','inf','bad']:
            with self.subTest(v=v):
                self.row('A')['optimistic']=v
                with self.assertRaisesRegex(ValueError,'非法工期'): validate_tasks(self.rows)
    def test_disconnected(self):
        self.row('J')['predecessors']=''
        with self.assertRaisesRegex(ValueError,'唯一开始'): validate_tasks(self.rows)
    def test_duplicate_predecessors(self):
        self.row('B')['predecessors']='A;A'
        with self.assertRaisesRegex(ValueError,'重复前置'): validate_tasks(self.rows)
    def test_empty(self):
        with self.assertRaisesRegex(ValueError,'任务表为空'): validate_tasks([])
    def test_missing_field(self):
        self.row('A')['deliverable']=''
        with self.assertRaisesRegex(ValueError,'必填字段'): validate_tasks(self.rows)
    def test_equal_duration_allowed(self):
        self.row('A').update(optimistic='2',most_likely='2',pessimistic='2')
        validate_tasks(self.rows)

if __name__=='__main__': unittest.main()
