import unittest
from alarm import Alarm

class AlertTests(unittest.TestCase):
    def test_edges(self):
        a = Alarm()
        self.assertEqual([a.sample(n, 0, 4) for n in [3,4,5,2,4]], ['', '活跃子代理', '', '已恢复', '活跃子代理'])

    def test_sustained(self):
        a = Alarm()
        self.assertEqual([a.sample(0, n, 4) for n in [20,19,20,21,22,0]], ['', '', '', '消息密集', '', '已恢复'])
