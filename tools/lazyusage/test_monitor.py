import unittest
from monitor import Watch, limits

class Tests(unittest.TestCase):
    def test_levels(self):
        self.assertEqual(limits([6]*60, 10), (12,18))
        self.assertEqual(limits([],20), (20,30))
        w=Watch()
        self.assertEqual([w.tick(t,c,m,4,(20,30),0)[0] for t,c,m in [(0,0,20),(30,0,20),(60,0,20),(90,8,0),(120,0,0)]],['','提醒','','高负载','已恢复'])
    def test_duration(self):
        w=Watch()
        for t in range(0,1801,30): w.tick(t,4,0,4,(20,30),0)
        self.assertEqual(w.level,2)
        self.assertEqual(Watch().tick(0,0,0,4,(20,30),8)[0],'提醒')
