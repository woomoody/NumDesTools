import unittest
from panel import Panel
class PanelTest(unittest.TestCase):
 def test_keys(self):
  p=Panel(4,30);p.key('s');p.key('+');self.assertEqual(p.warn,5);p.key('esc');p.key('tab');self.assertEqual(p.sort,'today');p.key('h');self.assertEqual(p.page,'history');p.key('esc');p.key('enter');self.assertEqual(p.page,'detail');self.assertFalse(p.key('q'))
 def test_limits(self):
  p=Panel(1,10);p.key('s');p.key('-');p.key('left');self.assertEqual((p.warn,p.interval),(1,10))
