import unittest
from monitor import RedGate

class QuietTests(unittest.TestCase):
    def test_sustained(self):
        gate=RedGate()
        seq=[(0,1),(30,2),(60,1),(90,2),(120,2),(4000,2),(4030,0),(4060,2),(4090,2)]
        self.assertEqual([t for t,s in seq if gate.notify(t,s)], [120,4090])

    def test_backoff(self):
        gate=RedGate()
        for t in [0,120,240,900,1800,2700,6300]:
            self.assertFalse(gate.notify(t,0))
            self.assertFalse(gate.notify(t+30,2))
            self.assertEqual(gate.notify(t+60,2),t in (0,900,2700,6300))
