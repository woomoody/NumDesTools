import unittest
from badge import render

class BadgeTests(unittest.TestCase):
    def test_pixels(self):
        for n in (0, 4, 42, 105, None):
            im=render(n,0,24)
            self.assertEqual(im.size,(24,24))
            self.assertGreater(im.getchannel('R').getextrema()[1],245)
        im=render(42,0,28)
        self.assertEqual(im.getbbox(),(1,1,27,27))
        for n in (11,27,42,83,88):
            im=render(n,1,28)
            self.assertEqual(im.getpixel((1,1)),(255,128,64,255))
            mask=im.getchannel('B').point(lambda v:255 if v>165 else 0)
            self.assertIsNone(mask.crop((12,0,16,28)).getbbox())
            for x in (4,16):
                box=mask.crop((x,0,x+8,28)).getbbox()
                self.assertEqual((box[1],box[3]),(5,19))
        from badge import shade
        self.assertEqual([shade(n,(20,30)) for n in [30,29,20,19,0]],[2,1,1,0,0])
