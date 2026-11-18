import base64
import os
import subprocess
import unittest

from local_translate.image_translate import ocr_image, translate_image


def synthetic_png():
    script = r'''Add-Type -AssemblyName System.Drawing
$b = New-Object System.Drawing.Bitmap 600,120
$g = [System.Drawing.Graphics]::FromImage($b)
$g.Clear([System.Drawing.Color]::White)
$f = New-Object System.Drawing.Font 'Arial',40,([System.Drawing.FontStyle]::Bold)
$g.DrawString('HELLO WORLD',$f,[System.Drawing.Brushes]::Black,10,15)
$s = New-Object System.IO.MemoryStream
$b.Save($s,[System.Drawing.Imaging.ImageFormat]::Png)
[Console]::Out.Write([Convert]::ToBase64String($s.ToArray()))
$g.Dispose(); $f.Dispose(); $b.Dispose(); $s.Dispose()'''
    result = subprocess.run(['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', script],
                            capture_output=True, check=True, timeout=20,
                            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    return base64.b64decode(result.stdout)


@unittest.skipUnless(os.name == 'nt', 'Windows OCR requires Windows')
class WindowsOcrIntegrationTests(unittest.TestCase):
    def test_actual_provider_with_synthetic_store_and_transport(self):
        from local_translate.provider import ChatGptProvider
        class Store:
            def load(self):
                return {'refresh_token': 'synthetic', 'access_token': 'synthetic', 'expires_at': 10000}
        class Transport:
            def list_models(self, access):
                return [{'slug': 'gpt-test', 'visibility': 'list'}]
            def translate(self, access, model, texts):
                return ['译 ' + text for text in texts]
        provider = ChatGptProvider(Store(), 'unused', transport=Transport(), now=lambda: 1)
        result = translate_image(synthetic_png(), provider, 'gpt-test')
        self.assertTrue(result['lines'][0]['translation'].startswith('译 '))

    def test_invalid_image_reports_ocr_failure(self):
        from local_translate.windows_ocr import OcrUnavailable
        with self.assertRaises(OcrUnavailable):
            translate_image(b'not an image', object())

    def test_real_windows_ocr_on_synthetic_image(self):
        class Provider:
            def translate(self, texts, model):
                return ['translated: ' + text for text in texts]
        result = translate_image(synthetic_png(), Provider())
        self.assertEqual((result['width'], result['height']), (600, 120))
        self.assertIn('HELLO WORLD', ' '.join(x['text'] for x in result['lines']).upper())
        self.assertTrue(result['lines'][0]['translation'].startswith('translated: '))
        self.assertGreater(result['lines'][0]['bounds']['width'], 0)


class ImageTranslateTests(unittest.TestCase):
    def test_ocr_only_returns_local_text_without_provider(self):
        image = b'example-image'
        result = ocr_image(image, ocr=lambda data: {
            'width': 20, 'height': 10,
            'lines': [{'text': 'HELLO', 'bounds': {'x': 1, 'y': 2, 'width': 5, 'height': 3}}],
        })
        self.assertEqual(result['lines'][0]['text'], 'HELLO')
        self.assertNotIn('translation', result['lines'][0])

    def test_batches_provider_limits_and_preserves_all_lines(self):
        class Provider:
            def __init__(self):
                self.calls = []
            def translate(self, texts, model):
                self.calls.append(texts)
                self.assert_limits(texts)
                return ['T' + s for s in texts]
            def assert_limits(self, texts):
                assert len(texts) <= 8 and sum(map(len, texts)) <= 5000
        provider = Provider()
        texts = [str(i) + 'x' * 999 for i in range(12)]
        ocr = lambda _: {'width': 2, 'height': 2, 'lines': [
            {'text': t, 'bounds': {'x': 0, 'y': 0, 'width': 1, 'height': 1}} for t in texts]}
        result = translate_image(b'x', provider, ocr=ocr)
        self.assertGreater(len(provider.calls), 1)
        self.assertEqual([line['translation'] for line in result['lines']], ['T' + t for t in texts])

    def test_blank_ocr_never_calls_provider(self):
        class Provider:
            def translate(self, *args):
                raise AssertionError('provider must not be called')
        result = translate_image(b'x', Provider(), ocr=lambda _: {'width': 1, 'height': 1, 'lines': []})
        self.assertEqual(result['lines'], [])

    def test_rejects_excessive_ocr_line_before_any_provider_call(self):
        class Provider:
            def translate(self, *args):
                raise AssertionError('must not call provider')
        with self.assertRaises(ValueError):
            translate_image(b'x', Provider(), ocr=lambda _: {'width': 1, 'height': 1,
                'lines': [{'text': 'a' * 1501, 'bounds': {}}]})

    def test_rejects_mismatched_provider_result(self):
        class Provider:
            def translate(self, *args):
                return []
        with self.assertRaises(ValueError):
            translate_image(b'x', Provider(), ocr=lambda _: {'width': 1, 'height': 1,
                'lines': [{'text': 'hello', 'bounds': {}}]})

    def test_invalid_images_are_rejected_before_ocr(self):
        for image in (b'', b'x' * (8 * 1024 * 1024 + 1), 'not bytes'):
            with self.subTest(kind=type(image).__name__, length=len(image)):
                with self.assertRaises(ValueError):
                    translate_image(image, object(), ocr=lambda _: self.fail('OCR called'))

    def test_ocr_lines_use_existing_provider_and_keep_geometry(self):
        class Provider:
            def translate(self, texts, model):
                self.call = (texts, model)
                return ['你好', '世界']

        provider = Provider()
        image = b'example-image'
        def ocr(data):
            self.assertEqual(data, image)
            return {'width': 400, 'height': 200, 'lines': [
                {'text': 'Hello', 'bounds': {'x': 10, 'y': 20, 'width': 40, 'height': 14}},
                {'text': 'World', 'bounds': {'x': 10, 'y': 40, 'width': 45, 'height': 14}},
            ]}
        result = translate_image(image, provider, model='gpt-test', ocr=ocr)
        self.assertEqual(provider.call, (['Hello', 'World'], 'gpt-test'))
        self.assertEqual(result['width'], 400)
        self.assertEqual(result['lines'][0]['translation'], '你好')
        self.assertEqual(result['lines'][1]['bounds']['y'], 40)


if __name__ == '__main__':
    unittest.main()
