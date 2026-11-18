"""Opt-in image OCR and translation. No URL fetching or credential access.

translate_image(bytes, provider, model=None) returns width, height and an ordered
list of {text, translation, bounds:{x,y,width,height}} in original image pixels.
Only recognized text, not image bytes, is sent to the existing provider.
"""
from .windows_ocr import recognize_image

MAX_IMAGE_BYTES = 8 * 1024 * 1024
MAX_LINES = 256
MAX_OCR_CHARS = 50000


def _validated_ocr(image, *, ocr=None):
    if not isinstance(image, bytes) or not 0 < len(image) <= MAX_IMAGE_BYTES:
        raise ValueError('Invalid image size')
    result = (ocr or recognize_image)(image)
    lines = result['lines']
    if (not isinstance(lines, list) or len(lines) > MAX_LINES or
            any(not isinstance(line.get('text'), str) or not line['text'].strip()
                or len(line['text']) > 1500 for line in lines) or
            sum(len(line['text']) for line in lines) > MAX_OCR_CHARS):
        raise ValueError('Invalid OCR text size')
    return result


def ocr_image(image, *, ocr=None):
    return _validated_ocr(image, ocr=ocr)


def translate_image(image, provider, model=None, *, ocr=None):
    result = _validated_ocr(image, ocr=ocr)
    lines = result['lines']
    # Validate all text before transmitting any of it.
    translated = []
    batch = []
    chars = 0

    def flush():
        if not batch:
            return
        values = provider.translate([line['text'] for line in batch], model)
        if (not isinstance(values, list) or len(values) != len(batch) or
                any(not isinstance(value, str) for value in values)):
            raise ValueError('Invalid provider translation response')
        translated.extend(dict(line, translation=value) for line, value in zip(batch, values))

    for line in lines:
        size = len(line['text'])
        if len(batch) == 8 or chars + size > 5000:
            flush()
            batch = []
            chars = 0
        batch.append(line)
        chars += size
    flush()
    return {**result, 'lines': translated}
