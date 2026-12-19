import ctypes
import io
from PIL import Image, ImageDraw, ImageFont


def shade(value, lines):
    return int(value >= lines[0]) + int(value >= lines[1])


def render(value, level, size):
    color = '#656565' if value is None else ('#00863e','#ff8040','#c92e33')[level]
    label = '?' if value is None else str(value) if value < 100 else '99+'
    image = Image.new('RGBA',(size,size))
    image.paste(color,(1,1,size-1,size-1))
    font = ImageFont.truetype('consolab.ttf',size*3)
    width = round(size*(7 if len(label)==3 else 8)/28)
    step = round(size*(9 if len(label)==3 else 12)/28)
    left = (size-width-step*(len(label)-1))//2
    for i, char in enumerate(label):
        mask = Image.new('L',(size*3,size*4))
        ImageDraw.Draw(mask).text((0,0),char,font=font,fill=255)
        height = width if char=='+' else round(size*.5)
        mask = mask.crop(mask.getbbox()).resize((width,height),Image.Resampling.LANCZOS)
        x,y=left+i*step,round(size*12/28)-height//2
        image.paste('white',(x,y,x+width,y+height),mask)
    return image


def icon(value, level):
    data = io.BytesIO()
    render(value,level,28).save(data,format='PNG')
    create = ctypes.windll.user32.CreateIconFromResourceEx
    create.restype = ctypes.c_void_p
    handle = create(data.getvalue(),data.tell(),1,0x30000,28,28,0)
    if not handle:
        raise ctypes.WinError()
    return handle
