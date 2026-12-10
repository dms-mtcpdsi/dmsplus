"""Buat ikon launcher Android dari icons/icon-512.png.
Pemakaian: python3 make_icons.py <folder res Android> <ikon.png>"""
import os, sys
from PIL import Image, ImageDraw

res, src = sys.argv[1], sys.argv[2]
im = Image.open(src).convert('RGBA')
# density: (ukuran ikon biasa, ukuran kanvas adaptive)
D = {'mdpi': (48, 108), 'hdpi': (72, 162), 'xhdpi': (96, 216), 'xxhdpi': (144, 324), 'xxxhdpi': (192, 432)}
for name, (legacy, adaptive) in D.items():
    d = os.path.join(res, 'mipmap-' + name)
    os.makedirs(d, exist_ok=True)
    sq = im.resize((legacy, legacy), Image.LANCZOS)
    sq.save(os.path.join(d, 'ic_launcher.png'))
    mask = Image.new('L', (legacy * 4, legacy * 4), 0)
    ImageDraw.Draw(mask).ellipse((0, 0, legacy * 4 - 1, legacy * 4 - 1), fill=255)
    mask = mask.resize((legacy, legacy), Image.LANCZOS)
    rd = Image.new('RGBA', (legacy, legacy), (255, 255, 255, 0)); rd.paste(sq, (0, 0), mask)
    rd.save(os.path.join(d, 'ic_launcher_round.png'))
    inner = int(adaptive * 0.66)
    fg = Image.new('RGBA', (adaptive, adaptive), (255, 255, 255, 0))
    fg.paste(im.resize((inner, inner), Image.LANCZOS), ((adaptive - inner) // 2, (adaptive - inner) // 2))
    fg.save(os.path.join(d, 'ic_launcher_foreground.png'))
print('ikon dibuat di', res)
