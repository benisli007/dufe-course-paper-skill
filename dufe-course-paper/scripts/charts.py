"""Draw a simple single-series chart at the size used by paper.py."""
from io import BytesIO
from paths import chart_font
import math
import os

from PIL import Image, ImageDraw, ImageFont


def plot(spec):
    kind, labels, numbers = spec['type'], spec['labels'], spec['values']
    if kind not in ('bar', 'line') or not 2 <= len(labels) == len(numbers) <= 12:
        raise ValueError('bar / line 需要 2–12 个数和数量相同的横轴标签')
    if not all(isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v) for v in numbers):
        raise ValueError('图表必须使用有限数值；缺失值不能用零代替')
    file = chart_font()
    if not file:
        raise ValueError('请设置 DUFE_FONT 为可用中文宋体字体文件，或改用项目内已核验图片')
    scale = 5
    font = ImageFont.truetype(file, round(10.5 * scale), index=int(os.environ.get('DUFE_FONT_INDEX', 0)))
    img = Image.new('RGB', (480*scale, 210*scale), 'white')
    draw = ImageDraw.Draw(img)
    ink, grid, navy, rust = '#203243', '#ccd5dc', '#18536e', '#a5452b'

    def point(x, y):
        return (round(scale*x), round(scale*y))

    def label(x, y, s, anchor='mm'):
        draw.text(point(x, y), str(s), font=font, anchor=anchor, fill=ink)

    places = int(spec.get('decimals', 1))
    if not 0 <= places <= 6:
        raise ValueError('请设置 0–6 位展示小数')
    values = [f'{v:.{places}f}' for v in numbers]
    width = 456 / len(labels)
    if any(font.getlength(str(s)) > (width-4)*scale for s in [*labels, *values]):
        raise ValueError('图标签太长；请缩短标签、换单位或拆图')
    label(12, 11, '单位：' + spec['unit'], 'lm')
    lo, hi = min(0, min(numbers)), max(0, max(numbers))
    if lo == hi:
        hi = 1
    def y(v):
        return 164 - 118*(v-lo)/(hi-lo)
    points = [(12+(i+.5)*width, y(v)) for i, v in enumerate(numbers)]
    draw.line([point(12, y(0)), point(468, y(0))], fill=ink, width=4)
    if kind == 'line':
        draw.line([point(*p) for p in points], fill=navy, width=8)
    for i, ((x, z), v) in enumerate(zip(points, numbers)):
        color = navy if v >= 0 else rust
        if kind == 'bar':
            half = min(25, width*.27)
            draw.rectangle([point(x-half, min(y(0), z)), point(x+half, max(y(0), z))], fill=color)
        else:
            draw.ellipse([point(x-3, z-3), point(x+3, z+3)], fill=color, outline='white', width=3)
        label(x, z-11 if v >= 0 else z+11, values[i])
        label(x, 197, labels[i])
    draw.line([point(12, 184), point(468, 184)], fill=grid, width=2)
    buf = BytesIO()
    img.save(buf, format='PNG', dpi=(360, 360))
    buf.seek(0)
    return buf
