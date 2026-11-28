# Листы миниатюр: склеивает PNG (страницы, слайды, картинки) в листы по N штук,
# чтобы проверять вёрстку одним взглядом, а не открывать каждую картинку отдельно.
# Использование: python -I -X utf8 sheet.py <папка PNG> <папка листов> [в_листе=12] [колонок=4] [ширина=1560]
# Выводит пути созданных листов. Подпись на миниатюре — имя файла без расширения.
import sys, os, re, site
# С флагом -I пользовательские пакеты (там стоит Pillow) не видны — добавляем их явно
sys.path.append(site.getusersitepackages())
from PIL import Image, ImageDraw, ImageFont

src, out = sys.argv[1], sys.argv[2]
per = int(sys.argv[3]) if len(sys.argv) > 3 else 12
cols = int(sys.argv[4]) if len(sys.argv) > 4 else 4
# 1560 — чуть меньше предела, до которого Claude уменьшает картинки, поэтому детали не теряются
width = int(sys.argv[5]) if len(sys.argv) > 5 else 1560

# Естественная сортировка: slide-2 раньше slide-10
def key(name):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r'(\d+)', name)]

files = sorted((f for f in os.listdir(src) if f.lower().endswith('.png')), key=key)
if not files:
    sys.exit('Нет PNG в ' + src)
os.makedirs(out, exist_ok=True)

gap, label_h = 8, 26
cell_w = (width - gap * (cols + 1)) // cols
try:
    font = ImageFont.truetype('arial.ttf', 18)
except OSError:
    font = ImageFont.load_default()

for n in range(0, len(files), per):
    chunk = files[n:n + per]
    thumbs = []
    for f in chunk:
        im = Image.open(os.path.join(src, f)).convert('RGB')
        im.thumbnail((cell_w, cell_w * 2))
        thumbs.append((os.path.splitext(f)[0], im))
    cell_h = max(im.height for _, im in thumbs) + label_h
    rows = (len(thumbs) + cols - 1) // cols
    sheet = Image.new('RGB', (width, rows * (cell_h + gap) + gap), 'white')
    d = ImageDraw.Draw(sheet)
    for i, (name, im) in enumerate(thumbs):
        x = gap + (i % cols) * (cell_w + gap)
        y = gap + (i // cols) * (cell_h + gap)
        d.text((x, y + 2), name, fill='black', font=font)
        sheet.paste(im, (x, y + label_h))
        # Рамка, чтобы были видны белые поля слайда
        d.rectangle([x - 1, y + label_h - 1, x + im.width, y + label_h + im.height], outline='#999999')
    path = os.path.join(out, 'sheet_%02d.png' % (n // per + 1))
    sheet.save(path, optimize=True)
    print(path)
