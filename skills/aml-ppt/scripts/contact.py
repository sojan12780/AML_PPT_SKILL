"""Contact sheets to look at all slides: python contact.py <folder with PNGs> <out prefix> [slides per sheet, default 6]
Writes <prefix>1.png, <prefix>2.png ... with two slides per row, large enough to read."""
import re, sys
from pathlib import Path
from PIL import Image
n = int(sys.argv[3]) if len(sys.argv) > 3 else 6
f = sorted((p for p in Path(sys.argv[1]).iterdir() if re.search(r'\d+\.png$', p.name, re.I)), key=lambda p: int(re.findall(r'(\d+)\.', p.name)[0]))
for k in range(0, len(f), n):
    part = f[k:k + n]
    s = Image.new('RGB', (2166, -(-len(part) // 2) * 616), 'gray')
    for i, p in enumerate(part):
        s.paste(Image.open(p).convert('RGB').resize((1080, 608)), (i % 2 * 1086, i // 2 * 616))
    s.save(f'{sys.argv[2]}{k // n + 1}.png')
print(-(-len(f) // n), 'sheets')
