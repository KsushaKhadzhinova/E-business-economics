"""Сравнить числовые константы книг с версией до перевода в USD и показать всё, что было поделено на курс."""
import io, subprocess, sys, warnings, collections
from pathlib import Path
import openpyxl

warnings.filterwarnings('ignore')
BASE = '2abde04'          # последний коммит до перевода в USD
RATE = 2.9943
repo = Path(__file__).resolve().parent.parent
sys.stdout.reconfigure(encoding='utf-8')
files = subprocess.run(['git', '-C', str(repo), '-c', 'core.quotepath=off', 'ls-files', 'работы/*.xlsx'],
                       capture_output=True, encoding='utf-8').stdout.split('\n')
for rel in filter(None, files):
    old = subprocess.run(['git', '-C', str(repo), 'show', f'{BASE}:{rel}'], capture_output=True)
    if old.returncode:
        continue
    a = openpyxl.load_workbook(io.BytesIO(old.stdout))
    b = openpyxl.load_workbook(repo / rel)
    groups = collections.OrderedDict()
    for ws in a.worksheets:
        if ws.title not in b.sheetnames:
            continue
        w = b[ws.title]
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, (int, float)) or isinstance(v, bool) or v == 0:
                    continue
                n = w[c.coordinate].value
                if isinstance(n, (int, float)) and abs(n - v / RATE) < 1e-6 * max(1, abs(v)):
                    label = ' | '.join(str(ws.cell(c.row, i).value) for i in (1, 2, 3) if ws.cell(c.row, i).value is not None)
                    groups.setdefault((ws.title, c.row), [label, []])[1].append((c.column_letter, v))
    print(f'=== {Path(rel).name[:40]}: строк с пересчётом {len(groups)}')
    mode = sys.argv[1] if len(sys.argv) > 1 else ''
    for (sheet, r), (label, cells) in groups.items():
        if mode and mode not in Path(rel).name:
            continue
        print(f'   {sheet} r{r} [{label[:70]}] {len(cells)} яч.: {cells[0][0]}={cells[0][1]} … {cells[-1][0]}={cells[-1][1]}')
