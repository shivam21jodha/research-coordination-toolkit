"""Open PPIE_tracker_SAMPLE.xlsx in Excel itself, recalculate, and check every Summary formula equals the pandas value."""
import json, os, subprocess

HERE = os.path.dirname(os.path.abspath(__file__))
RES, FIG = os.path.join(HERE, 'results'), os.path.join(HERE, 'figures')
os.makedirs(RES, exist_ok=True); os.makedirs(FIG, exist_ok=True)
xl = os.path.join(RES, 'PPIE_tracker_SAMPLE.xlsx')
ps = f"""
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false
$w = $x.Workbooks.Open('{xl}'); $x.CalculateFull()
$s = $w.Worksheets.Item('Summary')
for ($i = 2; $i -le 17; $i++) {{ $s.Cells.Item($i,1).Text + '|' + $s.Cells.Item($i,2).Value2 }}
$w.Close($false); $x.Quit()
"""
r = subprocess.run(['powershell', '-NoProfile', '-Command', ps], capture_output=True, text=True)
got = dict(line.split('|', 1) for line in r.stdout.strip().splitlines() if '|' in line)
want = json.load(open(os.path.join(RES, 'tracker_summary.json')))['summary']
bad = 0
for k, v in want.items():
    ok = abs(float(got.get(k, 'nan')) - float(v)) < 1e-9
    bad += not ok
    print(('OK  ' if ok else 'DIFF'), f'{k:48s} pandas {v}  Excel {got.get(k)}')
print('ALL MATCH' if not bad else f'{bad} MISMATCHES', r.stderr.strip()[:300])
