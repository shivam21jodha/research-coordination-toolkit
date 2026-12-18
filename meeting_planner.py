"""Cross-time-zone meeting planner that shares the inconvenient hours fairly.

MADE-UP CASE: a monthly 60-minute research call in 2027 (third Wednesday of each month, UTC date) for a group in
Singapore, Oxford, New York and San Francisco. No hour suits all four, so someone always stretches.
Each 30-minute start time is scored by every person's local hour:
  0 = 09:00-18:00, 1 = 07:00-09:00 or 18:00-22:00 (stretch), 4 = 22:00-24:00 or 06:00-07:00 (late), and
  00:00-06:00 is never offered.
Fixed plan: the same slot every month, 23:00 Singapore time (the cheapest slot in January).
Rotation plan: each month, pick the slot that keeps the most-burdened person's running total lowest (ties: lowest
total cost, then earliest).
Real time-zone rules (Python zoneinfo), so daylight saving is handled: in 2027 the US changes clocks on 14 Mar and
7 Nov, the UK on 28 Mar and 31 Oct, Singapore never.
Writes meetings.json, meetings.ics (calendar file, rotation plan) and fig_meetings.png.
"""
import datetime as dt, json, os
from zoneinfo import ZoneInfo
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

HERE = os.path.dirname(os.path.abspath(__file__))
RES, FIG = os.path.join(HERE, 'results'), os.path.join(HERE, 'figures')
os.makedirs(RES, exist_ok=True); os.makedirs(FIG, exist_ok=True)
PEOPLE = [('Singapore', 'Asia/Singapore'), ('Oxford', 'Europe/London'),
          ('New York', 'America/New_York'), ('San Francisco', 'America/Los_Angeles')]
UTC = ZoneInfo('UTC')
NIGHT = None


def penalty(h):
    if 9 <= h < 18: return 0
    if 7 <= h < 9 or 18 <= h < 22: return 1
    if 22 <= h < 24 or 6 <= h < 7: return 4
    return NIGHT          # 00:00-06:00


def local_hour(t, tz):
    loc = t.astimezone(ZoneInfo(tz))
    return loc.hour + loc.minute / 60


def slot_cost(start):
    """Cost per person for a 60-minute call: the worse of its two half hours. None if anyone is in 00:00-06:00."""
    out = {}
    for name, tz in PEOPLE:
        ps = [penalty(local_hour(start + dt.timedelta(minutes=m), tz)) for m in (0, 30)]
        if NIGHT in ps:
            return None
        out[name] = max(ps)
    return out


def third_wednesday(year, month):
    d = dt.date(year, month, 15)
    while d.weekday() != 2:
        d += dt.timedelta(days=1)
    return d


def options(day):
    base = dt.datetime(day.year, day.month, day.day, tzinfo=UTC)
    slots = [base + dt.timedelta(minutes=30 * k) for k in range(48)]
    return [(s, c) for s in slots if (c := slot_cost(s)) is not None]


def plan(rotate=True):
    burden = {n: 0 for n, _ in PEOPLE}
    rows = []
    for m in range(1, 13):
        day = third_wednesday(2027, m)
        opts = options(day)
        assert opts, f'no workable slot on {day}'
        if rotate:
            start, cost = min(opts, key=lambda o: (max(burden[n] + o[1][n] for n in burden), sum(o[1].values()), o[0]))
        else:
            start = dt.datetime(day.year, day.month, day.day, 23, 0, tzinfo=ZoneInfo('Asia/Singapore')).astimezone(UTC)
            cost = slot_cost(start)
            assert cost is not None
        for n in burden:
            burden[n] += cost[n]
        rows.append(dict(month=day.strftime('%b'), date=day.isoformat(), start_utc=start.isoformat(),
                         local={n: start.astimezone(ZoneInfo(tz)).strftime('%a %H:%M') for n, tz in PEOPLE},
                         cost=cost, workable_slots=len(opts)))
    return rows, burden


rot_rows, rot_burden = plan(True)
fix_rows, fix_burden = plan(False)

# the January cheapest slot really is 23:00 Singapore (so the fixed plan is a fair comparison)
jan = options(third_wednesday(2027, 1))
cheapest = min(jan, key=lambda o: (sum(o[1].values()), o[0]))
assert cheapest[0].astimezone(ZoneInfo('Asia/Singapore')).hour == 23, cheapest

# daylight-saving check: days in 2027 when the Oxford-New York gap is 4 hours instead of 5
def gap(d):
    t = dt.datetime(d.year, d.month, d.day, 12, tzinfo=UTC)
    return t.astimezone(ZoneInfo('Europe/London')).utcoffset() - t.astimezone(ZoneInfo('America/New_York')).utcoffset()


days = [dt.date(2027, 1, 1) + dt.timedelta(days=i) for i in range(365)]
odd = [d for d in days if gap(d) != dt.timedelta(hours=5)]
spans, cur = [], [odd[0], odd[0]]
for d in odd[1:]:
    if (d - cur[1]).days == 1: cur[1] = d
    else: spans.append(cur); cur = [d, d]
spans.append(cur)
mar = next(r for r in rot_rows if r['month'] == 'Mar')
assert dt.date.fromisoformat(mar['date']) in odd     # the March call falls in the 4-hour weeks

late = lambda rows: {n: sum(1 for r in rows if r['cost'][n] >= 4) for n, _ in PEOPLE}
out = dict(rotation=rot_rows, fixed=fix_rows, rotation_points=rot_burden, fixed_points=fix_burden,
           rotation_late=late(rot_rows), fixed_late=late(fix_rows),
           dst_gap_4h_spans=[[a.isoformat(), b.isoformat()] for a, b in spans], dst_gap_4h_days=len(odd),
           workable_slots_per_day=sorted({r['workable_slots'] for r in rot_rows}))
json.dump(out, open(os.path.join(RES, 'meetings.json'), 'w'), indent=1)

# calendar file (rotation plan) that imports into Outlook or Google Calendar
ics = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//made-up example//meeting planner//EN']
for i, r in enumerate(rot_rows):
    st = dt.datetime.fromisoformat(r['start_utc'])
    f = '%Y%m%dT%H%M%SZ'
    ics += ['BEGIN:VEVENT', f'UID:collab-call-{i + 1}@example.invalid', f'DTSTAMP:{st.strftime(f)}',
            f'DTSTART:{st.strftime(f)}', f'DTEND:{(st + dt.timedelta(hours=1)).strftime(f)}',
            'SUMMARY:Collaborator call (made-up example)', 'END:VEVENT']
ics.append('END:VCALENDAR')
with open(os.path.join(RES, 'meetings.ics'), 'w', newline='') as fh:
    fh.write('\r\n'.join(ics) + '\r\n')

# figure: late calls (22:00-07:00 local) per site, fixed slot vs rotation
names = [n for n, _ in PEOPLE]
plt.rcParams.update({'font.family': 'Arial', 'font.size': 9})
fig, ax = plt.subplots(figsize=(4.4, 2.15), dpi=220)
for off, key, col, lab in [(-0.19, 'fixed_late', '#257de0', 'Fixed slot (23:00 Singapore)'),
                           (0.19, 'rotation_late', '#f47230', 'Rotation')]:
    vals = [out[key][n] for n in names]
    ax.barh([i + off for i in range(len(names))], vals, height=0.36, color=col, label=lab, edgecolor='white')
    for i, v in enumerate(vals):
        ax.text(v + 0.2, i + off, str(v), va='center', fontsize=7.5, color='#1f1f1f')
ax.set_yticks(range(len(names)), names, color='#1f1f1f')
ax.invert_yaxis()
ax.set_xlim(0, 13.5); ax.set_xticks(range(0, 13, 2))
ax.set_xlabel('Calls in 2027 between 22:00 and 07:00 local time (of 12)', color='#6b6b6b', fontsize=8)
ax.xaxis.grid(True, color='#e6e6e6', lw=0.7); ax.set_axisbelow(True)
for sp in ('top', 'right', 'left'): ax.spines[sp].set_visible(False)
ax.spines['bottom'].set_color('#bdbdbd')
ax.tick_params(colors='#6b6b6b', length=0)
ax.legend(fontsize=7, frameon=False, loc='center right')
ax.set_title('Made-up group, monthly call', fontsize=8, color='#6b6b6b', loc='left')
fig.tight_layout(); fig.savefig(os.path.join(FIG, 'fig_meetings.png'))

for r in rot_rows:
    print(r['month'], r['start_utc'][11:16], 'UTC |', ' | '.join(f"{n}: {t}" for n, t in r['local'].items()),
          '| cost', r['cost'])
print('fixed late', out['fixed_late'], 'points', fix_burden)
print('rot   late', out['rotation_late'], 'points', rot_burden)
print('4h gap spans', out['dst_gap_4h_spans'], out['dst_gap_4h_days'], 'days; workable slots', out['workable_slots_per_day'])
