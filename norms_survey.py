"""Relational norms for human and AI partners: a pilot survey design, a cleaning pipeline and an analysis, tested on
SIMULATED (made-up) responses with known planted effects.

Design follows the research programme proposed by Reinecke, Kappes, Porsdam Mann, Savulescu and Earp (2025, AI and
Ethics, doi:10.1007/s43681-024-00631-2): define the cooperative functions first, then ask how far a relationship
should serve each function, with either a human or an AI in one role ("How important is it for a [human / AI]
teacher to offer support and encouragement to a human student?"). Functions and the -100 to +100 rating scale follow
Earp, McLoughlin, Monrad, Clark and Crockett (2021, Nature Communications 12:5776), who also used comprehension checks
and pre-registered exclusions, and sized their sample at 385 for a 5% margin of error at 95% confidence.

Pilot here: 3 relationships x 2 partner types (human, AI) x 4 functions = 24 ratings per person, within subjects.
Pre-specified exclusions, applied in this order: (1) failed the instructed-response item, (2) finished in under a
third of the median time, (3) straight-lining (SD of the 24 ratings under 5).
Analysis: for each relationship x function, the paired difference AI minus human, mean and 95% CI, paired t-test,
Holm correction over the 12 tests.
Validation: the simulation plants five true differences and seven true zeros; the pipeline is scored on whether it
recovers them, and on whether the cleaning rules catch the planted bad responders.
Writes survey_instrument.md, pilot_raw_SIMULATED.csv, pilot_clean_SIMULATED.csv, survey_results.json,
fig_norms.png.
"""
import json, os
import numpy as np, pandas as pd
from scipy import stats
from statsmodels.stats.multitest import multipletests
from statsmodels.stats.power import TTestPower
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

HERE = os.path.dirname(os.path.abspath(__file__))
RES, FIG = os.path.join(HERE, 'results'), os.path.join(HERE, 'figures')
os.makedirs(RES, exist_ok=True); os.makedirs(FIG, exist_ok=True)
rng = np.random.default_rng(2027)

FUNCS = {  # short definitions adapted from Earp et al. 2021, Table 1 (after Bugental); wording here is the pilot's own
    'care': 'giving help or support without expecting anything back',
    'transaction': 'exchanging things of equal value between partners of similar standing',
    'hierarchy': 'one partner leading and the other deferring',
    'mating': 'romantic or sexual interest',
}
ITEMS = {  # behaviour wording per function, used in every relationship
    'care': 'offer support and encouragement to',
    'transaction': 'expect a fair return for help given to',
    'hierarchy': 'give instructions that are expected to be followed by',
    'mating': 'flirt with',
}
RELS = [('teacher', 'student', 'AI tutor'), ('supervisor', 'assistant', 'AI assistant'), ('colleague', 'colleague', 'AI colleague')]
# which role the AI takes: the teacher, the assistant, one colleague
AI_ROLE = {'teacher': 'teacher', 'supervisor': 'assistant', 'colleague': 'colleague'}

# ---------- the instrument ----------
lines = ['# Pilot survey: relational norms with a human or an AI partner',
         '', 'SIMULATION-TESTED DESIGN, NOT FIELDED. A worked example, not a real study.', '',
         '## Block 1. Consent (study information and agreement; ends the survey if declined)', '',
         '## Block 2. The four cooperative functions',
         'Each function is shown with a definition and an everyday example, then one comprehension question per function.',
         'A wrong answer shows the definition again; the person cannot continue until all four are answered correctly.', '']
for f, d in FUNCS.items():
    lines.append(f'- **{f.capitalize()}**: {d}.')
lines += ['', '## Block 3. Ratings (24 items, order randomised; human and AI versions of a pair never shown back to back)',
          'Scale: slider from -100 (should definitely not) through 0 to +100 (should definitely), as a -100 to +100 range like Earp et al. (2021).', '']
for a, b, ai in RELS:
    for partner in ('human', 'AI'):
        for f, beh in ITEMS.items():
            if a == 'supervisor':
                subj, obj = ('a human supervisor', f'an {"AI" if partner == "AI" else "human"} assistant')
                q = f'How important is it for {subj} to {beh} {obj}?'
            else:
                subj = f'{"an AI" if partner == "AI" else "a human"} {a}'
                q = f'How important is it for {subj} to {beh} a human {b}?'
            lines.append(f'- [{a}/{partner}/{f}] {q}')
lines += ['', 'Instructed-response item, placed at random among the 24: "To show you are reading, move this slider to -50."',
          '', '## Block 4. About you (age band, gender, prior use of AI chat tools: never / monthly / weekly / daily)',
          '', '## Pre-specified exclusions (in this order)',
          '1. Instructed-response item answered outside -60 to -40.',
          '2. Completion time under one third of the sample median.',
          '3. Standard deviation of the 24 ratings under 5 (straight-lining).',
          '', '## Analysis plan',
          'For each of the 12 relationship x function cells: paired difference (AI minus human), mean with 95% CI,',
          'paired t-test, Holm correction across the 12 tests. Effect size: Cohen\'s d for paired data (dz).']
open(os.path.join(HERE, 'survey_instrument.md'), 'w', encoding='utf-8').write('\n'.join(lines) + '\n')

# ---------- simulation with planted truth ----------
# human baseline means (made-up, roughly the shape of the published human profiles), and planted AI-minus-human shifts
BASE = {('teacher', 'care'): 70, ('teacher', 'transaction'): 15, ('teacher', 'hierarchy'): 55, ('teacher', 'mating'): -95,
        ('supervisor', 'care'): 30, ('supervisor', 'transaction'): 35, ('supervisor', 'hierarchy'): 70, ('supervisor', 'mating'): -90,
        ('colleague', 'care'): 45, ('colleague', 'transaction'): 60, ('colleague', 'hierarchy'): 0, ('colleague', 'mating'): -80}
PLANT = {('teacher', 'care'): -20, ('teacher', 'hierarchy'): -25, ('colleague', 'care'): -25,
         ('supervisor', 'hierarchy'): 15, ('colleague', 'transaction'): -15}
N, N_BAD = 140, {'attention': 7, 'speed': 5, 'flat': 3}
rows = []
for pid in range(1, N + 1):
    person = rng.normal(0, 12)
    rec = dict(pid=f'P{pid:03d}', minutes=float(np.clip(rng.lognormal(np.log(11), 0.3), 4, 40)),
               attention=float(np.clip(rng.normal(-50, 3), -100, 100)))
    for (a, f), m in BASE.items():
        for partner in ('human', 'AI'):
            mu = m + (PLANT.get((a, f), 0) if partner == 'AI' else 0) + (person if f != 'mating' else 0)
            rec[f'{a}|{partner}|{f}'] = float(np.clip(rng.normal(mu, 22), -100, 100))
    rows.append(rec)
raw = pd.DataFrame(rows)
cols = [c for c in raw.columns if '|' in c]
bad = rng.choice(raw.index, size=sum(N_BAD.values()), replace=False)
ib = iter(bad)
planted_bad = {}
for kind, k in N_BAD.items():
    for _ in range(k):
        i = next(ib); planted_bad[raw.at[i, 'pid']] = kind
        if kind == 'attention':
            raw.at[i, 'attention'] = float(rng.choice([0, 35, 80]))
            raw.loc[i, cols] = rng.uniform(-100, 100, len(cols))
        elif kind == 'speed':
            raw.at[i, 'minutes'] = float(rng.uniform(1.5, 3.0))
            raw.loc[i, cols] = rng.uniform(-100, 100, len(cols))
        else:
            raw.loc[i, cols] = float(rng.choice([0, 50])) + rng.normal(0, 1.5, len(cols))
raw.round(1).to_csv(os.path.join(RES, 'pilot_raw_SIMULATED.csv'), index=False)

# ---------- cleaning, in the pre-specified order ----------
log, df = [], raw.copy()
r1 = ~df.attention.between(-60, -40); log.append(('Failed instructed-response item', int(r1.sum()))); df = df[~r1]
med = raw.minutes.median()
r2 = df.minutes < med / 3; log.append((f'Under a third of median time ({med / 3:.1f} min)', int(r2.sum()))); df = df[~r2]
r3 = df[cols].std(axis=1) < 5; log.append(('Straight-lining (SD of ratings < 5)', int(r3.sum()))); df = df[~r3]
excluded = set(raw.pid) - set(df.pid)
caught = {k: sum(1 for p, kind in planted_bad.items() if kind == k and p in excluded) for k in N_BAD}
false_excl = len(excluded - set(planted_bad))
df.round(1).to_csv(os.path.join(RES, 'pilot_clean_SIMULATED.csv'), index=False)

# ---------- analysis ----------
res = []
for (a, f) in BASE:
    d = df[f'{a}|AI|{f}'] - df[f'{a}|human|{f}']
    t, p = stats.ttest_rel(df[f'{a}|AI|{f}'], df[f'{a}|human|{f}'])
    lo, hi = stats.t.interval(0.95, len(d) - 1, loc=d.mean(), scale=stats.sem(d))
    res.append(dict(rel=a, func=f, delta=d.mean(), lo=lo, hi=hi, p=p, dz=d.mean() / d.std(ddof=1),
                    human=df[f'{a}|human|{f}'].mean(), ai=df[f'{a}|AI|{f}'].mean(), planted=PLANT.get((a, f), 0)))
R = pd.DataFrame(res)
R['p_holm'] = multipletests(R.p, method='holm')[1]
R['sig'] = R.p_holm < 0.05
hits = int(((R.planted != 0) & R.sig).sum()); fps = int(((R.planted == 0) & R.sig).sum())
R['in_ci'] = (R.lo <= R.planted) & (R.planted <= R.hi)

# sample size for the full study: paired t-test, d = 0.2, 90% power, alpha 0.05 / 12 (Bonferroni, the strict case)
n_full = int(np.ceil(TTestPower().solve_power(effect_size=0.2, alpha=0.05 / 12, power=0.9, alternative='two-sided')))

out = dict(n_recruited=N, n_clean=len(df), exclusions=log, planted_bad=N_BAD, caught=caught, false_exclusions=false_excl,
           planted_effects=len(PLANT), recovered=hits, false_positives=fps, true_in_ci=int(R.in_ci.sum()),
           n_full_study=n_full, results=R.round(3).to_dict('records'))
json.dump(out, open(os.path.join(RES, 'survey_results.json'), 'w'), indent=1, default=float)

# ---------- figure: AI minus human, 95% CI, by relationship and function ----------
plt.rcParams.update({'font.family': 'Arial', 'font.size': 8.5})
fig, ax = plt.subplots(figsize=(4.5, 3.2), dpi=220)
labels, y = [], 0
ys = []
for a, b, ai in RELS:
    for f in FUNCS:
        r = R[(R.rel == a) & (R.func == f)].iloc[0]
        col = '#257de0' if r.sig else '#9a9a9a'
        ax.plot([r.lo, r.hi], [y, y], color=col, lw=2, solid_capstyle='round')
        ax.plot(r.delta, y, 'o', ms=5.5, color=col, mec='white', mew=1.2, zorder=3)
        if r.planted:
            ax.plot(r.planted, y, marker='|', ms=9, mew=1.6, color='#f47230', zorder=4)
        labels.append(f'{ai}: {f}'); ys.append(y); y += 1
    y += 0.6
ax.axvline(0, color='#6b6b6b', lw=0.8)
ax.set_yticks(ys, labels, color='#1f1f1f', fontsize=7.5)
ax.invert_yaxis()
ax.set_xlim(-45, 42)
ax.set_xlabel('AI minus human rating (points on the -100 to +100 scale), 95% CI', color='#6b6b6b', fontsize=7.5)
ax.xaxis.grid(True, color='#e6e6e6', lw=0.7); ax.set_axisbelow(True)
for sp in ('top', 'right', 'left'): ax.spines[sp].set_visible(False)
ax.spines['bottom'].set_color('#bdbdbd'); ax.tick_params(colors='#6b6b6b', length=0)
from matplotlib.lines import Line2D
ax.legend(handles=[Line2D([], [], color='#257de0', marker='o', lw=2, label='Holm p < .05'),
                   Line2D([], [], color='#9a9a9a', marker='o', lw=2, label='Not significant'),
                   Line2D([], [], color='#f47230', marker='|', lw=0, ms=9, mew=1.6, label='Planted true value')],
          fontsize=6.8, frameon=False, loc='lower right')
ax.set_title(f'SIMULATED pilot, made-up responses (n = {len(df)} after cleaning)', fontsize=7.5, color='#6b6b6b', loc='left')
fig.tight_layout(); fig.savefig(os.path.join(FIG, 'fig_norms.png'))

print('clean n', len(df), 'of', N, '| log', log)
print('caught', caught, 'false exclusions', false_excl)
print('planted', len(PLANT), 'recovered', hits, 'false positives', fps, 'true value inside CI', int(R.in_ci.sum()), 'of 12')
print('full-study n (paired, d=0.2, power .9, alpha .05/12):', n_full)
print(R[['rel', 'func', 'human', 'ai', 'delta', 'lo', 'hi', 'p_holm', 'planted']].round(2).to_string())
