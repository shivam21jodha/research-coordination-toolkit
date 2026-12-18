# Research coordination toolkit: meetings across time zones, a contributor tracker and a survey pilot

Three small, tested tools for the everyday work of a research assistant on a patient and public involvement (PPIE) platform and a survey research programme:

1. **Meeting planner** that books a monthly call across Singapore, Europe and the United States and shares the late hours fairly.
2. **Excel tracker** for contributors, sessions, reimbursement claims, actions from minutes and budget, where every status is a live formula.
3. **Survey pilot** on relational norms with human and AI partners, with pre-set exclusions, a cleaning pipeline and a paired analysis, tested on simulated answers.

Independent work sample, inspired by the PACT Lab research assistant role at the NUS Centre for Biomedical Ethics. It is not affiliated with NUS, NUHS, the PACT Lab or any research team. **All people, sessions, money and survey answers are made up or simulated.**

## 1. Meeting planner (`meeting_planner.py`)
**Problem.** A made-up group in Singapore, Oxford, New York and San Francisco meets monthly in 2027. No hour suits all four, so someone always stretches.

**Method.**
- Every 30-minute start time is scored by each person's local hour:
  - 0 for 09:00 to 18:00
  - 1 for 07:00 to 09:00 or 18:00 to 22:00
  - 4 for 22:00 to 07:00
  - 00:00 to 06:00 is never offered
- The fixed plan keeps the cheapest January slot (23:00 Singapore) all year.
- The rotation picks, each month, the slot that keeps the most-stretched person's running total lowest.
- It uses the real time-zone rules (Python `zoneinfo`), so clock changes are handled.

![Late calls per site, fixed slot versus rotation](figures/fig_meetings.png)

**Results.**
- **Late calls:** the fixed slot gives Singapore all 12 late calls. The rotation spreads them: Singapore 4, Oxford 3, San Francisco 5, New York 0.
- **Clock changes:** in 2027 the Oxford to New York gap is 4 hours, not 5, for 21 days (14 to 27 March, 31 October to 6 November). The March call falls in that window and is booked at the right local times; a check in the code confirms it.
- **Calendar file:** the plan exports as `results/meetings.ics`, which imports into Outlook or Google Calendar.
- **A fault fixed during testing:** the first version booked someone between 00:00 and 06:00, because its weighting could outweigh the night penalty. Night hours are now a hard rule.

## 2. Contributor and session tracker (`ppie_tracker.py`, `results/PPIE_tracker_SAMPLE.xlsx`)
**Sheets.** Summary, Settings, Contributors, Sessions, Attendance, Claims, Actions, Expenses, Budget.

**How it works.** Only dates are typed in. Every status and summary figure is a formula, and changing the "as of" date in Settings updates the whole workbook.

**Made-up pilot year (as of 15 December 2026).**

| Measure | Value |
|---|---|
| Contributors fully onboarded (welcome call, agreement, orientation, payment form) | 28 of 30 |
| Sessions and attendances | 14 sessions, 105 attendances |
| Contributors at two or more sessions | 21 |
| Onboarded, but no session in 90 days (follow up) | 5 |
| Claims paid within 30 days | 70 of 100 (median 18 days to pay) |
| Actions from minutes overdue | 1 of 36 |
| Spending against budget | S$9,090 of S$13,100 (made-up figures) |

**Records checks.** Four problems are planted on purpose, and the workbook's own formulas flag all four:
1. someone on an attendance list before their agreement was signed
2. a claim for a session the person did not attend
3. two claims unpaid after 30 days
4. an action left open since September

**Testing in Excel itself** (`verify_tracker.py`, Windows with Excel only). The script opens the workbook in Excel, recalculates it, and compares all 16 summary figures with an independent count in Python. The first run found two formula faults:
- `MAXIFS` was saved without the `_xlfn.` prefix, so Excel could not read it.
- A blank date broke the follow-up flag, because Excel's `OR` evaluates both sides.

After the fixes, all 16 match.

## 3. Survey pilot: relational norms with human and AI partners (`norms_survey.py`, `survey_instrument.md`)
**Design.** It follows the research programme proposed by Reinecke, Kappes, Porsdam Mann, Savulescu and Earp (2025):
- define the cooperative functions first
- then ask how far a relationship should serve each one, with either a human or an AI in one role

The functions, the -100 to +100 rating scale and the comprehension checks follow Earp et al. (2021). This pilot covers:
- **3 relationships:** teacher and student (AI tutor), supervisor and assistant (AI assistant), colleagues (AI colleague)
- **× human or AI**
- **× 4 functions:** care, transaction, hierarchy, mating
- **= 24 ratings,** in random order

**Pre-set exclusions, in order:**
1. failed the instructed-response item
2. under a third of the median completion time
3. straight-lining (SD of the 24 ratings under 5)

**Analysis.** For each of the 12 cells: the paired difference (AI minus human), its 95% CI, a paired t-test, and Holm correction across the 12 tests.

![AI minus human ratings with 95% CIs, simulated pilot](figures/fig_norms.png)

**Validation on simulated answers.** 140 made-up respondents, with five planted true differences, seven true zeros and 15 careless responders of three kinds.

| Cleaning step | Removed |
|---|---|
| Failed the instructed-response item | 7 |
| Under a third of the median time | 5 |
| Straight-lining | 3 |

- **Cleaning:** all 15 careless responders were caught, and no genuine ones were removed, leaving 125.
- **Analysis:** it found all five true differences and no false ones, and 11 of the 12 true values fell inside their 95% interval.
- **The one miss** (AI assistant: hierarchy) sits near the top of the scale, where answers bunch at +100 and differences shrink. Real data should be checked for ceiling effects.
- **Full-study size:** detecting a paired difference of d = 0.2 at 90% power with alpha 0.05/12 needs about 435 people after exclusions.

## How to run
```
pip install -r requirements.txt
python meeting_planner.py    # results/meetings.json, results/meetings.ics, figures/fig_meetings.png
python ppie_tracker.py       # results/PPIE_tracker_SAMPLE.xlsx, results/tracker_summary.json
python verify_tracker.py     # optional, Windows with Microsoft Excel: recalculates in Excel and compares
python norms_survey.py       # survey_instrument.md, results/pilot_*_SIMULATED.csv, results/survey_results.json, figures/fig_norms.png
```
All random draws are seeded, so every number above reproduces exactly.

## Limits
- Everything is made up or simulated: the people, sessions, payments, budget and survey answers.
- The amounts are not the rates of any real programme.
- The survey wording is my own and untested with real participants. The simulation shows the pipeline works, not what people believe.
- The meeting planner's scoring bands are a choice, not a standard. A real group would set its own working hours and late limits.

## Sources
- Earp, B. D., McLoughlin, K. L., Monrad, J. T., Clark, M. S., & Crockett, M. J. (2021). How social relationships shape moral wrongness judgments. *Nature Communications*. doi:10.1038/s41467-021-26067-4
- Reinecke, M. G., Kappes, A., Porsdam Mann, S., Savulescu, J., & Earp, B. D. (2025). The need for an empirical research program regarding human-AI relational norms. *AI and Ethics*. doi:10.1007/s43681-024-00631-2
- Time-zone rules: the IANA time zone database, via Python `zoneinfo`.
