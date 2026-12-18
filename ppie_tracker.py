"""Patient and public involvement (PPIE) coordination tracker, on MADE-UP data.

Builds PPIE_tracker_SAMPLE.xlsx: an Excel workbook whose status columns and summary are live formulas, so a
coordinator only types dates and the flags update themselves. Sheets:
  Settings     the 'as of' date every flag is measured against
  Contributors onboarding steps (interest, welcome call, agreement signed, orientation, payment form), sessions
               attended, last attended, follow-up flag (onboarded but no session in 90 days)
  Sessions     Steering Committee, Leadership Network, workshops, consultations; attendee counts
  Attendance   who came to what; CHECK flag if someone attended before their agreement was signed
  Claims       reimbursement claims: days to pay, status (Paid / Paid late / Open / Overdue), and a flag for a claim
               with no matching attendance record
  Actions      action log from minutes: owner, due, done, status (Done / Done late / Open / Overdue)
  Expenses     spending lines; Budget compares spend with the share of the year gone
  Summary      the numbers a progress report needs, all formulas
Four problems are planted on purpose (see PLANTED); the script checks that the workbook's own formulas find them,
and that the pandas numbers below match what Excel calculates (checked separately by verify_tracker.py).
"""
import datetime as dt, json, os, random
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
RES, FIG = os.path.join(HERE, 'results'), os.path.join(HERE, 'figures')
os.makedirs(RES, exist_ok=True); os.makedirs(FIG, exist_ok=True)
OUT = os.path.join(RES, 'PPIE_tracker_SAMPLE.xlsx')
rng = random.Random(7)
AS_OF = dt.date(2026, 12, 15)
D = lambda s: dt.date.fromisoformat(s)

# ---------- sessions (made-up calendar for the pilot's first year) ----------
sessions = []
for i, (d, t, f) in enumerate([
        ('2026-03-12', 'Steering Committee', 'Hybrid'), ('2026-03-26', 'Leadership Network', 'In person'),
        ('2026-04-23', 'Leadership Network', 'Online'), ('2026-05-14', 'Workshop', 'In person'),
        ('2026-06-11', 'Steering Committee', 'Hybrid'), ('2026-06-25', 'Leadership Network', 'Online'),
        ('2026-07-23', 'Consultation', 'In person'), ('2026-08-27', 'Leadership Network', 'In person'),
        ('2026-09-10', 'Steering Committee', 'Hybrid'), ('2026-09-24', 'Workshop', 'In person'),
        ('2026-10-22', 'Leadership Network', 'Online'), ('2026-11-12', 'Consultation', 'Online'),
        ('2026-11-26', 'Leadership Network', 'In person'), ('2026-12-10', 'Steering Committee', 'Hybrid')], 1):
    sessions.append(dict(SessionID=f'S{i:02d}', Date=D(d), Type=t, Format=f))
S = pd.DataFrame(sessions)

# ---------- contributors ----------
types = ['Patient partner'] * 14 + ['Caregiver'] * 8 + ['Member of the public'] * 8
rng.shuffle(types)
contribs = []
for i, t in enumerate(types, 1):
    eoi = dt.date(2026, 2, 1) + dt.timedelta(days=rng.randint(0, 230))
    steps, last = [], eoi
    for gap_lo, gap_hi in [(2, 10), (3, 14), (5, 25), (0, 10)]:
        nxt = last + dt.timedelta(days=rng.randint(gap_lo, gap_hi))
        steps.append(nxt if nxt <= AS_OF else None)
        last = nxt
    contribs.append(dict(ID=f'C{i:02d}', Email=f'c{i:02d}@example.invalid', Type=t, Interest=eoi,
                         WelcomeCall=steps[0], AgreementSigned=steps[1], Orientation=steps[2], PaymentForm=steps[3]))
C = pd.DataFrame(contribs)
# two people stall in onboarding (agreement never returned)
for cid in ('C07', 'C19'):
    C.loc[C.ID == cid, ['AgreementSigned', 'Orientation', 'PaymentForm']] = None

# ---------- attendance: onboarded people come to sessions after their orientation ----------
att = []
for _, c in C.iterrows():
    if c.Orientation is None or pd.isna(c.Orientation):
        continue
    keen = rng.random()
    for _, s in S.iterrows():
        if s.Date >= c.Orientation and rng.random() < 0.25 + 0.5 * keen:
            att.append(dict(ContributorID=c.ID, SessionID=s.SessionID))
# three onboarded contributors drift away: drop their sessions after mid-August
drifters = [c for c in C.ID if c in {a['ContributorID'] for a in att}][:3]
sdate = dict(zip(S.SessionID, S.Date))
att = [a for a in att if not (a['ContributorID'] in drifters and sdate[a['SessionID']] > D('2026-08-15'))]

# PLANTED 1: C07 (agreement never signed) appears on an attendance list
att.append(dict(ContributorID='C07', SessionID='S11'))
A = pd.DataFrame(att).drop_duplicates().sort_values(['SessionID', 'ContributorID']).reset_index(drop=True)
A['Date'] = A.SessionID.map(sdate)

# ---------- reimbursement claims (made-up flat rate per session) ----------
RATE = 50
claims = []
for k, a in A.iterrows():
    sub = a.Date + dt.timedelta(days=rng.randint(0, 12))
    if sub > AS_OF:
        continue
    paid = sub + dt.timedelta(days=rng.choice([6, 9, 12, 14, 18, 21, 25, 28, 35, 44]))
    claims.append(dict(ContributorID=a.ContributorID, SessionID=a.SessionID, Amount=RATE, Submitted=sub,
                       Paid=paid if paid <= AS_OF else None))
# PLANTED 2: a claim for a session the person did not attend
claims.append(dict(ContributorID='C03', SessionID='S04', Amount=RATE, Submitted=D('2026-05-20'), Paid=D('2026-06-02')))
# PLANTED 3: two claims submitted in October still unpaid (overdue)
for cid in A[A.SessionID == 'S11'].ContributorID.head(2):
    for c in claims:
        if c['ContributorID'] == cid and c['SessionID'] == 'S11':
            c['Paid'] = None
K = pd.DataFrame(claims)
K.insert(0, 'ClaimID', [f'R{i:03d}' for i in range(1, len(K) + 1)])

# ---------- action log from minutes ----------
ACTS = ['Circulate minutes and actions', 'Book venue and refreshments', 'Send onboarding pack to new members',
        'Update the PACT Lab web page', 'Draft evaluation questions for the next session',
        'Collect feedback forms and enter them', 'Prepare the progress report figures', 'Confirm dates for next quarter']
OWN = ['Research Assistant', 'Co-Director 1', 'Co-Director 2', 'Network chair']
actions = []
for _, s in S.iterrows():
    for _ in range(rng.randint(2, 3)):
        due = s.Date + dt.timedelta(days=rng.choice([7, 14, 21]))
        r = rng.random()
        done = None if (due > AS_OF - dt.timedelta(days=10) and r < 0.6) else due + dt.timedelta(days=rng.choice([-5, -2, 0, 3, 9]))
        if done and done > AS_OF:
            done = None
        actions.append(dict(Meeting=s.SessionID, Action=rng.choice(ACTS), Owner=rng.choice(OWN), Due=due, Done=done))
# PLANTED 4: one September action never closed
actions.append(dict(Meeting='S09', Action='Send onboarding pack to new members', Owner='Research Assistant',
                    Due=D('2026-09-24'), Done=None))
T = pd.DataFrame(actions)
T.insert(0, 'ActionID', [f'A{i:03d}' for i in range(1, len(T) + 1)])

# ---------- expenses and budget (made-up figures) ----------
EXP = []
for _, s in S.iterrows():
    if s.Format != 'Online':
        EXP.append(dict(Date=s.Date, Category='Venue and refreshments', Description=f'{s.Type} {s.SessionID}',
                        Amount=rng.choice([180, 220, 260, 320])))
    if s.Type == 'Workshop':
        EXP.append(dict(Date=s.Date, Category='Printing and materials', Description=f'Workshop packs {s.SessionID}', Amount=140))
EXP += [dict(Date=D('2026-05-02'), Category='Website', Description='Hosting and domain', Amount=240),
        dict(Date=D('2026-10-05'), Category='Travel', Description='Conference trip (made-up)', Amount=2100)]
E = pd.DataFrame(EXP)
BUDGET = {'Contributor reimbursements': 6000, 'Venue and refreshments': 3000, 'Printing and materials': 600,
          'Website': 500, 'Travel': 3000}

# ---------- pandas versions of every flag (the reference the Excel formulas must match) ----------
def done(x): return x is not None and not pd.isna(x)
C['Onboarded'] = C[['WelcomeCall', 'AgreementSigned', 'Orientation', 'PaymentForm']].apply(lambda r: all(done(v) for v in r), axis=1)
C['Sessions'] = C.ID.map(A.ContributorID.value_counts()).fillna(0).astype(int)
C['Last'] = C.ID.map(A.groupby('ContributorID').Date.max())
C['FollowUp'] = C.apply(lambda r: r.Onboarded and (r.Sessions == 0 or (AS_OF - r.Last).days > 90), axis=1)
sign = dict(zip(C.ID, C.AgreementSigned))
A['ConsentCheck'] = A.apply(lambda r: (not done(sign[r.ContributorID])) or sign[r.ContributorID] > r.Date, axis=1)
K['Days'] = K.apply(lambda r: ((r.Paid if done(r.Paid) else AS_OF) - r.Submitted).days, axis=1)
K['Status'] = K.apply(lambda r: ('Paid late' if r.Days > 30 else 'Paid') if done(r.Paid) else ('Overdue' if r.Days > 30 else 'Open'), axis=1)
pairs = set(zip(A.ContributorID, A.SessionID))
K['NoAttendance'] = K.apply(lambda r: (r.ContributorID, r.SessionID) not in pairs, axis=1)
T['Status'] = T.apply(lambda r: ('Done late' if r.Done > r.Due else 'Done') if done(r.Done)
                      else ('Overdue' if AS_OF > r.Due else 'Open'), axis=1)
spent = E.groupby('Category').Amount.sum().to_dict()
spent['Contributor reimbursements'] = int(K[K.Paid.apply(done)].Amount.sum())
year_gone = round((AS_OF - D('2026-01-01')).days / 365, 3)

summary = {
    'Contributors who expressed interest': len(C),
    'Fully onboarded': int(C.Onboarded.sum()),
    'Stalled at agreement': int((~C.AgreementSigned.apply(done)).sum()),
    'Sessions held': len(S),
    'Attendances': len(A),
    'Contributors at 2+ sessions': int((C.Sessions >= 2).sum()),
    'Onboarded, no session in 90 days (follow up)': int(C.FollowUp.sum()),
    'Attended before agreement signed': int(A.ConsentCheck.sum()),
    'Claims': len(K),
    'Claims paid within 30 days': int((K.Status == 'Paid').sum()),
    'Claims overdue (open > 30 days)': int((K.Status == 'Overdue').sum()),
    'Claims with no attendance record': int(K.NoAttendance.sum()),
    'Median days to pay (paid claims)': float(K[K.Paid.apply(done)].Days.median()),
    'Actions logged': len(T),
    'Actions overdue': int((T.Status == 'Overdue').sum()),
    'Budget spent (S$, made-up)': int(sum(spent.get(k, 0) for k in BUDGET)),
}
assert summary['Attended before agreement signed'] >= 1 and A[A.ContributorID == 'C07'].ConsentCheck.all()
assert K[(K.ContributorID == 'C03') & (K.SessionID == 'S04')].NoAttendance.all()
assert summary['Claims overdue (open > 30 days)'] >= 2
assert T.iloc[-1].Status == 'Overdue'

# ---------- write the workbook with live formulas ----------
wb = Workbook()
H = Font(bold=True, color='FFFFFF'); HF = PatternFill('solid', fgColor='1B64BE')
RED = PatternFill('solid', fgColor='FDE2D6'); AMB = PatternFill('solid', fgColor='FFF2CC')
DATE = 'dd mmm yyyy'


def sheet(name, headers, rows, widths=None, first=False):
    ws = wb.active if first else wb.create_sheet(name)
    ws.title = name
    ws.append(headers)
    for c in ws[1]:
        c.font, c.fill, c.alignment = H, HF, Alignment(wrap_text=True, vertical='center')
    for r in rows:
        ws.append(r)
    for i, w in enumerate(widths or [14] * len(headers), 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'
    return ws


def nz(v): return None if (v is None or (not isinstance(v, str) and pd.isna(v))) else v


ws = sheet('Settings', ['Setting', 'Value', 'Note'],
           [['As of', AS_OF, 'Every flag is measured against this date. Type a new date to update the whole workbook.'],
            ['Pilot year start', D('2026-01-01'), ''],
            ['Follow-up after (days without a session)', 90, ''],
            ['Claim payment target (days)', 30, ''],
            ['Data', 'MADE-UP SAMPLE', 'No real people. Built to show how the tracker works.']], [38, 16, 70], first=True)
ws['B2'].number_format = ws['B3'].number_format = DATE
ASOF, START, FUP, TARGET = 'Settings!$B$2', 'Settings!$B$3', 'Settings!$B$4', 'Settings!$B$5'

n_att, n_c = len(A) + 1, len(C) + 1
ws = sheet('Contributors', ['ID', 'Email', 'Type', 'Interest received', 'Welcome call', 'Agreement signed', 'Orientation',
                            'Payment form', 'Onboarded', 'Sessions attended', 'Last attended', 'Follow-up'],
           [[r.ID, r.Email, r.Type, r.Interest, nz(r.WelcomeCall), nz(r.AgreementSigned), nz(r.Orientation), nz(r.PaymentForm)]
            for r in C.itertuples()], [7, 20, 20, 13, 13, 13, 13, 13, 11, 11, 13, 12])
for i in range(2, n_c + 1):
    ws[f'I{i}'] = f'=IF(COUNT(E{i}:H{i})=4,"Yes","No")'
    ws[f'J{i}'] = f'=COUNTIF(Attendance!$A:$A,A{i})'
    ws[f'K{i}'] = f'=IF(J{i}=0,"",_xlfn.MAXIFS(Attendance!$C:$C,Attendance!$A:$A,A{i}))'
    ws[f'L{i}'] = f'=IF(I{i}<>"Yes","",IF(J{i}=0,"Follow up",IF({ASOF}-K{i}>{FUP},"Follow up","")))'
    for col in 'DEFGHK':
        ws[f'{col}{i}'].number_format = DATE
ws.conditional_formatting.add(f'L2:L{n_c}', FormulaRule(formula=[f'L2="Follow up"'], fill=AMB))
ws.conditional_formatting.add(f'I2:I{n_c}', FormulaRule(formula=[f'I2="No"'], fill=AMB))

ws = sheet('Sessions', ['Session', 'Date', 'Type', 'Format', 'Attendees'],
           [[r.SessionID, r.Date, r.Type, r.Format] for r in S.itertuples()], [9, 13, 20, 11, 10])
for i in range(2, len(S) + 2):
    ws[f'E{i}'] = f'=COUNTIF(Attendance!$B:$B,A{i})'
    ws[f'B{i}'].number_format = DATE

ws = sheet('Attendance', ['Contributor', 'Session', 'Date', 'Agreement check'],
           [[r.ContributorID, r.SessionID] for r in A.itertuples()], [12, 9, 13, 16])
for i in range(2, n_att + 1):
    ws[f'C{i}'] = f'=INDEX(Sessions!$B:$B,MATCH(B{i},Sessions!$A:$A,0))'
    ws[f'C{i}'].number_format = DATE
    sig = f'INDEX(Contributors!$F:$F,MATCH(A{i},Contributors!$A:$A,0))'
    ws[f'D{i}'] = f'=IF(OR({sig}="",{sig}>C{i}),"CHECK","")'
ws.conditional_formatting.add(f'D2:D{n_att}', FormulaRule(formula=['D2="CHECK"'], fill=RED))

n_k = len(K) + 1
ws = sheet('Claims', ['Claim', 'Contributor', 'Session', 'Amount (S$, made-up)', 'Submitted', 'Paid', 'Days',
                      'Status', 'Attendance check'],
           [[r.ClaimID, r.ContributorID, r.SessionID, r.Amount, r.Submitted, nz(r.Paid)] for r in K.itertuples()],
           [8, 12, 9, 12, 13, 13, 7, 11, 16])
for i in range(2, n_k + 1):
    ws[f'G{i}'] = f'=IF(F{i}="",{ASOF}-E{i},F{i}-E{i})'
    ws[f'H{i}'] = f'=IF(F{i}="",IF(G{i}>{TARGET},"Overdue","Open"),IF(G{i}>{TARGET},"Paid late","Paid"))'
    ws[f'I{i}'] = f'=IF(COUNTIFS(Attendance!$A:$A,B{i},Attendance!$B:$B,C{i})=0,"NO ATTENDANCE","")'
    ws[f'E{i}'].number_format = ws[f'F{i}'].number_format = DATE
ws.conditional_formatting.add(f'H2:H{n_k}', FormulaRule(formula=['H2="Overdue"'], fill=RED))
ws.conditional_formatting.add(f'I2:I{n_k}', FormulaRule(formula=['I2="NO ATTENDANCE"'], fill=RED))

n_t = len(T) + 1
ws = sheet('Actions', ['Action', 'Meeting', 'What', 'Owner', 'Due', 'Done', 'Status'],
           [[r.ActionID, r.Meeting, r.Action, r.Owner, r.Due, nz(r.Done)] for r in T.itertuples()],
           [8, 9, 44, 24, 13, 13, 11])
for i in range(2, n_t + 1):
    ws[f'G{i}'] = f'=IF(F{i}="",IF({ASOF}>E{i},"Overdue","Open"),IF(F{i}>E{i},"Done late","Done"))'
    ws[f'E{i}'].number_format = ws[f'F{i}'].number_format = DATE
ws.conditional_formatting.add(f'G2:G{n_t}', FormulaRule(formula=['G2="Overdue"'], fill=RED))

n_e = len(E) + 1
ws = sheet('Expenses', ['Date', 'Category', 'Description', 'Amount (S$, made-up)'],
           [[r.Date, r.Category, r.Description, r.Amount] for r in E.itertuples()], [13, 26, 32, 14])
for i in range(2, n_e + 1):
    ws[f'A{i}'].number_format = DATE

ws = sheet('Budget', ['Category', 'Budget (S$, made-up)', 'Spent', 'Share spent', 'Share of year gone', 'Flag'],
           [[k, v] for k, v in BUDGET.items()], [28, 14, 11, 11, 13, 22])
for i, k in enumerate(BUDGET, 2):
    ws[f'C{i}'] = ('=SUMIFS(Claims!$D:$D,Claims!$F:$F,"<>")' if k == 'Contributor reimbursements'
                   else f'=SUMIFS(Expenses!$D:$D,Expenses!$B:$B,A{i})')
    ws[f'D{i}'] = f'=C{i}/B{i}'
    ws[f'E{i}'] = f'=({ASOF}-{START})/365'
    ws[f'F{i}'] = f'=IF(D{i}>E{i}+0.1,"Ahead of plan",IF(D{i}<E{i}-0.3,"Well under plan",""))'
    ws[f'D{i}'].number_format = ws[f'E{i}'].number_format = '0%'

F = {
    'Contributors who expressed interest': '=COUNTA(Contributors!A:A)-1',
    'Fully onboarded': '=COUNTIF(Contributors!I:I,"Yes")',
    'Stalled at agreement': '=COUNTIFS(Contributors!A:A,"C*",Contributors!F:F,"")',
    'Sessions held': '=COUNTA(Sessions!A:A)-1',
    'Attendances': '=COUNTA(Attendance!A:A)-1',
    'Contributors at 2+ sessions': '=COUNTIF(Contributors!J:J,">=2")',
    'Onboarded, no session in 90 days (follow up)': '=COUNTIF(Contributors!L:L,"Follow up")',
    'Attended before agreement signed': '=COUNTIF(Attendance!D:D,"CHECK")',
    'Claims': '=COUNTA(Claims!A:A)-1',
    'Claims paid within 30 days': '=COUNTIF(Claims!H:H,"Paid")',
    'Claims overdue (open > 30 days)': '=COUNTIF(Claims!H:H,"Overdue")',
    'Claims with no attendance record': '=COUNTIF(Claims!I:I,"NO ATTENDANCE")',
    'Median days to pay (paid claims)': f'=MEDIAN(IF(Claims!F2:F{n_k}<>"",Claims!G2:G{n_k}))',
    'Actions logged': '=COUNTA(Actions!A:A)-1',
    'Actions overdue': '=COUNTIF(Actions!G:G,"Overdue")',
    'Budget spent (S$, made-up)': '=SUM(Budget!C:C)',
}
ws = sheet('Summary', ['Measure', 'Value'], [], [46, 12])
for i, (k, f) in enumerate(F.items(), 2):
    ws[f'A{i}'] = k
    if k.startswith('Median'):
        ws.formula_attributes = getattr(ws, 'formula_attributes', {})
        from openpyxl.worksheet.formula import ArrayFormula
        ws[f'B{i}'] = ArrayFormula(f'B{i}', f)
    else:
        ws[f'B{i}'] = f
ws['A20'] = 'MADE-UP SAMPLE DATA. Every value above is a formula over the other sheets.'
ws['A20'].font = Font(italic=True, color='6B6B6B')
wb.move_sheet('Summary', offset=-(len(wb.sheetnames) - 1))
wb.active = 0
wb.save(OUT)

json.dump(dict(as_of=AS_OF.isoformat(), summary=summary, spent=spent, budget=BUDGET, year_gone=year_gone,
               drifters=drifters,
               planted=['C07 attended S11 with no signed agreement', 'C03 claimed for S04 without attending',
                        'two S11 claims left unpaid past 30 days', 'one September action left open']),
          open(os.path.join(RES, 'tracker_summary.json'), 'w'), indent=1, default=str)
for k, v in summary.items():
    print(f'{k:48s} {v}')
print('spent', spent, 'year gone', year_gone)
print('saved', OUT)
