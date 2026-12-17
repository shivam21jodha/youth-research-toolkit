"""Build the toolkit: put the data into the pages and write tracker.xlsx.

Run from the repository root:  python scripts/build.py
Needs openpyxl (pip install openpyxl).
"""
import csv
import json
import re
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / 'data'
SAMPLE_DAY = date(2026, 12, 16)  # the day the sample data was written for


def inject(page, name, payload):
    """Replace /*DATA:name*/ ... /*END*/ in a page with JSON (safe inside <script>)."""
    path = ROOT / page
    text = path.read_text(encoding='utf-8')
    blob = json.dumps(payload, ensure_ascii=False, separators=(',', ':')).replace('<', '\\u003c')
    new, n = re.subn(r'/\*DATA:%s\*/.*?/\*END\*/' % name, lambda m: '/*DATA:%s*/%s/*END*/' % (name, blob), text, flags=re.S)
    assert n == 1, f'marker {name} not found in {page}'
    path.write_text(new, encoding='utf-8')


def load_participants():
    with open(DATA / 'participants_sample.csv', encoding='utf-8') as f:
        return list(csv.DictReader(f))


def build_pages():
    pubs = json.loads((DATA / 'publications.json').read_text(encoding='utf-8'))
    year = json.loads((DATA / 'year_study.json').read_text(encoding='utf-8'))
    inject('map.html', 'pubs', pubs)
    inject('map.html', 'year', year)
    inject('tracker.html', 'participants', load_participants())
    return pubs


def build_xlsx():
    rows = load_participants()
    wb = Workbook()
    ov = wb.active
    ov.title = 'Overview'
    ps = wb.create_sheet('Participants')

    head = ['ID', 'Status', 'Follow-up flag', 'Next visit due', 'Days until due', 'Arm', 'Recruited via',
            'Screened on', 'Eligible', 'Consent and assent', 'Enrolled on', 'Baseline done', '3-month due',
            '3-month done', '6-month due', '6-month done', 'Last contact', 'Notes']
    ps.append(head)
    for c in ps[1]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor='1D2BD8')
        c.alignment = Alignment(wrap_text=True, vertical='top')
    ps.freeze_panes = 'B2'

    def d(s):
        return date.fromisoformat(s) if s else None

    asof = "Overview!$C$3"
    for i, r in enumerate(rows, start=2):
        ps.append([
            r['id'], r['status'],
            f'=IF(B{i}<>"Active","",IF(E{i}="","All follow-ups done",IF(E{i}<-14,"Missed window",'
            f'IF(E{i}<0,"Overdue",IF(AND(Q{i}<>"",{asof}-Q{i}>30),"No contact 30+ days",'
            f'IF(E{i}<=14,"Due soon","On track"))))))',
            f'=IF(B{i}<>"Active","",IF(L{i}="",K{i}+7,IF(N{i}="",M{i},IF(P{i}="",O{i},""))))',
            f'=IF(D{i}="","",D{i}-{asof})',
            r['arm'], r['source'], d(r['screened']), r['eligible'], r['consent'], d(r['enrolled']),
            d(r['baseline']), f'=IF(L{i}="","",L{i}+91)', d(r['m3_done']), f'=IF(L{i}="","",L{i}+182)',
            d(r['m6_done']), d(r['last_contact']), r['notes'],
        ])
    last = 200  # room to add participants
    for i in range(len(rows) + 2, last + 1):  # formulas ready for new rows
        ps[f'C{i}'] = f'=IF(B{i}<>"Active","",IF(E{i}="","All follow-ups done",IF(E{i}<-14,"Missed window",' \
            f'IF(E{i}<0,"Overdue",IF(AND(Q{i}<>"",{asof}-Q{i}>30),"No contact 30+ days",' \
            f'IF(E{i}<=14,"Due soon","On track"))))))'
        ps[f'D{i}'] = f'=IF(OR(B{i}<>"Active",K{i}=""),"",IF(L{i}="",K{i}+7,IF(N{i}="",M{i},IF(P{i}="",O{i},""))))'
        ps[f'E{i}'] = f'=IF(D{i}="","",D{i}-{asof})'
        ps[f'M{i}'] = f'=IF(L{i}="","",L{i}+91)'
        ps[f'O{i}'] = f'=IF(L{i}="","",L{i}+182)'

    for col in 'DHKLMNOPQ':
        for i in range(2, last + 1):
            ps[f'{col}{i}'].number_format = 'd mmm yyyy'
    widths = dict(A=7, B=16, C=20, D=14, E=9, F=13, G=17, H=13, I=9, J=13, K=13, L=13, M=13, N=13, O=13, P=13, Q=13, R=42)
    for k, v in widths.items():
        ps.column_dimensions[k].width = v

    for rng, opts in [('B2:B%d' % last, ['Screening', 'Active', 'Completed', 'Withdrawn', 'Lost to follow-up', 'Not eligible', 'Declined']),
                      ('F2:F%d' % last, ['Intervention', 'Control']),
                      ('G2:G%d' % last, ['School', 'Clinic', 'Community partner', 'Social media']),
                      ('I2:I%d' % last, ['Yes', 'No']),
                      ('J2:J%d' % last, ['Pending', 'Complete', 'Declined'])]:
        dv = DataValidation(type='list', formula1='"%s"' % ','.join(opts), allow_blank=True)
        ps.add_data_validation(dv)
        dv.add(rng)

    red, amber, blue, green = ('FDECEA', 'B42318'), ('FFF4D6', '8A5A00'), ('E9EBFF', '1D2BD8'), ('E6F4EA', '1D6B3A')
    for text, (bg, fg) in [('Missed window', red), ('Overdue', red), ('No contact 30+ days', amber), ('Due soon', blue), ('On track', green)]:
        ps.conditional_formatting.add('C2:C%d' % last, FormulaRule(formula=['$C2="%s"' % text],
                                      fill=PatternFill('solid', fgColor=bg), font=Font(color=fg, bold=True)))

    # Overview
    ov['B1'] = 'Study participant tracker (made-up sample data)'
    ov['B1'].font = Font(size=16, bold=True)
    ov['B3'] = 'Flags are worked out as of'
    ov['C3'] = SAMPLE_DAY
    ov['C3'].number_format = 'd mmm yyyy'
    ov['D3'] = 'Set to the day the sample was written for. For real use, type =TODAY() here.'
    ov['D3'].font = Font(italic=True, color='5D6170')
    P = "Participants!"
    rng = lambda c: f'{P}${c}$2:${c}${last}'
    ov['B5'] = 'Recruitment funnel'
    ov['B5'].font = Font(bold=True, size=13)
    funnel = [('Screened', f'=COUNTA({rng("H")})'), ('Eligible', f'=COUNTIF({rng("I")},"Yes")'),
              ('Consent and assent', f'=COUNTIF({rng("J")},"Complete")'), ('Enrolled', f'=COUNT({rng("K")})'),
              ('Baseline done', f'=COUNT({rng("L")})'), ('3-month done', f'=COUNT({rng("N")})'),
              ('6-month done', f'=COUNT({rng("P")})')]
    ov['B6'], ov['C6'] = 'Stage', 'People'
    for j, (lab, f) in enumerate(funnel, start=7):
        ov[f'B{j}'], ov[f'C{j}'] = lab, f
    ov['B15'] = 'Flags among active participants'
    ov['B15'].font = Font(bold=True, size=13)
    ov['B16'], ov['C16'], ov['D16'] = 'Flag', 'People', 'Next step'
    steps = [('Missed window', 'Ask the PI whether late data can be used; log a protocol deviation'),
             ('Overdue', 'Call today and book the visit'),
             ('No contact 30+ days', 'Check contact details; try the second contact'),
             ('Due soon', 'Book the visit and send a reminder'),
             ('On track', 'Nothing yet')]
    for j, (lab, step) in enumerate(steps, start=17):
        ov[f'B{j}'], ov[f'C{j}'], ov[f'D{j}'] = lab, f'=COUNTIF({rng("C")},B{j})', step
    ov['B22'], ov['C22'] = 'Need action now', '=C17+C18+C19'
    ov['B22'].font = ov['C22'].font = Font(bold=True, color='1D2BD8')
    ov['B24'] = 'Retention by arm'
    ov['B24'].font = Font(bold=True, size=13)
    for k, v in zip('BCDEF', ['Arm', 'Enrolled', 'Withdrawn', 'Lost', 'Retained']):
        ov[f'{k}25'] = v
    for j, arm in enumerate(['Intervention', 'Control'], start=26):
        ov[f'B{j}'] = arm
        ov[f'C{j}'] = f'=COUNTIFS({rng("F")},B{j},{rng("K")},"<>")'
        ov[f'D{j}'] = f'=COUNTIFS({rng("F")},B{j},{rng("B")},"Withdrawn")'
        ov[f'E{j}'] = f'=COUNTIFS({rng("F")},B{j},{rng("B")},"Lost to follow-up")'
        ov[f'F{j}'] = f'=IF(C{j}=0,"",(C{j}-D{j}-E{j})/C{j})'
        ov[f'F{j}'].number_format = '0%'
    for row in (6, 16, 25):
        for c in ov[row]:
            if c.value:
                c.font = Font(bold=True, color='5D6170')
    ov['B30'] = 'Visit rules'
    ov['B30'].font = Font(bold=True, size=13)
    rules = ['Baseline is due 7 days after enrolment; 3-month visit = baseline + 91 days; 6-month = baseline + 182 days.',
             'Overdue: the visit date has passed. Missed window: more than 14 days late.',
             'No contact 30+ days: nobody has reached the participant in a month.',
             'Due soon: within 14 days. Flags apply to Active participants only.']
    for j, t in enumerate(rules, start=31):
        ov[f'B{j}'] = t
    ov.column_dimensions['B'].width = 30
    ov.column_dimensions['C'].width = 14
    ov.column_dimensions['D'].width = 60
    ch = BarChart()
    ch.type = 'bar'
    ch.title = 'Recruitment funnel'
    ch.y_axis.title = None
    ch.add_data(Reference(ov, min_col=3, min_row=6, max_row=13), titles_from_data=True)
    ch.set_categories(Reference(ov, min_col=2, min_row=7, max_row=13))
    ch.x_axis.scaling.orientation = 'maxMin'
    ch.legend = None
    ch.height, ch.width = 7.5, 14
    ov.add_chart(ch, 'H5')
    wb.save(ROOT / 'tracker.xlsx')


if __name__ == '__main__':
    pubs = build_pages()
    build_xlsx()
    print(f'Built map.html ({len(pubs)} papers), tracker.html and tracker.xlsx')
