"""Savings to checking transfer calculator.

Four inputs, one answer. Every derived cell is a formula so she can click it
and read the bar. The transfer is rounded UP so the savings balance lands on
a round thousand, which is the safe direction: a little more goes across than
the minimum, never less.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

MONEY = '#,##0.00'

wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'Transfer'

INPUT = PatternFill('solid', fgColor='FFF2CC')
ANSWER = PatternFill('solid', fgColor='D9EAD3')
HEADFILL = PatternFill('solid', fgColor='1F3864')
thin = Side(style='thin', color='BFBFBF')
box = Border(left=thin, right=thin, top=thin, bottom=thin)

ws.column_dimensions['A'].width = 3
ws.column_dimensions['B'].width = 52
ws.column_dimensions['C'].width = 18
ws.column_dimensions['D'].width = 46

def label(cell, text, bold=False, size=11):
    ws[cell] = text
    ws[cell].font = Font(bold=bold, size=size)

# ---------------------------------------------------------------- title
label('B2', 'Savings to Checking Transfer', True, 16)
label('B3', 'Type over the four yellow cells. Everything else works itself out.')
ws['B3'].font = Font(italic=True, size=10, color='666666')

# ---------------------------------------------------------------- answer
label('B5', 'TRANSFER THIS AMOUNT FROM SAVINGS TO CHECKING', True, 12)
ws['C5'] = '=C22'
ws['C5'].number_format = MONEY
ws['C5'].font = Font(bold=True, size=16, color='1F3864')
for c in ('B5', 'C5'):
    ws[c].fill = ANSWER
    ws[c].border = box
ws.row_dimensions[5].height = 30
ws['C5'].alignment = Alignment(horizontal='right', vertical='center')
ws['B5'].alignment = Alignment(vertical='center')

label('B6', 'Savings balance after the transfer')
ws['C6'] = '=C23'
label('B7', 'Checking balance once everything is paid')
ws['C7'] = '=C25'
for r in (6, 7):
    ws['C%d' % r].number_format = MONEY
    ws['C%d' % r].font = Font(bold=True)

# ---------------------------------------------------------------- inputs
label('B10', 'WHAT YOU TYPE IN', True, 12)
ws['B10'].fill = HEADFILL
ws['C10'].fill = HEADFILL
ws['B10'].font = Font(bold=True, size=12, color='FFFFFF')

inputs = [
    (11, 'Checking account balance right now', 3412.88,
     'What the bank shows today, before any transfer.'),
    (12, 'Payments you have to make', 48600.00,
     'Everything going out of the checking account.'),
    (13, 'Buffer to leave in the checking account', 20000.00,
     'Your 20k floor. Change it if the floor changes.'),
    (14, 'Savings account balance right now', 162345.10,
     'What the savings account shows today.'),
    (15, 'Round the savings balance down to the nearest', 1000.00,
     'Put 1000 for a round thousand. 500 or 100 also work.'),
]
for r, text, value, note in inputs:
    label('B%d' % r, text)
    ws['C%d' % r] = value
    ws['C%d' % r].number_format = MONEY
    ws['C%d' % r].fill = INPUT
    ws['C%d' % r].font = Font(bold=True)
    ws['C%d' % r].border = box
    ws['D%d' % r] = note
    ws['D%d' % r].font = Font(italic=True, size=10, color='666666')

# ---------------------------------------------------------------- working
label('B18', 'HOW IT GETS THERE', True, 12)
ws['B18'].fill = HEADFILL
ws['C18'].fill = HEADFILL
ws['B18'].font = Font(bold=True, size=12, color='FFFFFF')

rows = [
    (19, 'Checking account needs to hold', '=C12+C13',
     'The payments plus the buffer.'),
    (20, 'Short by', '=MAX(0,C19-C11)',
     'The least you could get away with transferring.'),
    (21, 'Savings if you moved only that', '=C14-C20', ''),
    (22, 'Transfer, rounded so savings lands on a round number',
     '=IF(C20=0,0,ROUND(C14-FLOOR(C14-C20,C15),2))',
     'This is the answer at the top.'),
    (23, 'Savings balance after the transfer', '=C14-C22', ''),
    (24, 'Checking balance after the transfer', '=C11+C22', ''),
    (25, 'Checking balance once the payments go out', '=C24-C12', ''),
    (26, 'Left over on top of the buffer', '=C25-C13',
     'This is the rounding, sitting in checking.'),
]
for r, text, formula, note in rows:
    label('B%d' % r, text)
    ws['C%d' % r] = formula
    ws['C%d' % r].number_format = MONEY
    if note:
        ws['D%d' % r] = note
        ws['D%d' % r].font = Font(italic=True, size=10, color='666666')
ws['C22'].font = Font(bold=True)
ws['C23'].font = Font(bold=True)

# ---------------------------------------------------------------- checks
label('B29', 'CHECKS', True, 12)
ws['B29'].fill = HEADFILL
ws['C29'].fill = HEADFILL
ws['B29'].font = Font(bold=True, size=12, color='FFFFFF')

label('B30', 'Savings ends on a round number')
ws['C30'] = ('=IF(C22=0,"Nothing to move",'
             'IF(MOD(ROUND(C23,2),C15)=0,"Yes","No"))')
label('B31', 'Buffer still intact after paying')
ws['C31'] = '=IF(C25>=C13,"Yes","NO, short by "&TEXT(C13-C25,"#,##0.00"))'
label('B32', 'Enough in savings to cover the transfer')
ws['C32'] = '=IF(C22<=C14,"Yes","NO, savings is short by "&TEXT(C22-C14,"#,##0.00"))'
for r in (30, 31, 32):
    ws['C%d' % r].font = Font(bold=True)
    ws['C%d' % r].alignment = Alignment(horizontal='left')

# ---------------------------------------------------------------- notes
label('B35', 'A note on the rounding', True)
for i, line in enumerate([
    'The transfer is rounded up, not down. That lands the savings balance on a '
    'round number and leaves the extra few hundred sitting in checking.',
    'So you always move a little more than the bare minimum, never less. The '
    'buffer cannot end up short because of the rounding.',
    'If the checking account already holds the payments plus the buffer, the '
    'transfer comes out as nil and nothing moves.',
]):
    ws['B%d' % (36 + i)] = line
    ws['B%d' % (36 + i)].font = Font(size=10, color='444444')

ws.sheet_view.showGridLines = False
out = '/home/user/Claude/cash/Savings to Checking Transfer.xlsx'
wb.save(out)
print('written', out)
