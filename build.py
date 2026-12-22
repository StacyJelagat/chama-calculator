"""Builds chama-calculator.xlsx. Every result in it is a live formula; this script only lays them out."""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

MAX = 20
NAMES = ['Achieng', 'Barasa', 'Chebet', 'Daudi', 'Esther', 'Farida', 'Gitau', 'Halima', 'Ian', 'Jepkosgei', 'Kamau', 'Lilian']
F = lambda **k: Font(name='Arial', size=k.pop('size', 11), **k)
INPUT, HEAD, NOTE = PatternFill('solid', fgColor='FFFF00'), PatternFill('solid', fgColor='17110F'), F(color='665B57', size=10)
KES, PCT = '#,##0;(#,##0);-', '0.0%'
THIN = Border(bottom=Side(style='thin', color='E4DEDB'))


def put(ws, at, value, font=None, fmt=None, fill=None, align=None):
    c = ws[at]
    c.value, c.font = value, font or F()
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    if align: c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
    return c


def heads(ws, row, names, first=1):
    for i, n in enumerate(names):
        put(ws, f'{L(first + i)}{row}', n, F(bold=True, color='FFFFFF'), fill=HEAD, align='center')
    ws.row_dimensions[row].height = 48


wb = Workbook()

# ---------------------------------------------------------------- 1. the page people use
ws = wb.active; ws.title = 'Chama'
put(ws, 'A1', 'What is each turn worth?', F(bold=True, size=20))
put(ws, 'A2', 'Change the yellow cells. Everything else works itself out. The names and amounts here are an example.', NOTE)
inputs = [('Members (2 to 20)', 12, '0', 'One turn each, one turn a month'),
          ('Each member pays, a month (KES)', 10000, '#,##0', ''),
          ('Bank pays savers, a year', .1198, PCT, "Kenya's 2024 average. Source: World Bank, FR.INR.DPST"),
          ('Bank charges borrowers, a year', .1659, PCT, "Kenya's 2024 average. Source: World Bank, FR.INR.LEND"),
          ('Chance a member quits after their turn, each month', .01, PCT, 'A guess: use what you know about your group. 0% = everybody always pays')]
for r, (name, v, fmt, note) in enumerate(inputs, 4):
    put(ws, f'A{r}', name); put(ws, f'D{r}', v, F(color='0000FF', bold=True), fmt, INPUT, 'right'); put(ws, f'E{r}', note and '  ' + note, NOTE)
rules = [('D4', 'whole', '2', str(MAX)), ('D5', 'decimal', '1', '10000000'), ('D6', 'decimal', '0', '1'), ('D7', 'decimal', '0', '1'), ('D8', 'decimal', '0', '1')]
for cell, kind, lo, hi in rules:
    dv = DataValidation(type=kind, operator='between', formula1=lo, formula2=hi, showErrorMessage=True, error=f'Please enter a number from {lo} to {hi}.')
    ws.add_data_validation(dv); dv.add(cell)

put(ws, 'A10', 'The pot each month (KES)', F(bold=True)); put(ws, 'D10', '=D4*D5', F(bold=True), KES)
put(ws, 'A11', 'The last turn that beats the bank', F(bold=True)); put(ws, 'D11', f'=SUMPRODUCT(MAX((D15:D{14 + MAX}<>"")*(E15:E{14 + MAX}="yes")*A15:A{14 + MAX}))', F(bold=True), '0')
put(ws, 'A12', 'A fair pot for each turn needs, in total (KES)', F(bold=True)); put(ws, 'D12', f'=SUM(H15:H{14 + MAX})', F(bold=True), KES)
put(ws, 'E12', '=IF(D12<=D4*D10,"  The group collects enough to do it, with "&TEXT(D4*D10-D12,"#,##0")&" left to share","  The group does not collect enough to do it")', NOTE)

heads(ws, 14, ['Turn', 'Member', 'Likely lost to people quitting', 'Worth, against a bank', 'Beats the bank?', 'Worth, after both', '', 'Fair pot for this turn'])
for r in range(15, 15 + MAX):
    k = r - 14
    on = f'A{r}<=$D$4'
    put(ws, f'A{r}', k, align='center')
    put(ws, f'B{r}', NAMES[k - 1] if k <= len(NAMES) else None, F(color='0000FF'), fill=INPUT)
    put(ws, f'C{r}', f'=IF({on},-$D$5*IF($D$8=0,0,(A{r}-1)-(1-$D$8)*(1-(1-$D$8)^(A{r}-1))/$D$8),"")', fmt=KES)
    put(ws, f'D{r}', f"=IF({on},-INDEX(Bank!$B$5:${L(1 + MAX)}${4 + MAX},$D$4,A{r}),\"\")", F(color='008000'), KES)
    put(ws, f'E{r}', f'=IF({on},IF(D{r}>0,"yes","no"),"")', align='center')
    put(ws, f'F{r}', f'=IF({on},C{r}+D{r},"")', F(bold=True), KES)
    put(ws, f'G{r}', f'=IF({on},REPT("█",ROUND(ABS(F{r})/$D$10*60,0)),"")', F(size=9, color='0A9187'))
    put(ws, f'H{r}', f'=IF({on},IF($D$6=0,A{r}*$D$5,$D$5*((1+$D$6)^(A{r}/12)-1)/((1+$D$6)^(1/12)-1))'
                     f'+IF($D$7=0,($D$4-A{r})*$D$5,$D$5*(1-(1+$D$7)^(-($D$4-A{r})/12))/((1+$D$7)^(1/12)-1)),"")', fmt=KES)
    for c in 'ABCDEFGH': ws[f'{c}{r}'].border = THIN
from openpyxl.formatting.rule import FormulaRule
ws.conditional_formatting.add(f'F15:G{14 + MAX}', FormulaRule(formula=[f'AND(ISNUMBER($F15),$F15<0)'], font=Font(color='D92D17')))
ws.conditional_formatting.add(f'A15:B{14 + MAX}', FormulaRule(formula=['$A15>$D$4'], font=Font(color='FFFFFF'), fill=PatternFill('solid', bgColor='FFFFFF')))
for c, w in zip('ABCDEFGH', (9, 18, 20, 17, 13, 15, 26, 17)): ws.column_dimensions[c].width = w
ws.freeze_panes = 'A15'

# ---------------------------------------------------------------- 2. who has paid
pay = wb.create_sheet('Payments')
put(pay, 'A1', 'Who has paid?', F(bold=True, size=20))
put(pay, 'A2', 'Type what each member paid, each month. Red means short. The amounts here are an example.', NOTE)
put(pay, 'A3', 'Months collected so far'); put(pay, 'C3', 4, F(color='0000FF', bold=True), '0', INPUT)
heads(pay, 5, ['Turn', 'Member', 'Still owes', *(f'Month {m}' for m in range(1, MAX + 1))])
for r in range(6, 6 + MAX):
    k = r - 5
    put(pay, f'A{r}', k, align='center'); put(pay, f'B{r}', f'=IF(AND(A{r}<=Chama!$D$4,Chama!B{r + 9}<>""),Chama!B{r + 9},"")', F(color='008000'))
    put(pay, f'C{r}', f'=IF(A{r}<=Chama!$D$4,MAX(0,$C$3*Chama!$D$5-SUM(D{r}:{L(3 + MAX)}{r})),"")', F(bold=True), KES)
    for m in range(1, MAX + 1):
        paid = (5000 if (k, m) == (2, 4) else 10000) if k <= 12 and m <= 4 else None
        put(pay, f'{L(3 + m)}{r}', paid, F(color='0000FF'), KES)
put(pay, f'B{6 + MAX}', 'Collected', F(bold=True)); put(pay, f'C{6 + MAX}', f'=SUM(C6:C{5 + MAX})', F(bold=True), KES)
for m in range(1, MAX + 1): put(pay, f'{L(3 + m)}{6 + MAX}', f'=SUM({L(3 + m)}6:{L(3 + m)}{5 + MAX})', F(bold=True), KES)
last = f'{L(3 + MAX)}{5 + MAX}'
pay.conditional_formatting.add(f'D6:{last}', FormulaRule(formula=['AND($A6<=Chama!$D$4,COLUMN()-3<=$C$3,D6<Chama!$D$5)'], fill=PatternFill('solid', bgColor='F7B3A8')))
pay.conditional_formatting.add(f'D6:{last}', FormulaRule(formula=['AND($A6<=Chama!$D$4,COLUMN()-3<=Chama!$D$4)'], fill=PatternFill('solid', bgColor='FFFFCC')))
pay.column_dimensions['B'].width, pay.column_dimensions['C'].width = 18, 13
for m in range(1, MAX + 1): pay.column_dimensions[L(3 + m)].width = 10
pay.freeze_panes = 'D6'

# ---------------------------------------------------------------- 3. the working
bank = wb.create_sheet('Bank')
put(bank, 'A1', 'The working: the same thing done at a bank', F(bold=True, size=20))
put(bank, 'A2', 'Each column is one turn. Pay in every month, take out the pot in your month. Above zero earns the saving rate; below zero pays the borrowing rate.', NOTE)
heads(bank, 4, ['Month', *(f'Turn {t}' for t in range(1, MAX + 1))]); bank.row_dimensions[4].height = 20
for m in range(1, MAX + 1):
    r = m + 4
    put(bank, f'A{r}', m, align='center')
    for t in range(1, MAX + 1):
        c = L(1 + t); before = f'{c}{r - 1}'
        grown = '0' if m == 1 else f'{before}*(1+IF({before}>0,Chama!$D$6,Chama!$D$7))^(1/12)'
        put(bank, f'{c}{r}', f'=IF(AND($A{r}<=Chama!$D$4,{t}<=Chama!$D$4),{grown}+Chama!$D$5-IF($A{r}={t},Chama!$D$10,0),"")', fmt=KES)
for t in range(1, MAX + 1): bank.column_dimensions[L(1 + t)].width = 11
bank.freeze_panes = 'B5'

for s in wb: s.sheet_view.showGridLines = False
ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save('chama-calculator.xlsx')
