"""Opens the workbook, changes the yellow cells, lets LibreOffice recalculate, and compares it with plain Python."""
import pathlib, shutil, subprocess
import pytest
from openpyxl import load_workbook

BOOK = pathlib.Path(__file__).parents[1] / 'chama-calculator.xlsx'


def by_hand(members, payment, saver, borrower, quit_rate):
    out = []
    for turn in range(1, members + 1):
        balance = 0
        for month in range(1, members + 1):
            balance *= (1 + (saver if balance > 0 else borrower)) ** (1 / 12)
            balance += payment - (payment * members if month == turn else 0)
        lost = sum(payment * (1 - (1 - quit_rate) ** (turn - earlier)) for earlier in range(1, turn))
        fair = sum(payment * (1 + saver) ** ((turn - m) / 12) if m <= turn else payment * (1 + borrower) ** ((turn - m) / 12) for m in range(1, members + 1))
        out.append((-lost, -balance, fair))
    return out


@pytest.mark.skipif(not shutil.which('soffice'), reason='needs LibreOffice')
@pytest.mark.parametrize('inputs', [(12, 10_000, .1198, .1659, .01), (8, 5_000, .08, .14, .03), (20, 2_500, .05, .20, 0), (2, 1_000, 0, 0, .5)])
def test_against_python(inputs, tmp_path):
    book = load_workbook(BOOK)
    for row, v in enumerate(inputs, 4):
        book['Chama'][f'D{row}'] = v
    book.save(tmp_path / 'in.xlsx')
    subprocess.run(['soffice', f'-env:UserInstallation=file://{tmp_path}/lo', '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', tmp_path / 'out', tmp_path / 'in.xlsx'],
                   check=True, capture_output=True, timeout=90)
    ws = load_workbook(tmp_path / 'out' / 'in.xlsx', data_only=True)['Chama']
    want = by_hand(*inputs)
    for turn, (lost, worth, fair) in enumerate(want, 1):
        r = 14 + turn
        assert [ws[f'{c}{r}'].value for c in 'CDH'] == pytest.approx([lost, worth, fair], abs=.01)
        assert ws[f'F{r}'].value == pytest.approx(lost + worth, abs=.01)
    assert ws[f'D{15 + inputs[0]}'].value in (None, '')            # rows past the last member stay empty
    assert ws['D11'].value == max([t for t, w in enumerate(want, 1) if w[1] > 0], default=0)


def test_no_result_was_typed_in():
    ws = load_workbook(BOOK)['Chama']
    assert all(str(ws[f'{c}{r}'].value).startswith('=') for c in 'CDEFGH' for r in range(15, 35))
