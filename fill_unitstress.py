#!/usr/bin/env python3
"""
fill_unitstress.py  -  normal Python 3 with openpyxl (not Abaqus Python)

Reads <odb>_modes.csv written by odb_extract_modes.py and fills UnitStress_Calculator.xlsx:
    Inputs!D4:D7            E, Ds, t, D        (from --fatfree MAIN, or --E --Ds --t --D)
    <IL1..CF4>!C2, E2       frequency, ODB mode number
    <IL1..CF4>!A8:D...      node, s (arc length, m), U (U2 for IL / U3 for CF), SK (SK1 / SK2)
Formulas are untouched; Excel recalculates them on opening.

    python fill_unitstress.py Operation_span_no_23_P30_modes.csv UnitStress_Calculator.xlsx ^
           span23_unitstress.xlsx --fatfree Operation_span_no_23_P30_fatf.xlsm
"""
import argparse, csv, sys, warnings
import openpyxl
warnings.filterwarnings('ignore', module='openpyxl')

SHEETS = ['IL1', 'IL2', 'IL3', 'IL4', 'CF1', 'CF2', 'CF3', 'CF4']
ROW0, MAXROWS = 8, 1000


def label_right(ws, label):
    for row in ws.iter_rows(min_row=1, max_row=80, max_col=20):
        for c in row:
            if isinstance(c.value, str) and c.value.strip() == label:
                return ws.cell(c.row, c.column + 1).value
    return None


def fatfree_pipe(path):
    m = openpyxl.load_workbook(path, data_only=True)['MAIN']
    E, Ds, t = label_right(m, 'E [N/m2]'), label_right(m, 'Ds'), label_right(m, 'tsteel')
    tc, tcon = label_right(m, 'tcoating') or 0.0, label_right(m, 'tconcrete') or 0.0
    return dict(E=float(E), Ds=float(Ds), t=float(t), D=float(Ds) + 2 * (float(tc) + float(tcon)))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('csv'); ap.add_argument('template'); ap.add_argument('out')
    ap.add_argument('--fatfree')
    ap.add_argument('--E', type=float); ap.add_argument('--Ds', type=float)
    ap.add_argument('--t', type=float); ap.add_argument('--D', type=float)
    a = ap.parse_args()

    modes = {}
    with open(a.csv) as f:
        for r in csv.DictReader(f):
            d = modes.setdefault(r['slot'], dict(mode=int(r['mode']), freq=float(r['freq']), rows=[]))
            d['rows'].append(r)
    if not modes:
        sys.exit('No modes in %s' % a.csv)

    pipe = fatfree_pipe(a.fatfree) if a.fatfree else {}
    for k in ('E', 'Ds', 't', 'D'):
        if getattr(a, k) is not None:
            pipe[k] = getattr(a, k)

    wb = openpyxl.load_workbook(a.template)
    I = wb['Inputs']
    for cell, k in zip(('D4', 'D5', 'D6', 'D7'), ('E', 'Ds', 't', 'D')):
        if k in pipe:
            I[cell] = pipe[k]
    print('Pipe: E=%s  Ds=%s  t=%s  D=%s' % tuple(I[c].value for c in ('D4', 'D5', 'D6', 'D7')))

    for name in SHEETS:
        s = wb[name]
        for r in range(ROW0, ROW0 + MAXROWS):
            for c in range(1, 5):
                s.cell(r, c).value = None
        if name not in modes:
            s['C2'] = None; s['E2'] = None
            print('  %s: no mode in the csv, sheet left empty' % name)
            continue
        d = modes[name]
        if len(d['rows']) > MAXROWS:
            sys.exit('%s has %d nodes; the template holds %d' % (name, len(d['rows']), MAXROWS))
        il = name.startswith('IL')
        s['C2'] = d['freq']; s['E2'] = d['mode']; s['C3'] = 'U2 / SK1' if il else 'U3 / SK2'
        for i, r in enumerate(d['rows']):
            row = ROW0 + i
            s.cell(row, 1, int(r['node']))
            s.cell(row, 2, float(r['s']))
            s.cell(row, 3, float(r['U2'] if il else r['U3']))
            sk = float(r['SK1'] if il else r['SK2'])
            s.cell(row, 4, None if sk != sk else sk)        # leave NaN blank
        print('  %s <- ODB mode %d, f = %.5f Hz, %d nodes' % (name, d['mode'], d['freq'], len(d['rows'])))

    wb.calculation.fullCalcOnLoad = True
    wb.save(a.out)
    print('Saved %s (formulas recalculate when opened in Excel)' % a.out)


if __name__ == '__main__':
    main()
