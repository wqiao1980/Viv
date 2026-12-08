#!/usr/bin/env python3
"""
fill_unitstress.py  -  normal Python 3 with openpyxl (not Abaqus Python)

Reads <odb>_modes.csv written by odb_extract_modes.py and fills UnitStress_Calculator.xlsx:
    Inputs!D4:D7            E, Ds, t, D        (from --fatfree MAIN, or --E --Ds --t --D)
    <IL1..CF4>!C2, E2       frequency, ODB mode number
    <IL1..CF4>!A8:D...      node, s (arc length, m), U (U2 for IL / U3 for CF), SK (SK1 / SK2)
Formulas are untouched; Excel recalculates them on opening.

Choosing the modes (the csv may hold more than 4 IL and 4 CF modes, e.g. extracted with
--nil 8 --ncf 8):
    --il 2,4,6,9      ODB mode numbers for IL1..IL4, in that order
    --cf 1,3,5,8      ODB mode numbers for CF1..CF4
    If --il / --cf is not given and the csv has more than 4 modes of that type, the script
    lists them and asks you to type the mode numbers. Press Enter to take the first 4.
    --auto            never ask; take the first 4 IL and first 4 CF by frequency.
    --window 40,90    only modes whose peak (largest U2 for IL, U3 for CF) lies in this arc-length
                      range s (m) along the model - i.e. modes of the span you are interested in.
    --xwindow a,b     same, using the node x coordinate instead (e.g. KP if the model x is KP).
    When asking, the list shows each mode's peak node, s and x so you can pick the span's modes.
A mode classed CF can be put on an IL sheet (or the reverse) if you ask for it; the script
warns and uses the sheet's components (U2/SK1 on IL sheets, U3/SK2 on CF sheets).

    python fill_unitstress.py span23_modes.csv UnitStress_Calculator.xlsx span23_unitstress.xlsx ^
           --fatfree Operation_span_no_23_P30_fatf.xlsm --il 2,4,6,9 --cf 1,3,5,8
"""
import argparse, csv, sys, warnings
import openpyxl
warnings.filterwarnings('ignore', module='openpyxl')

IL_SHEETS = ['IL1', 'IL2', 'IL3', 'IL4']
CF_SHEETS = ['CF1', 'CF2', 'CF3', 'CF4']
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


def read_csv(path):
    """{mode_no: dict(type, freq, rows)} keyed by ODB mode number.
    Skips blank or incomplete rows (e.g. trailing ',,,,' lines left after saving in Excel)."""
    modes, skipped = {}, 0
    need = ('type', 'mode', 'freq', 'node', 's', 'U2', 'U3', 'SK1', 'SK2')
    with open(path, newline='', encoding='utf-8-sig') as f:
        rd = csv.DictReader(f)
        rd.fieldnames = [h.strip() for h in (rd.fieldnames or [])]
        miss = [h for h in need if h not in rd.fieldnames]
        if miss:
            sys.exit('%s is missing columns %s. Use the <odb>_modes.csv from odb_extract_modes.py '
                     '(not _modes_summary.csv). Columns found: %s' % (path, miss, rd.fieldnames))
        for r in rd:
            r = dict((k, (v or '').strip()) for k, v in r.items() if k)
            if not r.get('mode') or not r.get('node'):
                skipped += 1
                continue
            try:
                k = int(float(r['mode']))
                float(r['freq']); int(float(r['node']))
            except ValueError:
                skipped += 1
                continue
            d = modes.setdefault(k, dict(type=r['type'].upper(), freq=float(r['freq']), rows=[]))
            d['rows'].append(r)
    if skipped:
        print('  note: skipped %d blank or incomplete rows in %s' % (skipped, path))
    if not modes:
        sys.exit('No mode rows found in %s' % path)
    return modes


def amp(d, comp):
    return max(abs(float(r[comp])) for r in d['rows'])


def peak(d):
    """Row where the mode's own component (U2 for IL, U3 for CF) is largest."""
    comp = 'U2' if d['type'] == 'IL' else 'U3'
    return max(d['rows'], key=lambda r: abs(float(r[comp])))


def in_window(d, win):
    if win is None:
        return True
    key, lo, hi = win
    v = float(peak(d)[key])
    return lo <= v <= hi


def parse_list(txt):
    return [int(v) for v in txt.replace(';', ',').replace(' ', ',').split(',') if v.strip()]


def choose(modes, typ, given, auto, win=None):
    """Return up to 4 ODB mode numbers for the IL or CF sheets."""
    all_type = sorted((k for k in modes if modes[k]['type'] == typ), key=lambda k: modes[k]['freq'])
    of_type = [k for k in all_type if in_window(modes[k], win)]
    if win is not None:
        print('%s: %d of %d modes peak inside %s %.1f-%.1f m' % (typ, len(of_type), len(all_type), win[0], win[1], win[2]))
    if given is not None:
        sel = parse_list(given)
    elif auto or len(of_type) <= 4:
        sel = of_type[:4]
    else:
        print('\n%s modes (%d to choose from, 4 sheets). Peak = where the mode moves most:' % (typ, len(all_type)))
        print('   mode    freq (Hz)    max|U2|      max|U3|     peak node    peak s (m)   peak x (m)  %s'
              % ('in window' if win else ''))
        for k in all_type:
            pk = peak(modes[k])
            print('   %4d   %9.5f   %.4e   %.4e   %9s   %10.1f   %10.1f   %s'
                  % (k, modes[k]['freq'], amp(modes[k], 'U2'), amp(modes[k], 'U3'), pk['node'],
                     float(pk['s']), float(pk['x']), ('yes' if k in of_type else '') if win else ''))
        others = [k for k in modes if modes[k]['type'] != typ]
        if others:
            print('   (%s modes also available: %s)' % ('CF' if typ == 'IL' else 'IL',
                                                     ', '.join(str(k) for k in sorted(others))))
        while True:
            txt = input('Mode numbers for %s1-%s4, comma separated [Enter = %s]: '
                        % (typ, typ, ','.join(str(k) for k in of_type[:4]))).strip()
            if not txt:
                sel = of_type[:4]; break
            try:
                sel = parse_list(txt)
            except ValueError:
                print('  numbers only, e.g. 2,4,6,9'); continue
            bad = [k for k in sel if k not in modes]
            if bad:
                print('  not in the csv: %s' % bad); continue
            break
    bad = [k for k in sel if k not in modes]
    if bad:
        sys.exit('%s modes %s are not in the csv (available: %s)' % (typ, bad, sorted(modes)))
    if len(sel) > 4:
        sys.exit('Only 4 %s sheets; got %d modes: %s' % (typ, len(sel), sel))
    if len(set(sel)) != len(sel):
        sys.exit('%s list repeats a mode: %s' % (typ, sel))
    for k in sel:
        if modes[k]['type'] != typ:
            print('  warning: mode %d is classed %s but goes on a %s sheet; using %s components'
                  % (k, modes[k]['type'], typ, 'U2/SK1' if typ == 'IL' else 'U3/SK2'))
    return sel


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('csv'); ap.add_argument('template'); ap.add_argument('out')
    ap.add_argument('--fatfree')
    ap.add_argument('--il', help='ODB mode numbers for IL1..IL4, e.g. 2,4,6,9')
    ap.add_argument('--cf', help='ODB mode numbers for CF1..CF4, e.g. 1,3,5,8')
    ap.add_argument('--auto', action='store_true', help='do not ask; first 4 of each type')
    ap.add_argument('--window', help='keep only modes whose peak arc length s is in this range, e.g. 40,90')
    ap.add_argument('--xwindow', help='same, using the node x coordinate (e.g. KP), e.g. 3805,3897')
    ap.add_argument('--E', type=float); ap.add_argument('--Ds', type=float)
    ap.add_argument('--t', type=float); ap.add_argument('--D', type=float)
    a = ap.parse_args()

    modes = read_csv(a.csv)
    win = None
    if a.window or a.xwindow:
        lo, hi = sorted(float(v) for v in (a.window or a.xwindow).split(','))
        win = ('s' if a.window else 'x', lo, hi)
    il = choose(modes, 'IL', a.il, a.auto, win)
    cf = choose(modes, 'CF', a.cf, a.auto, win)
    both = set(il) & set(cf)
    if both:
        sys.exit('Mode(s) %s given for both IL and CF' % sorted(both))

    pipe = fatfree_pipe(a.fatfree) if a.fatfree else {}
    for k in ('E', 'Ds', 't', 'D'):
        if getattr(a, k) is not None:
            pipe[k] = getattr(a, k)

    wb = openpyxl.load_workbook(a.template)
    I = wb['Inputs']
    for cell, k in zip(('D4', 'D5', 'D6', 'D7'), ('E', 'Ds', 't', 'D')):
        if k in pipe:
            I[cell] = pipe[k]
    print('\nPipe: E=%s  Ds=%s  t=%s  D=%s' % tuple(I[c].value for c in ('D4', 'D5', 'D6', 'D7')))

    plan = list(zip(IL_SHEETS, il + [None] * 4)) + list(zip(CF_SHEETS, cf + [None] * 4))
    for name, k in plan:
        s = wb[name]
        for r in range(ROW0, ROW0 + MAXROWS):
            for c in range(1, 5):
                s.cell(r, c).value = None
        if k is None:
            s['C2'] = None; s['E2'] = None
            print('  %s: no mode, sheet left empty' % name)
            continue
        d = modes[k]
        if len(d['rows']) > MAXROWS:
            sys.exit('Mode %d has %d nodes; the template holds %d' % (k, len(d['rows']), MAXROWS))
        isil = name.startswith('IL')
        s['C2'] = d['freq']; s['E2'] = k; s['C3'] = 'U2 / SK1' if isil else 'U3 / SK2'
        for i, r in enumerate(d['rows']):
            row = ROW0 + i
            s.cell(row, 1, int(float(r['node'])))
            s.cell(row, 2, float(r['s']))
            s.cell(row, 3, float(r['U2'] if isil else r['U3']))
            sk = float(r['SK1'] if isil else r['SK2'])
            s.cell(row, 4, None if sk != sk else sk)        # leave NaN blank
        print('  %s <- ODB mode %d (%s), f = %.5f Hz, %d nodes' % (name, k, d['type'], d['freq'], len(d['rows'])))

    wb.calculation.fullCalcOnLoad = True
    wb.save(a.out)
    print('Saved %s (formulas recalculate when opened in Excel)' % a.out)


if __name__ == '__main__':
    main()
