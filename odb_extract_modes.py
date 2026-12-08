# -*- coding: utf-8 -*-
"""
odb_extract_modes.py  -  run with Abaqus Python (2.7 or 3.x):

    abaqus python odb_extract_modes.py Operation_span_no_23_P30.odb
    abaqus python odb_extract_modes.py Operation_span_no_23_P30.odb --elset PIPE --nil 4 --ncf 4

For every mode of the frequency step it reads, along the pipe:
    U2, U3      nodal displacement (mode shape)
    SK1, SK2    section curvature, extrapolated to nodes and averaged
                (same as the .rpt "EXTRAPOLATE_COMPUTE_AVERAGE")
and classifies the mode:
    in-line    (IL) if max|U2| > max|U3|
    cross-flow (CF) otherwise
The first --nil IL modes and first --ncf CF modes (by frequency) are kept.

Output (next to the .odb unless --out is given):
    <odb>_modes.csv          one row per node per kept mode:
                             type, slot, mode, freq, node, x, y, z, s, U2, U3, SK1, SK2
    <odb>_modes_summary.csv  every mode: mode, freq, max|U2|, max|U3|, type, slot
Then fill the Excel calculator with fill_unitstress.py (normal Python).
"""
from __future__ import print_function
import sys, os, math, argparse
from odbAccess import openOdb
from abaqusConstants import ELEMENT_NODAL


_warned = set()


def comp_index(field, names, default):
    """Indices of components (e.g. SK1, SK2) in field.data. Labels are read from the
    full field (a getSubset can return an empty label list). Matches 'SK1', 'SK.SK1',
    any case. Falls back to the default positions if the labels are not found."""
    labs = [str(c).upper().split('.')[-1] for c in (field.componentLabels or ())]
    try:
        return tuple(labs.index(n) for n in names)
    except ValueError:
        if field.name not in _warned:
            _warned.add(field.name)
            print('  note: %s component labels are %s; using data positions %s for %s'
                  % (field.name, list(field.componentLabels), default, names))
        return default


def pick_step(odb, name):
    if name:
        return odb.steps[name]
    cand = [odb.steps[k] for k in odb.steps.keys()
            if 'FREQ' in str(odb.steps[k].procedure).upper()]
    if not cand:
        sys.exit('No frequency step in the odb; give --step')
    return cand[-1]


def pick_instance(odb, name):
    insts = odb.rootAssembly.instances
    if name:
        return insts[name.upper()]
    keys = [k for k in insts.keys() if k != 'ASSEMBLY']
    return insts[keys[0]]


def region_elements(odb, inst, elset):
    """Return (region object or None, set of element labels)."""
    if not elset:
        return None, set(e.label for e in inst.elements)
    name = elset.upper()
    if name in inst.elementSets.keys():
        es = inst.elementSets[name]
        return es, set(e.label for e in es.elements)
    if name in odb.rootAssembly.elementSets.keys():
        es = odb.rootAssembly.elementSets[name]
        labs = set()
        for grp in es.elements:                       # one sequence per instance
            for e in grp:
                if e.instanceName == inst.name:
                    labs.add(e.label)
        return es, labs
    sys.exit('Element set %s not found' % elset)


def order_nodes(inst, elabs):
    """Node labels in order along the pipe, following 2-node beam connectivity."""
    adj = {}
    for e in inst.elements:
        if e.label not in elabs:
            continue
        c = e.connectivity
        a, b = c[0], c[-1]
        adj.setdefault(a, set()).add(b)
        adj.setdefault(b, set()).add(a)
    ends = sorted(n for n in adj if len(adj[n]) == 1)
    if len(ends) != 2 or any(len(v) > 2 for v in adj.values()):
        print('  warning: pipe is not a single chain of elements; nodes ordered by label')
        return sorted(adj)
    order, prev, cur = [ends[0]], None, ends[0]
    while True:
        nxt = [n for n in adj[cur] if n != prev]
        if not nxt:
            break
        prev, cur = cur, nxt[0]
        order.append(cur)
    return order


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('odb')
    ap.add_argument('--step', default=None, help='frequency step name (default: last frequency step)')
    ap.add_argument('--instance', default=None)
    ap.add_argument('--elset', default=None, help='pipe element set (default: all elements of the instance)')
    ap.add_argument('--nil', type=int, default=4)
    ap.add_argument('--ncf', type=int, default=4)
    ap.add_argument('--out', default=None)
    a = ap.parse_args()

    odb = openOdb(a.odb, readOnly=True)
    step = pick_step(odb, a.step)
    inst = pick_instance(odb, a.instance)
    reg, elabs = region_elements(odb, inst, a.elset)
    nodes = order_nodes(inst, elabs)
    nset = set(nodes)
    xyz = dict((n.label, n.coordinates) for n in inst.nodes if n.label in nset)
    s, acc = {}, 0.0
    for i, n in enumerate(nodes):
        if i:
            p, q = xyz[nodes[i - 1]], xyz[n]
            acc += math.sqrt(sum((q[k] - p[k]) ** 2 for k in range(3)))
        s[n] = acc
    print('Step %s, instance %s, %d elements, %d nodes, pipe length %.2f m'
          % (step.name, inst.name, len(elabs), len(nodes), acc))

    base = os.path.splitext(a.out or a.odb)[0]
    summ = []
    kept = []                                   # (type, slot, mode, freq, rows)
    nil = ncf = 0
    for fr in step.frames:
        try:
            mode = fr.mode
            freq = fr.frequency
        except Exception:
            continue
        if mode is None or mode < 1:
            continue                            # base state frame
        fo = fr.fieldOutputs
        uf = fo['U']
        iu = comp_index(fo['U'], ('U2', 'U3'), (1, 2))
        U = {}
        for v in uf.values:
            if v.instance is not None and v.instance.name != inst.name:
                continue
            if v.nodeLabel in nset:
                U[v.nodeLabel] = (v.data[iu[0]], v.data[iu[1]])
        mu2 = max(abs(U[n][0]) for n in nodes)
        mu3 = max(abs(U[n][1]) for n in nodes)
        typ = 'IL' if mu2 > mu3 else 'CF'
        slot = ''
        if typ == 'IL' and nil < a.nil:
            nil += 1; slot = 'IL%d' % nil
        elif typ == 'CF' and ncf < a.ncf:
            ncf += 1; slot = 'CF%d' % ncf
        summ.append((mode, freq, mu2, mu3, typ, slot))
        print('  mode %3d  f = %9.5f Hz  max|U2| = %.4e  max|U3| = %.4e  %s %s'
              % (mode, freq, mu2, mu3, typ, slot))
        if slot:
            skf = fo['SK'] if reg is None else fo['SK'].getSubset(region=reg)
            skf = skf.getSubset(position=ELEMENT_NODAL)
            i1, i2 = comp_index(fo['SK'], ('SK1', 'SK2'), (0, 1))
            sm = {}
            for v in skf.values:
                if v.instance is not None and v.instance.name != inst.name:
                    continue
                if v.elementLabel in elabs and v.nodeLabel in nset:
                    t = sm.setdefault(v.nodeLabel, [0.0, 0.0, 0])
                    t[0] += v.data[i1]; t[1] += v.data[i2]; t[2] += 1
            rows = []
            for n in nodes:
                k1, k2, c = sm.get(n, [float('nan'), float('nan'), 1])
                rows.append((n, xyz[n][0], xyz[n][1], xyz[n][2], s[n],
                             U[n][0], U[n][1], k1 / c, k2 / c))
            kept.append((typ, slot, mode, freq, rows))
        if nil >= a.nil and ncf >= a.ncf:
            break

    f1 = base + '_modes.csv'
    with open(f1, 'w') as f:
        f.write('type,slot,mode,freq,node,x,y,z,s,U2,U3,SK1,SK2\n')
        for typ, slot, mode, freq, rows in kept:
            for r in rows:
                f.write('%s,%s,%d,%.8g,%d,%.6f,%.6f,%.6f,%.6f,%.8e,%.8e,%.8e,%.8e\n'
                        % ((typ, slot, mode, freq) + r))
    f2 = base + '_modes_summary.csv'
    with open(f2, 'w') as f:
        f.write('mode,freq,maxU2,maxU3,type,slot\n')
        for r in summ:
            f.write('%d,%.8g,%.6e,%.6e,%s,%s\n' % r)
    odb.close()
    print('Kept %d IL and %d CF modes' % (nil, ncf))
    print('Wrote %s\n      %s' % (f1, f2))


if __name__ == '__main__':
    main()
