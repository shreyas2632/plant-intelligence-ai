#!/usr/bin/env python3
"""Works out the measures of the Power BI model without Power BI: a small calculator for the part of DAX that powerbi_build.py uses.

  python3 code/powerbi_check.py                 every measure against the MIS and Finance engine, for four periods

It reads the CSV files and the DAX text itself, so a wrong formula, table or relationship shows up here. It is a check, not Power BI.
"""
import csv, datetime as dt, re, sys
from pathlib import Path
import mis as M, powerbi as P, powerbi_build as B, figures as G
TOK = re.compile(r"\s*(?:(\d+\.?\d*)|\"((?:[^\"]|\"\")*)\"|'([^']+)'\s*\[([^\]]+)\]|([A-Za-z_]\w*)\s*\[([^\]]+)\]|\[([^\]]+)\]|'([^']+)'|([A-Za-z_]\w*)|(<=|>=|<>|&&|\|\||[-+*/&=<>(){},]))")
def tokens(s):
    i, out = 0, []
    while s[i:].strip():
        m = TOK.match(s, i)
        if not m: raise SyntaxError(s[i:i + 40])
        g = m.groups(); i = m.end()
        out.append(('n', float(g[0])) if g[0] else ('s', g[1].replace('""', '"')) if g[1] is not None else ('c', (g[2], g[3])) if g[2] else ('c', (g[4], g[5])) if g[4] else ('m', g[6]) if g[6] else ('t', g[7]) if g[7] else ('w', g[8]) if g[8] else ('o', g[9]))
    return out + [('end', None)]
class Parse:
    """DAX text to nested tuples."""
    LEVEL = [('||',), ('&&',), ('=', '<>', '<', '>', '<=', '>=', 'IN'), ('&',), ('+', '-'), ('*', '/')]
    def __init__(s, text): s.t = tokens(text); s.i = 0; s.tree = s.block(); assert s.t[s.i][0] == 'end', s.t[s.i]
    def peek(s, v): return s.t[s.i][1] == v and s.t[s.i][0] in 'ow'
    def take(s, v=None):
        x = s.t[s.i]
        if v and not s.peek(v): raise SyntaxError(f'{v} expected, {x} found')
        s.i += 1; return x
    def block(s):
        v = []
        while s.peek('VAR'): s.take(); n = s.take()[1]; s.take('='); v.append((n, s.level(0)))
        if v: s.take('RETURN'); return ('var', v, s.level(0))
        return s.level(0)
    def level(s, k):
        if k == len(s.LEVEL): return s.unary()
        a = s.level(k + 1)
        while s.t[s.i][0] in 'ow' and s.t[s.i][1] in s.LEVEL[k]:
            o = s.take()[1]
            if o == 'IN':
                s.take('{'); v = [s.level(0)]
                while s.peek(','): s.take(); v.append(s.level(0))
                s.take('}'); a = ('in', a, v)
            else: a = ('op', o, a, s.level(k + 1))
        return a
    def unary(s):
        if s.peek('-'): s.take(); return ('neg', s.unary())
        if s.peek('NOT'): s.take(); return ('not', s.unary())
        k, v = s.take()
        if k == 'n' or k == 's': return ('lit', v)
        if k == 'c': return ('col', v)
        if k == 'm': return ('measure', v)
        if k == 't': return ('table', v)
        if v == '(': x = s.level(0); s.take(')'); return x
        if k == 'w':
            if not s.peek('('): return ('name', v)
            s.take('('); a = []
            while not s.peek(')'):
                a.append(s.level(0))
                if s.peek(','): s.take()
            s.take(')'); return ('call', v.upper(), a)
        raise SyntaxError(v)
def number(v, f):
    if v is None: return ''
    if isinstance(v, dt.date): return v.strftime(f.replace('dd', '%d').replace('mmm', '%b').replace('yyyy', '%Y'))
    d = len(f.rstrip('%').split('.')[1]) if '.' in f else 0; x = v * 100 if f.endswith('%') else v; t = f'{x:{"," if "," in f else ""}.{d}f}'; return (t[1:] if t[0] == '-' and not float(t.replace(',', '')) else t) + ('%' if f.endswith('%') else '')
class Model:
    def __init__(s, data):
        s.T = {}; s.memo = {}; s.trees = {}; kinds = {}
        for p in sorted(Path(data).glob('*.csv')):
            if p.stem.startswith('building_'): continue
            with open(p, newline='', encoding='utf-8') as f: r = list(csv.reader(f))
            s.T[p.stem] = {c: [s.kind(c, x[i]) for x in r[1:]] for i, c in enumerate(r[0])}
        s.size = {t: len(next(iter(c.values()))) for t, c in s.T.items()}; s.rel = {}
        for a, b, e, f in B.RELATIONS: s.rel.setdefault(a, []).append((b, e, f))
    TEXT = {'Month', 'Quarter', 'Order', 'Batch'}
    def kind(s, c, v):
        if v == '': return None
        if c == 'Date' or c in ('Month Start', 'Due Date', 'Data Until'): return dt.date.fromisoformat(v)
        try: return v if c in s.TEXT else float(v)
        except ValueError: return v
    def rows(s, t, ctx):
        """Row numbers of a table that a filter leaves. ctx: ((table, column), allowed values) pairs."""
        key = (t, ctx)
        if key in s.memo: return s.memo[key]
        keep = range(s.size[t]); one = [(s.T[t][c], v) for (a, c), v in ctx if a == t]
        for b, e, f in s.rel.get(t, []):
            if t == 'Periods': continue
            if s.touched(e, ctx): dim = s.rows(e, ctx); col = s.T[e][f]; one.append((s.T[t][b], frozenset(col[i] for i in dim)))
        if t == 'Date' and any(a == 'Periods' for (a, _), _ in ctx): one.append((s.T[t]['Date'], frozenset(s.T['Periods']['Date'][i] for i in s.rows('Periods', ctx))))
        for col, v in one: keep = [i for i in keep if col[i] in v]
        s.memo[key] = keep; return keep
    def touched(s, t, ctx): return any(a == t or a == 'Periods' and t == 'Date' for (a, _), _ in ctx)
    def values(s, t, c, ctx): col = s.T[t][c]; return sorted({col[i] for i in s.rows(t, ctx)}, key=lambda v: (v is None, v))
    def measure(s, n, ctx=()):
        ctx = tuple(sorted(dict(ctx).items())); k = ('m', n, ctx)
        if k not in s.memo:
            if n not in s.trees: s.trees[n] = Parse(B.ALL[n][1]).tree
            s.memo[k] = s.ev(s.trees[n], ctx, {}, {})
        return s.memo[k]
    # row: the current row of an iterator, as {(table, column): value} or {table: row number}
    def ev(s, x, ctx, var, row):
        k = x[0]; e = lambda y: s.ev(y, ctx, var, row)
        if k == 'lit': return x[1]
        if k == 'name': return var[x[1]] if x[1] in var else x[1]
        if k == 'var':
            var = dict(var)
            for n, y in x[1]: var[n] = s.ev(y, ctx, var, row)
            return s.ev(x[2], ctx, var, row)
        if k == 'measure': return s.measure(x[1], s.enter(ctx, row))
        if k == 'col':
            if x[1] in row: return row[x[1]]
            if x[1][0] in row: return s.T[x[1][0]][x[1][1]][row[x[1][0]]]
            raise ValueError(f'column {x[1]} without a row')
        if k == 'neg': v = e(x[1]); return None if v is None else -v
        if k == 'not': return not e(x[1])
        if k == 'in': return e(x[1]) in [e(y) for y in x[2]]
        if k == 'op':
            o = x[1]
            if o == '&&': return bool(e(x[2])) and bool(e(x[3]))
            if o == '||': return bool(e(x[2])) or bool(e(x[3]))
            a, b = e(x[2]), e(x[3])
            if o == '&': return ('' if a is None else str(a)) + ('' if b is None else str(b))
            if o in '+-': return None if a is None and b is None else (a or 0) + (b or 0) * (1 if o == '+' else -1)
            if o == '*': return None if a is None or b is None else a * b
            if o == '/': return None if a is None else a / b
            z = lambda p, q: (type(q)() if not isinstance(q, dt.date) else dt.date.min) if p is None and q is not None else p
            a, b = z(a, b), z(b, a); return {'=': a == b, '<>': a != b, '<': lambda: a < b, '>': lambda: a > b, '<=': lambda: a <= b, '>=': lambda: a >= b}[o] if o in ('=', '<>') else {'<': a < b, '>': a > b, '<=': a <= b, '>=': a >= b}[o] if None not in (a, b) else False
        return s.call(x[1], x[2], ctx, var, row)
    def enter(s, ctx, row):
        """A measure inside an iterator sees the row as a filter."""
        c = dict(ctx)
        for k, v in row.items():
            if isinstance(k, tuple): c[k] = frozenset([v]) & c.get(k, frozenset([v]))
        return tuple(sorted(c.items()))
    def table(s, x, ctx, var, row):
        """Rows of a table expression, as row contexts."""
        if x[0] == 'table' or x[0] == 'name' and x[1] in s.T: return [{x[1]: i} for i in s.rows(x[1], ctx)]
        f, a = x[1], x[2]
        if f == 'VALUES': t, c = a[0][1]; return [{(t, c): v} for v in s.values(t, c, ctx)]
        if f == 'FILTER': return [r for r in s.table(a[0], ctx, var, row) if s.ev(a[1], ctx, var, {**row, **r})]
        if f == 'TOPN':
            q = [(s.ev(a[2], ctx, var, {**row, **r}), r) for r in s.table(a[1], ctx, var, row)]; down = len(a) < 4 or a[3][1] == 'DESC'; q.sort(key=lambda z: z[0] or 0, reverse=down); n = int(s.ev(a[0], ctx, var, row)); return [r for v, r in q if len(q) <= n or (v or 0) == (q[n - 1][0] or 0) or q.index((v, r)) < n]
        raise NotImplementedError(f)
    def call(s, f, a, ctx, var, row):
        e = lambda y: s.ev(y, ctx, var, row)
        if f in ('SUM', 'MAX', 'MIN', 'AVERAGE', 'DISTINCTCOUNT') and a[0][0] == 'col' and len(a) == 1:
            t, c = a[0][1]; col = s.T[t][c]; v = [col[i] for i in s.rows(t, ctx)]; w = [z for z in v if z is not None]
            return (len(set(v)) or None) if f == 'DISTINCTCOUNT' else None if not w else sum(w) if f == 'SUM' else sum(w) / len(w) if f == 'AVERAGE' else max(w) if f == 'MAX' else min(w)
        if f in ('MIN', 'MAX'): p, q = (e(y) or 0 for y in a); return min(p, q) if f == 'MIN' else max(p, q)
        if f == 'DIVIDE': p, q = e(a[0]), e(a[1]); return None if p is None or not q else p / q
        if f == 'IF': return e(a[1]) if e(a[0]) else e(a[2]) if len(a) > 2 else None
        if f == 'TRUE': return True
        if f == 'SWITCH':
            v = e(a[0]); r = a[1:]
            for i in range(0, len(r) - 1, 2):
                if e(r[i]) == v: return e(r[i + 1])
            return e(r[-1]) if len(r) % 2 else None
        if f == 'ISBLANK': return e(a[0]) is None
        if f == 'ABS': v = e(a[0]); return None if v is None else abs(v)
        if f == 'FORMAT': return number(e(a[0]), a[1][1])
        if f == 'SELECTEDVALUE': t, c = a[0][1]; v = s.values(t, c, ctx); return v[0] if len(v) == 1 else None
        if f == 'COUNTROWS': return len(s.table(a[0], ctx, var, row)) or None
        if f in ('SUMX', 'MAXX'): v = [z for r in s.table(a[0], ctx, var, row) for z in [s.ev(a[1], ctx, var, {**row, **r})] if z is not None]; return None if not v else sum(v) if f == 'SUMX' else max(v)
        if f == 'CALCULATE':
            c = dict(s.enter(ctx, row))
            for y in a[1:]:
                t, n = next(iter(s.columns(y))); c[t, n] = frozenset(v for v in set(s.T[t][n]) if s.ev(y, ctx, var, {**row, (t, n): v}))
            return s.ev(a[0], tuple(sorted(c.items())), var, {})
        raise NotImplementedError(f)
    def columns(s, x): return {x[1]} if x[0] == 'col' else {c for y in x if isinstance(y, (tuple, list)) for c in (s.columns(y) if isinstance(y, tuple) else {d for z in y if isinstance(z, tuple) for d in s.columns(z)})}
def period(n): return ((('Periods', 'Period'), frozenset([n])),)
PAIRS = G.PAIRS                                                                 # from the one list of figures
def compare(home, names=None):
    """(period, measure, dashboard, workbook) for every pair that does not agree, and how many were compared."""
    s = P.PowerBI(home); s.read(); G.add(s); m = Model(Path(home) / '10_powerbi' / 'data'); last = s.closed[-1]; bad = []; n = 0; y0 = M.fy_start(last); PER = {'Latest closed month': (last, M.month_end(last)), 'Year to date, closed months': (y0, M.month_end(last)), 'Last financial year': (M.back(y0, 12), y0 - dt.timedelta(1)), f'{M.back(last, 3):%B %Y}': (M.back(last, 3), M.month_end(M.back(last, 3)))}
    for p, r in PER.items():
        for k, z in PAIRS.items():
            a, b = m.measure(k, period(p)), s.value(z, *r); b = None if b == '' else b / 100 if '%' in s.unit(z) else b; n += 1
            if (a or 0) != (b or 0) and abs((a or 0) - (b or 0)) > 1e-4 * max(1, abs(b or 0)): bad.append((p, k, a, b))
    return bad, n
if __name__ == '__main__':
    bad, n = compare(sys.argv[1] if len(sys.argv) > 1 else M.HOME); [print('DIFFERENT', *x) for x in bad]; print(f'{n} figures compared with the MIS and Finance engine, {len(bad)} different'); sys.exit(bool(bad))
