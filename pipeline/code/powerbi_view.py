#!/usr/bin/env python3
"""The Power BI dashboards as one web page: 10_powerbi/Dashboards.html. It opens in any browser, without Power BI and without internet.

  python3 code/powerbi_view.py            make it (done by every scheduled run, after code/powerbi.py)

The pages come from PAGES in powerbi_build.py and the numbers from the same tables and measures, so both versions show the same figures.
It is a picture of the dashboards with four periods to choose from. Filtering by clicking on a bar works only in Power BI.
"""
import argparse, datetime as dt, html, itertools, json, os, sys, time
from pathlib import Path
import mis as M, powerbi_build as B, powerbi_check as C
PERIODS = ['Latest closed month', 'Open month so far', 'Year to date, closed months', 'Last 12 closed months']; E = lambda s: html.escape(str(s)); INK2 = '#374151'
def short(s, n): s = str(s); return s if len(s) <= n else s[:max(1, n - 1)] + '…'
def text(x, y, s, size=11, fill='#4B5563', anchor='start'): return f'<text x="{x:.1f}" y="{y:.1f}" font-size="{size}" fill="{fill}" text-anchor="{anchor}">{E(s)}</text>'
def bar(x, y, w, h, fill, tip): return f'<rect x="{x:.1f}" y="{y:.1f}" width="{max(0, w):.1f}" height="{max(0, h):.1f}" fill="{fill}"><title>{E(tip)}</title></rect>'
def between(colours, u):
    """A colour on the way from the first to the last."""
    u = min(1, max(0, u)) * (len(colours) - 1); i = min(int(u), len(colours) - 2); u -= i; rgb = lambda c: [int(c[j:j + 2], 16) for j in (1, 3, 5)]; return '#%02x%02x%02x' % tuple(round(a + (b - a) * u) for a, b in zip(rgb(colours[i]), rgb(colours[i + 1])))
class View:
    def __init__(s, home): s.home = Path(home); s.m = C.Model(s.home / '10_powerbi' / 'data'); s.period = PERIODS[0]
    def show(s, name, v, whole=False):
        if v is None: return ''
        if isinstance(v, (str, dt.date)): return str(v)
        f = B.ALL[name][0]; return C.number(v, '0%' if whole and f == '0.0%' else f) if f else str(v)
    def filter(s, v, extra=()):
        c = dict(() if v.get('fixed') else C.period(s.period)); c.update({(t, n): frozenset(z) for t, n, z in v.get('filters', [])}); c.update({(t, n): frozenset(set(s.m.T[t][n]) - set(z)) for t, n, z in v.get('nofilter', [])}); c.update({k: frozenset([x]) for k, x in extra}); return tuple(sorted(c.items()))
    def rank(s, t, n, v): k = B.SORT.get((t, n)); return v if not k else s.m.T[t][k][s.m.T[t][n].index(v)]
    def items(s, v, f): return sorted((x for x in s.m.values(f[1], f[2], s.filter(v)) if x is not None), key=lambda x: s.rank(f[1], f[2], x))
    # ------------------------------------------------------------ tables
    def rows(s, v):
        """The real combinations of the text columns, each with its figures."""
        keys = [f for f in v['cols'] if f[0] == 'c']; m = s.m; c0 = s.filter(v)
        if len({f[1] for f in keys}) == 1 and len(keys) == 1: found = [(x,) for x in s.items(v, keys[0])]
        else:
            need = [f[1] for f in keys]; reach = lambda t: all(t == k or any(e == k for _, e, _ in m.rel.get(t, [])) for k in need); t = next((t for t in need if reach(t)), None) or next(t for t in m.T if reach(t)); at = {}
            for k in set(need) - {t}: b, e, f = next(r for r in m.rel[t] if r[1] == k); at[k] = (m.T[t][b], {x: i for i, x in enumerate(m.T[e][f])})
            found = {tuple(m.T[f[1]][f[2]][i if f[1] == t else at[f[1]][1][at[f[1]][0][i]]] for f in keys) for i in m.rows(t, c0)}
        out = []
        for z in found:
            c = s.filter(v, [((f[1], f[2]), x) for f, x in zip(keys, z)]); look = iter(z); r = [m.measure(f[1], c) if f[0] == 'm' else next(look) for f in v['cols']]
            if any(x is not None for f, x in zip(v['cols'], r) if f[0] == 'm'): out.append((r, c))
        if v.get('order'): i = [f[1] if f[0] == 'm' else None for f in v['cols']].index(v['order']); out.sort(key=lambda q: str(q[0][0])); out.sort(key=lambda q: q[0][i] or 0, reverse=not v.get('up'))
        else: f = v['cols'][0]; out.sort(key=lambda q: s.rank(f[1], f[2], q[0][0]))
        return out
    def table(s, v):
        cols = v['cols']; size = v.get('size', 10) * 4 / 3
        if v['kind'] == 'pivotTable':
            a, b, n = v['rows'][0], v['columns'][0], cols[0][1]; R, H = s.items(v, a), s.items(v, b); g = {(x, y): s.m.measure(n, s.filter(v, (((a[1], a[2]), x), ((b[1], b[2]), y)))) for x in R for y in H}; R = [x for x in R if any(g[x, y] is not None for y in H)]; q = [x for x in g.values() if x is not None] or [0]; lo, gap = min(q), (max(q) - min(q)) or 1
            head = '<th></th>' + ''.join(f'<th class=r>{E(y)}</th>' for y in H); body = ''.join(f'<tr><td>{E(x)}</td>' + ''.join(f'<td class=r style="background:{between(v["shade"][n], (g[x, y] - lo) / gap) if g[x, y] is not None else "#fff"}">{s.show(n, g[x, y])}</td>' for y in H) + '</tr>' for x in R); W = [v['widths'][0]] + [v['widths'][1]] * len(H)
        else:
            rows = s.rows(v); W = v['widths']; head = ''.join(f'<th class="{"r" if f[0] == "m" else ""}">{E(f[-1])}</th>' for f in cols); body = ''; num = [[r[i] for r, _ in rows if isinstance(r[i], (int, float))] or [0] for i in range(len(cols))]
            for r, c in rows:
                body += '<tr>'
                for f, x, q in zip(cols, r, num):
                    n = f[1]; look = ''
                    if f[0] == 'm':
                        if n in v.get('shade', {}) and x is not None: look = f'background:{between(v["shade"][n], (x - min(q)) / ((max(q) - min(q)) or 1))}'
                        if n in v.get('paint', {}): look = f'color:{s.m.measure(v["paint"][n], c)};font-weight:600'
                        if n in v.get('bars', {}) and x and x > 0: look = f'background:linear-gradient(90deg,{v["bars"][n]} {x / max(q) * 100:.0f}%,transparent 0)'
                    t = s.show(n, x) if f[0] == 'm' else '' if x is None else x; body += f'<td class="{"r" if f[0] == "m" else ""}" style="{look}" title="{E(t)}">{E(t)}</td>'
                body += '</tr>'
            if not rows: body = f'<tr><td colspan={len(cols)}>None</td></tr>'
        return f'<div class=in style="height:{v["h"] - 34:.0f}px"><table style="font-size:{size:.1f}px;width:{sum(W)}px;--p:{v.get("row", 2) + 1}px"><colgroup>' + ''.join(f'<col style="width:{w}px">' for w in W) + f'</colgroup><thead><tr>{head}</tr></thead>{body}</table></div>'
    # ------------------------------------------------------------ charts
    def chart(s, v):
        k = v['kind']; W, H = v['w'] - 20, v['h'] - 36; f = v['cat']; key = (f[1], f[2]); cats = s.items(v, f); ser = v.get('series'); ys = v['ys']; m = s.m; o = ''; full = H
        if ser: names = s.items(v, ser); names = [n for n in v['colors'] if n in names]; data = {a: {b: m.measure(ys[0][1], s.filter(v, ((key, a), ((ser[1], ser[2]), b)))) or 0 for b in names} for a in cats}; colour = v['colors']
        else: names = [y[-1] for y in ys]; data = {a: {y[-1]: m.measure(y[1], s.filter(v, ((key, a),))) for y in ys} for a in cats}; colour = dict(zip(names, v.get('colors', [B.BLUE])))
        cats = [a for a in cats if any(x is not None and (x or k == 'lineChart') for x in data[a].values())]; label = lambda n, x: s.show(ys[0][1] if ser else ys[names.index(n)][1], x, whole=k == 'lineChart' and len(names) > 1)
        if not cats: return '<div class=none>Nothing in this period</div>'
        if v.get('order'): cats.sort(key=lambda a: (sum(data[a].values()) if ser else m.measure(v['order'], s.filter(v, ((key, a),))) or 0), reverse=not v.get('up'))
        top = 4
        if len(names) > 1:
            x = 4; tight = min(1, (W - 8) / sum(24 + len(n) * 6.4 for n in names))
            for n in names: o += f'<circle cx="{x + 4:.0f}" cy="8" r="4.5" fill="{colour[n]}"/>' + text(x + 12, 12, n, 11.5 * tight); x += (24 + len(n) * 6.4) * tight
            top = 22
        total = lambda a: sum(data[a].values()) if ser else max(x or 0 for x in data[a].values()); tip = lambda a, n, x: f'{a}, {n}: {label(n, x)}'
        if k in ('clusteredBarChart', 'barChart'):
            left = min(max(len(str(a)) for a in cats) * 6.2 + 16, W * .42); h1 = max(20 if len(names) == 1 or ser else 26, (H - top) / len(cats)); full = max(H, top + h1 * len(cats)); big = max(map(total, cats)) or 1; low = min(0, min(min(x or 0 for x in data[a].values()) for a in cats)); scale = (W - left - 54) / (big - low); zero = left - low * scale
            for i, a in enumerate(cats):
                y = top + i * h1; o += text(left - 6, y + h1 / 2 + 4, short(a, int((left - 8) / 6.1)), 11.5, anchor='end')
                if ser:
                    h = min(h1 * .62, 26); x = zero
                    for n in names: w = data[a][n] * scale; o += bar(x, y + (h1 - h) / 2, w, h, colour[n], tip(a, n, data[a][n])); x += w
                    o += text(x + 4, y + h1 / 2 + 4, s.show(ys[0][1], total(a)), 10.5, INK2)
                else:
                    h = min(h1 * .78 / len(names), 24)
                    for j, n in enumerate(names):
                        q = data[a][n]
                        if q is not None: yy = y + (h1 - h * len(names)) / 2 + j * h; w = abs(q) * scale; o += bar(zero if q >= 0 else zero - w, yy, w, h - 1, colour[n], tip(a, n, q)) + text(zero + max(0, q) * scale + 4, yy + h / 2 + 3.5, label(n, q), 10.5, INK2)
        elif k == 'waterfallChart':
            run = 0; steps = []
            for a in cats: steps.append((a, run, run + data[a][names[0]])); run += data[a][names[0]]
            steps.append(('Total', 0, run)); lo = min(0, *(min(a, b) for _, a, b in steps)); hi = max(0, *(max(a, b) for _, a, b in steps)); Y = lambda q: top + 14 + (hi - q) / ((hi - lo) or 1) * (H - top - 44); w = W / len(steps)
            for i, (a, p, q) in enumerate(steps):
                o += bar(i * w + w * .17, min(Y(p), Y(q)), w * .66, max(1, abs(Y(p) - Y(q))), B.NAVY if a == 'Total' else B.GREEN if q >= p else B.RED, f'{a}: {s.show(ys[0][1], q - p)}') + text(i * w + w / 2, min(Y(p), Y(q)) - 3, s.show(ys[0][1], q - p), 10.5, INK2, 'middle'); line = ['']
                for z in a.split(): line = line[:-1] + [f'{line[-1]} {z}'.strip()] if len(line[-1] + z) < w / 6 else line + [z]
                for j, z in enumerate([x for x in line if x][:2]): o += text(i * w + w / 2, H - 18 + j * 11, short(z, int(w / 5.4)), 10, anchor='middle')
        else:
            q = [x for a in cats for x in data[a].values() if x is not None]; hi, lo = max(map(total, cats)), min(0, min(q)); w = W / len(cats); side = 'middle'
            if k == 'lineChart': hi, lo = max(q), min(q); gap = (hi - lo) or 1; lo -= gap * .15; hi += gap * .1
            Y = lambda x: top + 14 + (hi - x) / ((hi - lo) or 1) * (H - top - 32)
            for i, a in enumerate(cats):
                o += text(i * w + w / 2, H - 2, a if w > 36 or f[2] != 'Month' else a.split()[0], 10.5 if w > 40 else 9.2, anchor=side)
                if k == 'lineChart': continue
                if ser:
                    b = 0
                    for n in names: x = data[a][n]; o += bar(i * w + w * .18, Y(b + x), w * .64, Y(b) - Y(b + x), colour[n], tip(a, n, x)); b += x
                    o += text(i * w + w / 2, Y(b) - 3, s.show(ys[0][1], b), 10, INK2, side)
                else:
                    each = w * .8 / len(names)
                    for j, n in enumerate(names):
                        x = data[a][n]
                        if x is not None: xx = i * w + w * .1 + j * each; o += bar(xx, min(Y(x), Y(0)), each - 1, abs(Y(0) - Y(x)), colour[n], tip(a, n, x)) + text(xx + each / 2, min(Y(x), Y(0)) - 3, label(n, x), 9.4, INK2, side)
            for n in names if k == 'lineChart' else []:
                p = [(i * w + w / 2, Y(data[a][n]), data[a][n], a) for i, a in enumerate(cats) if data[a][n] is not None]; o += f'<polyline fill="none" stroke="{colour[n]}" stroke-width="2" points="' + ' '.join(f'{x:.1f},{y:.1f}' for x, y, _, _ in p) + '"/>'
                for x, y, z, a in p: o += f'<circle cx="{x:.1f}" cy="{y:.1f}" r="3.5" fill="{colour[n]}"><title>{E(tip(a, n, z))}</title></circle>' + text(x, y - 6, label(n, z), 9.6 if w > 30 else 8.4, INK2, side)
        return f'<div class=in style="height:{H:.0f}px"><svg width="{W:.0f}" height="{full:.0f}">{o}</svg></div>'
    # ------------------------------------------------------------ a page
    def page(s, p):
        now = tuple(sorted(C.period(s.period))); o = f'<div class=top></div><div class=head>{E(p["head"])}</div>'; near = B.links(p)
        for a, t in enumerate(near if len(near) > 1 else []): o += f'<a class="go{" on" if t is p else ""}" href="#{t["id"]}" style="left:{1264 - (len(near) - a) * 128 + 4}px">{E(t["name"])}</a>'
        o += f'<div class=line>{E(s.m.measure(p["line"], now))}</div>'
        for v in p['items']:
            c = s.filter(v) if v['kind'] in ('kpi', 'tile') else None; at = f'left:{v["x"]:.0f}px;top:{v["y"]:.0f}px;width:{v["w"]:.0f}px;height:{v["h"]:.0f}px'; figure = lambda big: f'<div class={big}>{E(s.show(v["value"], s.m.measure(v["value"], c)) or "-")}</div>'; note = lambda: f'<div class=note style="color:{s.m.measure(v["colour"], c)}">{E(s.m.measure(v["note"], c))}</div>'
            if v['kind'] == 'kpi': o += f'<div class="b one" style="{at}"><div class="t k">{E(v["title"])}</div>{figure("big")}{note()}</div>'
            elif v['kind'] == 'tile': o += f'<a class="b tile" href="#{v["go"]}" style="{at}"><div class=t>{E(v["title"])}</div>{figure("huge")}<div class=under>{E(v["under"])}</div>{note()}<div class=open>Open</div></a>'
            else: o += f'<div class=b style="{at}"><div class=t>{E(v["title"])}</div>{s.table(v) if v["kind"] in ("tableEx", "pivotTable") else s.chart(v)}</div>'
        return o + f'<div class=foot>{E(s.m.measure("Footer", ()))}</div>'
    def make(s):
        t0 = time.time(); body = ''; n = 0
        for i, z in enumerate(PERIODS):
            s.period = z
            if not s.m.rows('Date', C.period(z)): continue
            for p in B.PAGES: body += f'<section class=p data-page="{p["id"]}" data-period="{i}">{s.page(p)}</section>'; n += 1
        pick = '<select id=when title="Period">' + ''.join(f'<option value={i}>{E(z)}</option>' for i, z in enumerate(PERIODS) if s.m.rows('Date', C.period(z))) + '</select>'
        text_ = f'<!DOCTYPE html><html lang=en><head><meta charset=utf-8><meta name=viewport content="width=device-width"><title>Plant PH01 Dashboards</title><style>{CSS}</style></head><body><div id=fit><div id=stage>{body}{pick}</div></div><script>{JS}</script></body></html>'
        f = s.home / '10_powerbi' / 'Dashboards.html'; b = f.with_name('building_Dashboards.html'); b.write_text(text_, encoding='utf-8'); os.replace(b, f); return f'{len(B.PAGES)} pages, {len(PERIODS)} periods, {f.stat().st_size / 1e6:.1f} MB, {time.time() - t0:.1f} s'
CSS = f'''*{{box-sizing:border-box}}body{{margin:0;font-family:"Segoe UI",-apple-system,"Helvetica Neue","Open Sans","DejaVu Sans",Arial,sans-serif;background:{B.PAGE};overflow-x:hidden}}#fit{{margin:0 auto;overflow:hidden}}#stage{{position:relative;width:1280px;height:720px;transform-origin:0 0}}
.p{{position:absolute;left:0;top:0;width:1280px;height:720px;background:{B.PAGE};overflow:hidden;display:none}}.p.show{{display:block}}.top{{position:absolute;left:0;top:0;width:1280px;height:48px;background:#fff}}.head{{position:absolute;left:18px;top:9px;font-size:22px;font-weight:700;color:{B.NAVY}}}.line{{position:absolute;left:20px;top:62px;width:980px;font-size:16px;color:{B.INK};white-space:nowrap;overflow:hidden;text-overflow:ellipsis}}
.go{{position:absolute;top:10px;width:124px;height:28px;border-radius:3px;font-size:13px;line-height:28px;text-align:center;background:#E6ECF6;color:{B.NAVY};text-decoration:none}}.go.on{{background:{B.NAVY};color:#fff;font-weight:600}}.b{{position:absolute;background:#fff;border:1px solid {B.EDGE};border-radius:6px;padding:6px 10px;overflow:hidden}}.t{{font-size:14.5px;font-weight:600;color:{B.INK};margin-bottom:4px;white-space:nowrap}}.k{{font-size:13px}}
.big{{font-size:28px;font-weight:600;color:{B.NAVY};text-align:center;line-height:30px;margin-top:-2px}}.note{{font-size:12px;text-align:center;white-space:nowrap}}.tile{{text-decoration:none;text-align:center}}.tile .t{{text-align:left;font-size:16px}}.huge{{font-size:38px;font-weight:600;color:{B.NAVY};line-height:50px;margin-top:8px}}.under{{font-size:12px;color:{B.GREY};margin-bottom:4px}}.open{{position:absolute;left:0;right:0;bottom:0;height:28px;line-height:28px;background:#E6ECF6;color:{B.NAVY};font-size:13px}}.tile:hover{{border-color:{B.BLUE}}}
.in{{overflow:auto;scrollbar-width:thin}}.none{{padding:30px;text-align:center;color:{B.GREY};font-size:13px}}table{{border-collapse:collapse;table-layout:fixed}}th{{position:sticky;top:0;background:#EAF0F9;color:{B.NAVY};text-align:left;padding:3px 5px;white-space:nowrap;overflow:hidden}}td{{padding:var(--p) 5px;border-bottom:1px solid #E5EAF1;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:{B.INK}}}.r{{text-align:right!important}}.foot{{position:absolute;left:16px;top:694px;width:1248px;text-align:center;font-size:12px;color:{B.GREY}}}
#when{{position:absolute;left:1014px;top:58px;width:250px;height:30px;border:1px solid {B.EDGE};border-radius:6px;background:#fff;color:{B.INK};font:13px inherit;padding:0 8px}}svg{{display:block}}
@media (max-width:700px){{#fit,#stage{{width:auto!important;height:auto!important;transform:none!important}}#stage{{display:flex;flex-direction:column}}#when{{position:static;order:-1;width:auto;margin:10px 10px 0;height:38px;font-size:15px}}
.p{{position:static;width:auto;height:auto;padding:10px}}.p.show{{display:grid;grid-template-columns:1fr 1fr;gap:8px}}.top{{display:none}}.head,.line,.foot{{position:static;width:auto;grid-column:1/-1;white-space:normal}}.go{{position:static;width:auto;height:34px;line-height:34px}}.b{{position:relative;left:auto!important;top:auto!important;width:auto!important;height:auto!important;grid-column:1/-1;min-width:0}}.one,.tile{{grid-column:auto}}.note{{white-space:normal}}.tile{{padding-bottom:36px}}.in{{height:auto!important}}}}
@media print{{@page{{size:1280px 720px;margin:0}}#fit,#stage{{height:auto!important;transform:none!important}}.p{{position:relative;page-break-after:always}}.p[data-period="0"]{{display:block}}.p:not([data-period="0"]){{display:none}}#when{{display:none}}}}'''
JS = '''const P=[...document.querySelectorAll('.p')],W=document.getElementById('when'),F=document.getElementById('fit'),S=document.getElementById('stage');
let at=location.hash.slice(1)||'home';
function go(){let h=at;if(!P.some(p=>p.dataset.page===h))h='home';P.forEach(p=>p.classList.toggle('show',p.dataset.page===h&&p.dataset.period===W.value))}
function size(){if(innerWidth<=700){S.style.transform=F.style.width=F.style.height='';return}const k=Math.min(innerWidth/1280,Math.max(innerHeight/720,.3)*1.25);S.style.transform='scale('+k+')';F.style.width=1280*k+'px';F.style.height=720*k+'px'}
document.addEventListener('click',e=>{const a=e.target.closest('a[href^="#"]');if(!a)return;e.preventDefault();at=a.getAttribute('href').slice(1);go();scrollTo(0,0);try{history.pushState(null,'','#'+at)}catch(x){}});addEventListener('popstate',()=>{at=location.hash.slice(1)||'home';go()});addEventListener('resize',size);W.addEventListener('change',go);size();go();'''
def main(a=None):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(M.HOME)); a = p.parse_args(a); f = Path(a.home) / '10_powerbi' / 'view_status.json'; note = lambda r, m='': f.write_text(json.dumps(dict(at=f'{dt.datetime.now():%Y-%m-%d %H:%M:%S}', result=r, message=m), indent=1), encoding='utf-8')
    try: t = View(a.home).make(); note('OK', t); print('Dashboards:', t); return 0
    except Exception as e:
        if f.parent.is_dir(): note('FAILED', f'{type(e).__name__}: {e}'[:300])
        print(f'DASHBOARDS FAILED ({type(e).__name__}: {e}). The old page stays', file=sys.stderr); return 1
if __name__ == '__main__': sys.exit(main())
