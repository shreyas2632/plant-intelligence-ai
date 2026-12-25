#!/usr/bin/env python3
"""Reads a period in plain words: "last month", "Q2 FY2026-27", "week of 7 December", "1 Nov to 15 Nov 2026".

One place decides what the words mean, so the AI never works out a date. Months run April to March in a financial year.
Words such as yesterday follow the clock of the computer. When the data is more than a week old they follow the data, and the answer says so.
"""
import calendar, datetime as dt, re
from mis import FIRST, back, fy_start, month_end
MONTHS = {m.lower(): i for i in range(1, 13) for m in (calendar.month_name[i], calendar.month_abbr[i])} | {'sept': 9}; MON = '|'.join(sorted(MONTHS, key=len, reverse=True)); DAYS = {d.lower(): i for i, n in enumerate(calendar.day_name) for d in (n, n[:3])}
ONE = dt.timedelta(1); show = lambda d: f'{d.day} {d:%b %Y}'; num = {'one': 1, 'two': 2, 'three': 3, 'four': 4, 'five': 5, 'six': 6, 'seven': 7, 'eight': 8, 'nine': 9, 'ten': 10, 'twelve': 12}
class NoData(ValueError): pass
class Period:
    """a, b: first and last day that is shown. end: last day that was asked for. note: what the reader must know."""
    def __init__(s, a, end, kind, label, notes=()): s.a = a; s.b = s.end = end; s.kind = kind; s.label = label; s.notes = [n for n in notes if n]
    @property
    def open(s): return s.b < s.end
    def dates(s): return show(s.a) if s.a == s.b else f'{show(s.a)} to {show(s.b)}'
    def __str__(s): return s.label if s.kind == 'day' or s.label == s.dates() or (s.kind in ('month', 'months') and not s.open and str(s.a.year) in s.label and 'Q' not in s.label and 'H' not in s.label and 'Calendar' not in s.label) else f'{s.label} ({s.dates()})'
fy_name = lambda d: f'FY{fy_start(d).year}-{(fy_start(d).year + 1) % 100:02d}'; quarter = lambda y, n: (back(dt.date(y, 4, 1), -3 * (n - 1)), back(dt.date(y, 4, 1), -3 * n) - ONE); q_no = lambda d: (d.month - 4) % 12 // 3 + 1

class Clock:
    def __init__(s, until, today, closed=()):
        s.until = until; s.closed = list(closed); s.old = not 0 <= (today - until).days <= 7; s.today = until + ONE if s.old else today
    def month(s, y, m, *n): a = dt.date(y, m, 1); return Period(a, month_end(a), 'month', f'{a:%B %Y}', n)
    def week(s, d, *n): a = d - dt.timedelta(d.weekday()); return Period(a, a + 6 * ONE, 'week', f'Week {a.isocalendar()[1]} of {a.isocalendar()[0]}', n)
    def year(s, y, *n): return Period(dt.date(y, 4, 1), dt.date(y + 1, 3, 31), 'year', fy_name(dt.date(y, 4, 1)), n)
    def quarter(s, y, q, *n): a, b = quarter(y, q); return Period(a, b, 'quarter', f'Q{q} {fy_name(a)}', n)
    def day(s, d, *n): return Period(d, d, 'day', f'{d:%a} {show(d)}', n)
    def newest(s, asked): return s.day(s.until, f'There is no data for {asked} yet. This is the newest day in the data.')

    def read(s, text):
        """The period for these words, cut to the days that have data."""
        t = re.sub(r'\s+', ' ', str(text or '').lower().replace('–', '-').replace('—', '-').replace(',', ' ')).strip(' .?'); p = s.words(t)
        if p is None: raise NoData(f'The period "{text}" was not understood. Use for example: yesterday, last month, November 2026, 2026-11-15, week of 7 December 2026, Q2 FY2026-27, FY2025-26, year to date, last 12 months, 1 Nov 2026 to 15 Nov 2026.')
        if s.old and re.search(r'\b(today|now|yesterday|last|this|past|previous|current|to date|ytd|mtd)\b', t) and 'closed' not in t: p.notes.append(f'The data ends on {show(s.until)}, so "{text}" was counted from there.')
        if p.end < FIRST: raise NoData(f'There is no data for {p.label}. The data starts on {show(FIRST)}.')
        if p.a > s.until: raise NoData(f'There is no data for {p.label} yet. The data ends on {show(s.until)}. For what may happen, use the forecasts.')
        if p.a < FIRST: p.a = FIRST; p.notes.append(f'The data starts on {show(FIRST)}, so earlier days are missing.')
        if p.end > s.until: p.b = s.until; p.notes.append(f'{p.label} is not finished: data to {show(s.until)}.')
        return p
    def words(s, t):
        T, D = s.today, s.until; m0 = T.replace(day=1); t = re.sub(r'^(for|in|during|on|over|within|as of|as on|as at|at the end of|end of|by the end of|by|of|the|whole|full|entire|all of|month of|the month of)\s+', '', t); t = re.sub(r'^(the|month of|month)\s+', '', t); t = re.sub(r'\s+(so far|only)$', '', t); t = re.sub(r'^(first|second|third|fourth) (?=quarter)', lambda x: {'first': '1st ', 'second': '2nd ', 'third': '3rd ', 'fourth': '4th '}[x[1]], t); t = re.sub(rf'^last year ({MON})$|^({MON}) (?:in |of )?(?:last year|the year before)$', lambda x: f'{x[1] or x[2]} last year', t)
        # ---- words that follow the clock
        if t in ('today', 'now', 'right now', 'currently', 'current', 'at the moment', 'latest', 'at present', 'this morning', 'today morning'): return s.day(D) if D >= T else s.newest('today') if t in ('today', 'this morning', 'today morning') else s.day(D)
        if t == 'yesterday': return s.day(T - ONE) if T - ONE <= D else s.newest(f'{T - ONE:%d %b}'.lstrip('0'))
        if re.fullmatch(r'(latest|last|newest|most recent) (day|data day|date)( .*)?', t): return s.day(D)
        if t in ('tomorrow',) or re.match(r'(next|coming|upcoming) ', t): raise NoData('There is no data for days to come. For what may happen, use the forecasts.')
        if re.fullmatch(r'(latest|last|most recent) (closed|complete|finished|full) month|closed month', t): d = s.closed[-1]; return s.month(d.year, d.month)
        if t in ('this month', 'current month', 'month to date', 'mtd', 'open month', 'this month to date'): d = m0 if m0 <= D else D.replace(day=1); return s.month(d.year, d.month, '' if m0 <= D else f'{T:%B} has no data yet.')
        if t in ('last month', 'previous month', 'past month', 'month before'): d = back(m0, 1); return s.month(d.year, d.month)
        if t in ('this week', 'current week', 'week to date', 'wtd'): return s.week(T) if T - dt.timedelta(T.weekday()) <= D else s.week(D, 'This week has no data yet, so the newest week is shown.')
        if t in ('last week', 'previous week', 'past week'): return s.week(T - 7 * ONE)
        y = fy_start(T).year; q = q_no(T)
        if t in ('this quarter', 'current quarter', 'quarter to date', 'qtd'): return s.quarter(y, q) if quarter(y, q)[0] <= D else s.quarter(fy_start(D).year, q_no(D), 'The new quarter has no data yet, so the newest quarter is shown.')
        if t in ('last quarter', 'previous quarter', 'past quarter'): d = quarter(y, q)[0] - ONE; return s.quarter(fy_start(d).year, q_no(d))
        if t in ('this year', 'current year', 'year to date', 'ytd', 'fytd', 'this financial year', 'this fiscal year', 'current financial year', 'financial year to date', 'this fy', 'current fy', 'year'): return s.year(y if dt.date(y, 4, 1) <= D else y - 1)
        if t in ('last year', 'previous year', 'last financial year', 'last fiscal year', 'previous financial year', 'last fy', 'past year'): return s.year(y - 1, 'Last year was read as the last financial year, April to March.' if 'f' not in t else '')
        x = re.fullmatch(r'(?:last|past|previous|latest|recent) (\d+|' + '|'.join(num) + r')\s*(?:complete |full |closed |finished )?(day|week|month|quarter|year)s?', t)
        if x:
            n = int(num.get(x[1], x[1]) if not x[1].isdigit() else x[1]); u = x[2]
            if n < 1: return None
            if u in ('day', 'week'): k = n * (7 if u == 'week' else 1); a = D - (k - 1) * ONE; return Period(a, D, 'range', f'Last {n} {u}s' if n > 1 else f'Last {u}')
            e = D if month_end(D) == D else D.replace(day=1) - ONE; k = n * {'month': 1, 'quarter': 3, 'year': 12}[u]
            while (u == 'quarter' and e.month % 3) or (u == 'year' and e.month != 3): e = e.replace(day=1) - ONE
            a = back(e.replace(day=1), k - 1); return Period(a, e, 'months', f'{a:%B %Y} to {e:%B %Y}' if k > 1 else f'{a:%B %Y}', [f'Complete {"financial " if u != "month" else ""}{u}s only.'])
        if t in ('all', 'everything', 'all time', 'ever', 'since the start', 'from the start', 'since start', 'whole period', 'all data', 'period', 'since the beginning', 'total'): return Period(FIRST, D, 'range', 'All data')
        x = re.fullmatch(r'(?:last |on |this |past )?(' + '|'.join(DAYS) + ')', t)
        if x: d = D - dt.timedelta((D.weekday() - DAYS[x[1]]) % 7); return s.day(d)
        # ---- from one to another
        x = re.fullmatch(r'since (.+)', t)
        if x: p = s.words(x[1]); return p and Period(p.a, D, 'range', f'Since {show(p.a)}')
        x = re.fullmatch(r'(\d{1,2})\s*(?:-|to)\s*(\d{1,2}) (' + MON + r')\.?(?: (\d{4}))?', t)
        if x: b = s.date(int(x[2]), MONTHS[x[3]], x[4]); return b and Period(b.replace(day=int(x[1])), b, 'range', f'{show(b.replace(day=int(x[1])))} to {show(b)}')
        x = re.fullmatch(r'(?:between |from )?(.+?) (?:to|until|till|through|and|-) (.+)', t)
        if x:
            r = s.words(x[2]); left = x[1]
            if r is None: return None
            if not re.search(r'\d{4}|fy|\d{2}-\d{2}', left) and re.search('|'.join(MONTHS), left): z = r.end.year if (MONTHS[re.search(MON, left)[0]], 1) <= (r.end.month, 31) else r.end.year - 1; left += f' {z}'
            elif re.fullmatch(r'q[1-4]', left): left += f' fy{fy_start(r.end).year}-{(fy_start(r.end).year + 1) % 100:02d}'
            l = s.words(left)
            if l is None or l.a > r.end: return None
            whole = l.a.day == 1 and r.end == month_end(r.end); return Period(l.a, r.end, 'months' if whole else 'range', f'{l.a:%B %Y} to {r.end:%B %Y}' if whole else f'{show(l.a)} to {show(r.end)}')
        # ---- names of periods
        x = re.fullmatch(r'(?:(?:q|quarter )([1-4])|([1-4])(?:st|nd|rd|th) (?:quarter|qtr))(?: (?:of )?(.+))?', t)
        if x:
            q = int(x[1] or x[2]); rest = (x[3] or '').strip(); say = f'Financial quarters: Q{q} is {quarter(2024, q)[0]:%B} to {quarter(2024, q)[1]:%B}.'
            if not rest: d = quarter(fy_start(D).year, q)[0]; return s.quarter(fy_start(D).year - (d > D), q, say)
            if re.fullmatch(r'\d{4}', rest): return s.quarter(int(rest), q, say)
            r = s.words(rest); return r and s.quarter(fy_start(r.a).year, q, say)
        x = re.fullmatch(r'(?:h([12])|(first|second) half)(?: (?:of )?(.+))?', t)
        if x:
            h = int(x[1] or (1 if x[2] == 'first' else 2)); r = s.words(x[3]) if x[3] else s.year(fy_start(D).year)
            if r: y = fy_start(r.a).year; a, b = quarter(y, 2 * h - 1)[0], quarter(y, 2 * h)[1]; return Period(a, b, 'months', f'H{h} {fy_name(a)}')
        x = re.fullmatch(r'(?:fy|financial year|fiscal year|year)?\s*(\d{4})\s*[-/]\s*(\d{2}|\d{4})', t)
        if x and (int(x[1]) + 1) % 100 == int(x[2]) % 100: return s.year(int(x[1]))
        x = re.fullmatch(r'(?:fy|financial year|fiscal year)\s*(\d{2}|\d{4})\s*[-/]\s*(\d{2})', t)
        if x and (int(x[1]) + 1) % 100 == int(x[2]): return s.year(2000 + int(x[1]) % 100)
        x = re.fullmatch(r'(?:fy|financial year|fiscal year) ?(\d{2}|\d{4})', t)
        if x: y = 2000 + int(x[1]) % 100; return s.year(y - 1, f'FY{y} was read as the year that ends in March {y}.')
        x = re.fullmatch(r'(?:week|wk|w) ?(\d{1,2})(?: (?:of )?(\d{4}))?', t) or re.fullmatch(r'(\d{4})-?w(\d{1,2})', t)
        if x:
            a, b = (x[2], x[1]) if t[0] == 'w' else (x[1], x[2]); y = int(a or D.isocalendar()[0])
            try: d = dt.date.fromisocalendar(y, int(b), 1)
            except ValueError: return None
            return s.week(d if a or d <= D else dt.date.fromisocalendar(y - 1, int(b), 1))
        x = re.fullmatch(r'week (?:of|starting|beginning|from|with|commencing|ending)(?: on)? (.+)', t)
        if x: r = s.words(x[1]); return r and s.week(r.a)
        x = re.fullmatch(r'(\d{4})-(\d{1,2})-(\d{1,2})(?:[t ].*)?', t)
        if x: d = s.date(int(x[3]), int(x[2]), x[1]); return d and s.day(d)
        x = re.fullmatch(r'(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})', t)
        if x: d = s.date(int(x[1]), int(x[2]), x[3]); return d and s.day(d, 'The date was read as day-month-year.')
        x = re.fullmatch(r'(\d{4})-(\d{1,2})', t)
        if x and 1 <= int(x[2]) <= 12: return s.month(int(x[1]), int(x[2]))
        x = re.fullmatch(r'(?:calendar year )?(20\d{2})', t)
        if x: y = int(x[1]); return Period(dt.date(y, 1, 1), dt.date(y, 12, 31), 'months', f'Calendar year {y}', [f'{y} was read as January to December. The financial year is FY{y}-{(y + 1) % 100:02d}.'])
        x = re.fullmatch(rf'({MON})\.?[ -]?(?:of )?(\d{{4}})', t)
        if x: return s.month(int(x[2]), MONTHS[x[1]])
        x = re.fullmatch(rf"({MON})[-' ]+'?(2[3-9])", t)
        if x: return s.month(2000 + int(x[2]), MONTHS[x[1]])
        x = re.fullmatch(rf'(?:last )?({MON})', t)
        if x: m = MONTHS[x[1]]; return s.month(D.year - ((m, 1) > (D.month, D.day)), m)
        x = re.fullmatch(rf'({MON}) (?:last year|of last year|the year before)', t)
        if x: m = MONTHS[x[1]]; return s.month(D.year - ((m, 1) > (D.month, D.day)) - 1, m)
        x = re.fullmatch(rf'(\d{{1,2}})(?:st|nd|rd|th)?(?: of)?[ -]({MON})\.?(?:[ -](\d{{4}}))?', t)
        if x: d = s.date(int(x[1]), MONTHS[x[2]], x[3]); return d and s.day(d)
        x = re.fullmatch(rf'({MON})\.? (\d{{1,2}})(?:st|nd|rd|th)?(?: (\d{{4}}))?', t)
        if x: d = s.date(int(x[2]), MONTHS[x[1]], x[3]); return d and s.day(d)
        return None
    def date(s, d, m, y=None):
        try:
            if y: return dt.date(int(y), m, d)
            x = dt.date(s.until.year, m, d); return x if x <= s.until else dt.date(s.until.year - 1, m, d)
        except ValueError: return None

    # ------------------------------------------------------------ what to compare with
    def before(s, p):
        """The period before. An open month is compared with the same days of the month before."""
        n = {'month': 1, 'quarter': 3, 'year': 12}.get(p.kind) or ((p.end.year - p.a.year) * 12 + p.end.month - p.a.month + 1 if p.kind == 'months' else 0)
        if n: a = back(p.a, n); b = back(p.b, n) if p.open else a and back(p.a, 0) - ONE
        else: k = (p.b - p.a).days + 1; a, b = p.a - k * ONE, p.a - ONE
        if p.kind == 'week': a, b = p.a - 7 * ONE, p.b - 7 * ONE
        return s.named(p, a, b)
    def year_ago(s, p):
        if p.kind == 'day': return None
        if p.kind == 'week': return s.named(p, p.a - 364 * ONE, p.b - 364 * ONE)
        return s.named(p, back(p.a, 12), back(p.b, 12))
    def named(s, p, a, b):
        if a < FIRST: return None
        full = {'month': month_end(a), 'quarter': back(a, -3) - ONE, 'year': back(a, -12) - ONE}.get(p.kind); r = Period(a, b, p.kind, '')
        r.label = f'{a:%a} {show(a)}' if p.kind == 'day' else f'{show(a)} to {show(b)}' if (full and b != full) or p.kind in ('range',) else f'{a:%B %Y}' if p.kind == 'month' else f'Q{q_no(a)} {fy_name(a)}' if p.kind == 'quarter' else fy_name(a) if p.kind == 'year' else f'Week {a.isocalendar()[1]} of {a.isocalendar()[0]}' if p.kind == 'week' else f'{a:%B %Y} to {b:%B %Y}'
        return r
    def steps(s, p, by):
        """The period cut into days, weeks, months, quarters or years."""
        out = []; a = p.a
        while a <= p.b:
            if by == 'day': q = s.day(a)
            elif by == 'week': q = s.week(a)
            elif by == 'month': q = s.month(a.year, a.month)
            elif by == 'quarter': q = s.quarter(fy_start(a).year, q_no(a))
            else: q = s.year(fy_start(a).year)
            q.whole = q.a >= p.a and q.end <= p.b; q.a = max(q.a, p.a); nxt = q.end + ONE; q.b = min(q.end, p.b); out.append(q); a = nxt
        return out
