"""
outlook.py  -  a nightly look at where each company is heading, not only where it has been.

The screener's figures describe the past twelve months. This reads Yahoo for the marquee
names with a decent score and turns what it finds into short plain sentences:

    profit forecasts cut or raised by analysts over 90 days
    sales expected to shrink, or profit expected to stand still
    the last quarter missing forecasts
    recent headlines reporting a guidance cut, a takeover or an investigation

marquee_screener.py calls refresh() during the build. If Yahoo does not answer, the last good
reading is kept for MAX_AGE_DAYS and then dropped, and the page shows a dash.
Headline matching is by keyword, so read the article before relying on it.
"""
import datetime as dt
import json
import os
import re
import time
from concurrent.futures import ThreadPoolExecutor

HERE = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(HERE, 'data')          # outlook.json is saved here
OUT_FILE = 'outlook.json'

MIN_SCORE = 55            # only names good enough to reach the list are looked up
TIME_BUDGET = 480         # seconds; whatever is not reached keeps its last reading
WORKERS = 4
MAX_AGE_DAYS = 10
NEWS_DAYS = 75
CUT_NOTE, CUT_SERIOUS = -5, -10    # % change in next year's profit forecast over 90 days

CUT = re.compile(r'\b(cuts?|lowers?|lowered|slash\w*|trims?|reduc\w+|downgrad\w+|withdraws?)\b.{0,60}\b(guidance|outlook|forecasts?)\b'
                 r'|\b(guidance|outlook|forecast)\b.{0,25}\b(cut|lowered|slashed|trimmed|reduced|withdrawn)\b'
                 r'|\bprofit warning\b', re.I)
DEAL = re.compile(r'\b(to be acquired|agrees to be bought|takeover (bid|offer)|buyout (offer|bid)|go(es|ing)? private)\b', re.I)
PROBE = re.compile(r'\b(sec|doj|fraud|accounting) (probe|investigation|charges)\b|\bshort[- ]seller\b|\baccounting fraud\b', re.I)


def _n(v):
    try:
        v = float(v)
        return v if v == v else None
    except (TypeError, ValueError):
        return None


def _cell(df, row, col):
    try:
        return _n(df.loc[row, col])
    except Exception:
        return None


def _where(title, name, ticker):
    """Where the headline names this company, or None. A cut must be reported after the name,
    so "Rival cuts forecast as Nucor gains" is not read as news about Nucor."""
    first = re.sub(r"[^a-z0-9&' ]", ' ', (name or '').lower()).split()
    key = ' '.join(first[:1]) if first and len(first[0]) > 4 else ' '.join(first[:2])
    spots = [title.lower().find(key)] if key else []
    m = re.search(r'\b' + re.escape((ticker or '~').rstrip('.')) + r'\b', title) if len(ticker or '') > 2 else None
    spots.append(m.start() if m else -1)
    spots = [i for i in spots if i >= 0]
    return min(spots) if spots else None


# home exchange suffixes, for names whose symbol the screener has not learned yet
SUFFIX = {'GBX': '.L', 'GBP': '.L', 'CAD': '.TO', 'JPY': '.T', 'HKD': '.HK', 'KRW': '.KS', 'TWD': '.TW', 'AUD': '.AX',
          'INR': '.NS', 'CHF': '.SW', 'SEK': '.ST', 'DKK': '.CO', 'NOK': '.OL', 'BRL': '.SA', 'ZAC': '.JO', 'SGD': '.SI'}


def _guess(ticker, ccy):
    t, c = str(ticker or '').rstrip('.'), (ccy or '').upper()
    if c == 'USD':
        return t.replace('.', '-') or None
    if c not in SUFFIX or not t:
        return None
    return (t.zfill(4) if c == 'HKD' else t.replace('.', '-').replace('_', '-')) + SUFFIX[c]


def read(eps_trend, eps_est, rev_est, history, news, name, ticker, today=None):
    """Turn Yahoo's tables into {'w': warnings, 'g': good signs, 'cut': serious}."""
    today = today or dt.date.today()
    w, g, cut = [], [], False
    now, was = _cell(eps_trend, '+1y', 'current'), _cell(eps_trend, '+1y', '90daysAgo')
    if now is not None and was and was > 0:
        ch = 100 * (now / was - 1)
        if ch <= CUT_NOTE:
            w.append(f'Analysts cut their profit forecast for next year by {abs(ch):.0f}% in 90 days')
            cut = ch <= CUT_SERIOUS
        elif ch >= 5:
            g.append(f'Analysts raised their profit forecast for next year by {ch:.0f}% in 90 days')
    q, y = _cell(rev_est, '0q', 'growth'), _cell(rev_est, '+1y', 'growth')
    if y is not None and y < 0:
        w.append(f'Sales are expected to shrink by {abs(y) * 100:.0f}% next year' if y <= -.005 else 'Sales are expected to be flat next year')
    elif q is not None and q <= -.01:
        w.append(f'Sales are expected to fall by {abs(q) * 100:.0f}% this quarter')
    e = _cell(eps_est, '+1y', 'growth')
    if e is not None and e < .02:
        w.append('Profit is expected to be about flat next year' if e > -.02 else f'Profit is expected to fall by {abs(e) * 100:.0f}% next year')
    try:
        s = _n(history['surprisePercent'].dropna().iloc[-1])
        if s is not None and s <= -.05:
            # when the forecast was close to zero the percentage means nothing
            w.append('The last quarter missed profit forecasts by ' + (f'{abs(s) * 100:.0f}%' if s >= -.5 else 'a wide margin'))
    except Exception:
        pass
    seen = set()
    for item in news or []:
        c = item.get('content') or item
        title, day = c.get('title') or '', str(c.get('pubDate') or '')[:10]
        try:
            d = dt.date.fromisoformat(day)
        except ValueError:
            continue
        if (today - d).days > NEWS_DAYS or _where(title, name, ticker) is None:
            continue
        for kind, rx, words in (('cut', CUT, 'a cut to guidance or forecasts'), ('deal', DEAL, 'a takeover approach'),
                                ('probe', PROBE, 'an investigation or accounting question')):
            hit = rx.search(title)
            if hit and kind not in seen and _where(title, name, ticker) <= hit.start():
                seen.add(kind)
                w.append(f'News on {d.day} {d:%B %Y} reports {words}')
    return {'w': w, 'g': g, 'cut': cut}


def _fetch(job):
    import yfinance as yf
    key, symbol, name, ticker = job
    t = yf.Ticker(symbol)
    trend = t.eps_trend
    if trend is None or not len(trend):
        return key, None
    try:
        news = t.get_news(count=20)
    except Exception:
        news = []
    try:
        hist = t.earnings_history
    except Exception:
        hist = None
    return key, read(trend, t.earnings_estimate, t.revenue_estimate, hist, news, name, ticker)


def refresh(stocks, cards, fetch=True):
    """{'TICKER|CCY': reading} for the page. stocks is the deep feed, cards the MICS scores."""
    path = os.path.join(OUTPUT_DIR, OUT_FILE)
    today = dt.date.today()
    try:
        with open(path, encoding='utf-8') as fh:
            kept = json.load(fh)
    except (OSError, ValueError):
        kept = {}
    if fetch:
        try:
            with open(os.path.join(OUTPUT_DIR, 'yahoo_symbols.json'), encoding='utf-8') as fh:
                symbols = json.load(fh)
        except (OSError, ValueError):
            symbols = {}
        jobs = []
        for tv in stocks.values():
            key = f"{tv.get('ticker')}|{(tv.get('ccy') or '').upper()}"
            score = (cards.get(key) or {}).get('s')
            if not tv.get('marquee') or score is None or score < MIN_SCORE:
                continue
            symbol = symbols.get(tv.get('isin')) or _guess(tv.get('ticker'), tv.get('ccy'))
            if symbol:
                jobs.append((kept.get(key, {}).get('at', ''), -score, (key, symbol, tv.get('name'), tv.get('ticker'))))
        jobs = [j[2] for j in sorted(jobs, key=lambda j: j[:2])]     # oldest reading first, then best score
        stop, done, bad = time.time() + TIME_BUDGET, 0, 0

        def one(job):
            if time.time() > stop:
                return job[0], None
            try:
                return _fetch(job)
            except Exception:
                return job[0], None
        # a short trial first: if Yahoo refuses the first names, do not spend the night asking
        for batch in (jobs[:12], jobs[12:]):
            with ThreadPoolExecutor(WORKERS) as pool:
                for key, got in pool.map(one, batch):
                    if got is None:
                        bad += 1
                    else:
                        done += 1
                        kept[key] = dict(got, at=today.isoformat())
            if not done:
                break
        print(f'      outlook -> {done} of {len(jobs)} names read from Yahoo' + (f', {bad} not available' if bad else ''))
    limit = (today - dt.timedelta(days=MAX_AGE_DAYS)).isoformat()
    kept = {k: v for k, v in kept.items() if v.get('at', '') >= limit}
    if fetch:
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        with open(path, 'w', encoding='utf-8') as fh:
            json.dump(kept, fh, ensure_ascii=False, separators=(',', ':'), sort_keys=True)
    return kept
