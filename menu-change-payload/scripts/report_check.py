#!/usr/bin/env python3
"""
report_check.py — is EVERYTHING in the system in the Price Comparison Report?
==============================================================================

Standalone script. Dependencies: openpyxl only. Part 1, run LAST (after
action3, price_inference and modifier_rule_pricing compare).

Usage:
    python report_check.py <raw.xlsx> <report.xlsx> [--no-write]

Why this exists (2026-11-18):
    Until v4.5.1 the report silently left out whole dishes — every dish with an
    availability entry (switched off, or a lunch-only time window: it had "two
    root rows"), every priced dish in no dish group — and, on the modifier
    side, groups attached to a single dish, modifiers in no group and the
    $0.00 ones on Modifier Summary. Nobody was told. This script is the guard:
    it reads the raw ON ITS OWN (it shares no code with action1) and checks the
    finished report against it, item by item.

How the system reads a price: $0.00 is a price (available, no charge); NO
value means the item is not listed. So a dish / modifier with no value in any
size (on any of its rows) is not expected in the report — it is counted, and
noted if the report lists it anyway.

What it checks:
    Dish Item         every dish with a price has a row, under each dish group
                      that lists it (or under '(not in a dish group)', live);
                      grey (not live) exactly when it is switched off;
                      every price of every size is in the row's hidden
                      system-price mirror (_ref_sys_<size>), unchanged.
    Dish Code         every dish code (unit_code) of a listed dish is in the
                      tab's hidden baseline.
    Modifier Summary  every modifier item with a price ($0.00 counts) has a
                      row under each modifier group that lists it (or under
                      '(not in a modifier group)'); every price is in the row's
                      hidden baseline (_ref_<size>); no row hidden.
    Price Rules       every modifier_rule / dish_rule row that carries a price.

    It writes a "SYSTEM CHECK" block into the Summary tab (and one line under
    the dashboard title) so the specialist sees the counts, and prints them.

Exit codes:
    0  complete — every dish, size, code, modifier and priced rule is there.
    1  INCOMPLETE — something in the system is not in the report. Do not ship
       the report: the list printed (and written to Summary) says what.
    2  cannot run (a file or tab is missing).
"""
import argparse
import datetime
import sys
from collections import Counter, OrderedDict, defaultdict

try:
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill
except ImportError:
    print("ERROR: openpyxl required. Install: pip install openpyxl")
    sys.exit(2)

NO_GROUP = '(not in a dish group)'              # keep in sync with action1
NOT_LIVE = ('unavailable', 'no price')         # action1's statuses that mean "not live"
NO_MOD_GROUP = '(not in a modifier group)'      # keep in sync with action3
RULES_TAB = 'Price Rules'
CHECK_TITLE = 'SYSTEM CHECK — is everything in the system in this report?'
CHECK_LINE = 'System check:'
CHECK_DONE = 'Checked '             # first words of the block's last line
OK_FONT = Font(bold=True, color='375623')
BAD_FONT = Font(bold=True, color='C00000')
OK_FILL = PatternFill('solid', fgColor='E2EFDA')
BAD_FILL = PatternFill('solid', fgColor='F8CBAD')


def _s(v) -> str:
    return str(v).strip() if v is not None else ''


def _num(v):
    """A price as a number ('$7.50', 7.5, '-$1.70'), or None."""
    t = _s(v).replace('$', '').replace(',', '')
    if not t or t in ('None', 'NULL'):
        return None
    try:
        return round(float(t), 2)
    except ValueError:
        return None


def _code(v) -> str:
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    t = ' '.join(_s(v).split())
    return '' if t in ('None', 'NULL') else t


# ── the raw, read independently ─────────────────────────────────────────────

def _tab(wb, name):
    """(data rows, row-1 kinds, row-2 paths, row-3 headers) of a raw tab."""
    rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
    if len(rows) < 3:
        return [], [], [], []
    return rows[3:], [_s(c) for c in rows[0]], [_s(c) for c in rows[1]], [_s(c) for c in rows[2]]


def read_raw(path):
    """Everything the report must show, straight from the raw's tabs."""
    wb = load_workbook(path, read_only=True)
    need = [t for t in ('dish_group', 'dish_item', 'modifier_group', 'modifier_item') if t not in wb.sheetnames]
    if need:
        print(f"ERROR: {path} is not a raw export — missing tab(s): {', '.join(need)}")
        sys.exit(2)

    def first(headers, name):
        return headers.index(name) if name in headers else None

    def get(r, ci):
        return _s(r[ci]) if ci is not None and ci < len(r) else ''

    # dish_item: one dish per root id (a row repeating the id is the same dish)
    rows, _k, paths, hdr = _tab(wb, 'dish_item')
    nc = first(hdr, 'dish_item')
    pcols = [(i, hdr[i]) for i in range(len(hdr)) if i < len(paths) and 'unit_price' in paths[i] and hdr[i]]
    ccols = [(i, hdr[i]) for i in range(len(hdr)) if i < len(paths) and 'unit_code' in paths[i] and hdr[i]]
    def av(name):
        return next((i for i in range(len(hdr)) if i < len(paths) and 'availability_times' in paths[i]
                     and hdr[i] == name), None)
    kind_c, day_c = av('kind'), av('day_of_week')
    date_c = [i for i in (av('start_date'), av('end_date')) if i is not None]
    dishes = OrderedDict()          # name → {'id', 'prices', 'codes', 'off', 'days', 'twins'}
    cur, cur_id = None, ''
    for r in rows:
        rid = get(r, 0) if get(r, 0).startswith('{') else ''
        if rid:
            cur, cur_id = get(r, nc), rid
            if cur and cur not in dishes:
                dishes[cur] = {'id': rid, 'prices': {}, 'codes': {}, 'off': False, 'days': set(), 'twins': 0}
            elif cur and rid != dishes[cur]['id']:
                dishes[cur]['twins'] += 1
            # a value on ANY root row of the name ($0.00 counts) — its first row, a later
            # row / version, another dish of that name: the system lists it
            if cur and any(_num(get(r, i)) is not None for i, _v in pcols):
                dishes[cur]['priced'] = True
        owner = get(r, nc) or cur
        if not owner or owner not in dishes or cur_id != dishes[owner]['id']:
            continue
        d = dishes[owner]
        if rid:
            # the dish's prices = its FIRST row's (the row Part 2 writes); a price on a
            # later row of the dish (another version, a continuation row) is noted
            first_row = not d.get('seen')
            d['seen'] = True
            for i, v in pcols:
                if _num(get(r, i)) is not None:
                    if first_row:
                        d['prices'].setdefault(v, _num(get(r, i)))
                    else:
                        d['later'] = True
            for i, v in ccols:
                if _code(get(r, i)):
                    if first_row:
                        d['codes'].setdefault(v, _code(get(r, i)))
                    else:
                        d['later'] = True
        # switched off for good: "unavailable all day" with no dates — on no particular day,
        # or (entry by entry) on all seven. A dated closure or a time window leaves it live.
        if kind_c is not None and get(r, kind_c).lower() == 'unavailable_all_day' \
                and not any(get(r, i) for i in date_c):
            day = get(r, day_c).lower() if day_c is not None else ''
            if not day:
                d['off'] = True
            else:
                d['days'].update(x for x in day.replace(',', ' ').replace(';', ' ').replace('/', ' ').split() if x)
                if len(d['days']) >= 7:
                    d['off'] = True

    # dish_group: which dishes each group lists — and which groups are switched off
    # (an availability entry on the group, read like a dish's: its dishes are not live
    # when every group that lists them is off)
    rows, _k, gpaths, hdr = _tab(wb, 'dish_group')
    gc, dc = first(hdr, 'dish_group'), first(hdr, 'dish_item')

    def gav(name):
        return next((i for i in range(len(hdr)) if i < len(gpaths) and 'availability_times' in gpaths[i]
                     and hdr[i] == name), None)
    gk, gd = gav('kind'), gav('day_of_week')
    gdates = [i for i in (gav('start_date'), gav('end_date')) if i is not None]
    groups = OrderedDict()
    g_off, g_days = set(), defaultdict(set)
    cur = None
    for r in rows:
        if get(r, 0).startswith('{') and get(r, gc):
            cur = get(r, gc)
            groups.setdefault(cur, [])
        if cur and get(r, dc) and get(r, dc) not in groups[cur]:
            groups[cur].append(get(r, dc))
        if cur and gk is not None and get(r, gk).lower() == 'unavailable_all_day' \
                and not any(get(r, i) for i in gdates):
            day = get(r, gd).lower() if gd is not None else ''
            if not day:
                g_off.add(cur)
            else:
                g_days[cur].update(x for x in day.replace(',', ' ').replace(';', ' ').replace('/', ' ').split() if x)
                if len(g_days[cur]) >= 7:
                    g_off.add(cur)
    for d, x in dishes.items():
        in_groups = [g for g, ds in groups.items() if d in ds]
        if in_groups and all(g in g_off for g in in_groups):
            x['off'] = True

    # modifier_item / modifier_group
    rows, _k, paths, hdr = _tab(wb, 'modifier_item')
    mc = first(hdr, 'modifier_item')
    mpc = [(i, hdr[i]) for i in range(len(hdr)) if i < len(paths) and 'unit_price' in paths[i] and hdr[i]]
    mods = OrderedDict()            # name → {size: price} of its first root row
    mods_priced = set()             # names with a value on ANY root row ($0.00 counts): listed
    for r in rows:
        if get(r, 0).startswith('{') and get(r, mc):
            if any(_num(get(r, i)) is not None for i, _v in mpc):
                mods_priced.add(get(r, mc))
            if get(r, mc) not in mods:
                mods[get(r, mc)] = {v: _num(get(r, i)) for i, v in mpc if _num(get(r, i)) is not None}
    rows, _k, _p, hdr = _tab(wb, 'modifier_group')
    mgc, mic = first(hdr, 'modifier_group'), first(hdr, 'modifier_item')
    mgroups = OrderedDict()
    cur = None
    for r in rows:
        if get(r, 0).startswith('{') and get(r, mgc):
            cur = get(r, mgc)
            mgroups.setdefault(cur, [])
        if cur and get(r, mic) and get(r, mic) not in mgroups[cur]:
            mgroups[cur].append(get(r, mic))

    # priced rule rows
    rules = []                      # 'modifier rule|<sheet row>'
    rule_prices = {}                # → (price, start price)
    for tab, kind in (('modifier_rule', 'modifier rule'), ('dish_rule', 'dish rule')):
        if tab not in wb.sheetnames:
            continue
        rows, _k, _p, hdr = _tab(wb, tab)
        pi, si = first(hdr, 'out_unit_price'), first(hdr, 'out_start_price')
        if pi is None:
            continue
        for n, r in enumerate(rows, 4):
            if _num(get(r, pi)) is not None or _num(get(r, si)) is not None:
                rules.append(f'{kind}|{n}')
                rule_prices[f'{kind}|{n}'] = (_num(get(r, pi)), _num(get(r, si)))
    wb.close()
    dangling = sorted({d for ds in groups.values() for d in ds if d not in dishes})
    return {'dishes': dishes, 'groups': groups, 'mods': mods, 'mods_priced': mods_priced, 'mgroups': mgroups,
            'rules': rules,
            'rule_prices': rule_prices, 'dangling': dangling, 'name_col': nc is not None}


# ── the report ──────────────────────────────────────────────────────────────

def _sheet(wb, name):
    if name not in wb.sheetnames:
        return None, []
    rows = [[c.value for c in row] for row in wb[name].iter_rows()]
    return rows, ([_s(c) for c in rows[0]] if rows else [])


def _shown(wb, tab, name_hdr, out, code=False):
    """What the sheet SHOWS must be what its hidden copy says: the name in each
    row = its hidden key, every visible price / code = its hidden baseline
    (_ref_<size>), no row hidden, the tab visible. (A report is checked as Part 1 leaves it — nobody
    has typed yet.) The rest of this check reads the hidden copies only."""
    if tab not in wb.sheetnames:
        return
    ws = wb[tab]
    if ws.sheet_state != 'visible':
        out['shown'].append(f"the {tab} tab is hidden")
    hdr = [_s(c.value) for c in ws[1]]
    if '_ref_key:name' not in hdr or name_hdr not in hdr:
        return
    nk, nc = hdr.index('_ref_key:name'), hdr.index(name_hdr)
    refs = {h[len('_ref_'):]: i for i, h in enumerate(hdr)
            if h.startswith('_ref_') and not h.startswith(('_ref_key:', '_ref_sys_'))}
    first_hidden = min((i for i, h in enumerate(hdr) if h.startswith('_ref_')), default=len(hdr))
    vis = {}
    for i, h in enumerate(hdr[:first_hidden]):
        if h in refs and h not in vis:
            vis[h] = i
    for v in refs:
        if v not in vis:
            out['shown'].append(f"{tab}: the '{v}' column is not shown")
    n_bad = 0
    for r in range(2, ws.max_row + 1):
        key = _s(ws.cell(r, nk + 1).value)
        if not key:
            continue
        if ws.row_dimensions[r].hidden:
            out['shown'].append(f"{tab} row {r} ('{key}') is hidden")
        shown = _s(ws.cell(r, nc + 1).value)
        if shown != key:
            n_bad += 1
            if n_bad <= 20:
                out['shown'].append(f"{tab} row {r}: the name shown is '{shown}', the row is '{key}'")
        for v, i in vis.items():
            a, b = ws.cell(r, i + 1).value, ws.cell(r, refs[v] + 1).value
            same = (_code(a) == _code(b)) if code else (_num(a) == _num(b) and (_num(a) is not None or _s(a) == _s(b)))
            if not same:
                n_bad += 1
                if n_bad <= 20:
                    out['shown'].append(f"{tab} row {r} '{key}' [{v}]: the sheet shows '{_s(a)}', "
                                        f"its hidden copy says '{_s(b)}'")
    if n_bad > 20:
        out['shown'].append(f"{tab}: … and {n_bad - 20} more cells that do not show their hidden copy")


def read_report(wb):
    out = {'dish_rows': defaultdict(dict), 'dish_groups': defaultdict(set), 'codes': None,
           'mod_rows': defaultdict(dict), 'mod_groups': defaultdict(set), 'rules': None, 'status': {},
           'has_status': False, 'shown': [], 'rule_shown': {}}
    _shown(wb, 'Dish Item', 'Dish Name:Primary', out)
    _shown(wb, 'Modifier Summary', 'Modifier Item', out)
    _shown(wb, 'Dish Code', 'Dish Name:Primary', out, code=True)
    rows, hdr = _sheet(wb, 'Dish Item')
    if rows is None:
        print("ERROR: the report has no 'Dish Item' tab — is it an action3 report?")
        sys.exit(2)
    if '_ref_key:name' not in hdr:
        print("ERROR: the report has no hidden row keys (_ref_key) — it was made by an older Part 1 or "
              "saved by an app that dropped them. Re-run Part 1.")
        sys.exit(2)
    gk, nk = hdr.index('_ref_key:group'), hdr.index('_ref_key:name')
    sk = hdr.index('_ref_key:status') if '_ref_key:status' in hdr else None
    out['has_status'] = sk is not None
    syss = {h[len('_ref_sys_'):]: i for i, h in enumerate(hdr) if h.startswith('_ref_sys_')}
    for r in rows[1:]:
        name = _s(r[nk]) if nk < len(r) else ''
        if not name:
            continue
        out['dish_groups'][name].add(_s(r[gk]))
        if sk is not None and sk < len(r) and _s(r[sk]):
            out['status'][name] = _s(r[sk])
        for v, i in syss.items():
            if i < len(r) and _num(r[i]) is not None:
                out['dish_rows'][name].setdefault(v, _num(r[i]))
        out['dish_rows'].setdefault(name, {})
    out['dish_sizes'] = set(syss)

    rows, hdr = _sheet(wb, 'Dish Code')
    if rows is not None and '_ref_key:name' in hdr:
        nk = hdr.index('_ref_key:name')
        refs = {h[len('_ref_'):]: i for i, h in enumerate(hdr)
                if h.startswith('_ref_') and not h.startswith('_ref_key:')}
        out['codes'] = defaultdict(dict)
        for r in rows[1:]:
            name = _s(r[nk]) if nk < len(r) else ''
            for v, i in refs.items():
                if name and i < len(r) and _code(r[i]):
                    out['codes'][name].setdefault(v, _code(r[i]))

    rows, hdr = _sheet(wb, 'Modifier Summary')
    if rows is not None and '_ref_key:name' in hdr:
        gk, nk = hdr.index('_ref_key:group'), hdr.index('_ref_key:name')
        refs = {h[len('_ref_'):]: i for i, h in enumerate(hdr)
                if h.startswith('_ref_') and not h.startswith(('_ref_key:', '_ref_sys_'))}
        for r in rows[1:]:
            name = _s(r[nk]) if nk < len(r) else ''
            if not name:
                continue
            out['mod_groups'][name].add(_s(r[gk]))
            for v, i in refs.items():
                if i < len(r) and _num(r[i]) is not None:
                    out['mod_rows'][name].setdefault(v, _num(r[i]))
            out['mod_rows'].setdefault(name, {})
        out['mod_sizes'] = set(refs)
    else:
        out['mod_sizes'] = set()

    rows, hdr = _sheet(wb, RULES_TAB)
    if rows is not None:
        if wb[RULES_TAB].sheet_state != 'visible':
            out['shown'].append(f"the {RULES_TAB} tab is hidden")
        hi = next((i for i, r in enumerate(rows) if '_ref_key' in [_s(c) for c in r]), None)
        if hi is not None:
            h_ = [_s(c) for c in rows[hi]]
            ki = h_.index('_ref_key')
            pc, sc = (h_.index('Price') if 'Price' in h_ else None), (h_.index('Start price') if 'Start price' in h_ else None)
            out['rules'] = {_s(r[ki]) for r in rows[hi + 1:] if ki < len(r) and _s(r[ki])}
            for r in rows[hi + 1:]:
                if ki < len(r) and _s(r[ki]):
                    out['rule_shown'][_s(r[ki])] = (_num(r[pc]) if pc is not None and pc < len(r) else None,
                                                    _num(r[sc]) if sc is not None and sc < len(r) else None)
    return out


# ── compare ─────────────────────────────────────────────────────────────────

def check(raw, rep):
    """→ (lines, problems). lines = [(label, system count, report count, ok)]."""
    problems = []           # human-readable, each one thing of the system that is not in the report
    lines = []
    groups = raw['groups']
    # the dishes the system lists: a value in some size ($0.00 counts); one with no
    # value at all is not listed — not expected here (noted if the report has it)
    dishes = OrderedDict((d, x) for d, x in raw['dishes'].items() if x.get('priced'))
    unlisted = [d for d, x in raw['dishes'].items() if not x.get('priced')]
    extra_listed = [d for d in unlisted if d in rep['dish_rows']]

    missing = [d for d in dishes if d not in rep['dish_rows']]
    for d in missing:
        problems.append(f"dish '{d}' is not on Dish Item")
    lines.append(('Dishes in the system with a price ($0.00 counts)', len(dishes), len(dishes) - len(missing),
                  not missing))
    lines.append(('  not listed — no value in any size (the system does not list them)', len(unlisted),
                  None, True))

    grouped = {d for ds in groups.values() for d in ds}
    off = [d for d in dishes if dishes[d]['off']]
    bare = [d for d in dishes if not dishes[d]['prices']]      # rare: priced on another row / dish of the name
    loose = [d for d in dishes if d not in grouped]            # under NO_GROUP — live unless switched off
    not_live = {d for d in off + bare}
    lines.append(('  live', len(dishes) - len(not_live), None, True))
    loose_live = [d for d in loose if d not in not_live]
    if loose_live:
        lines.append((f"  of which in no dish group (under '{NO_GROUP}')", len(loose_live), None, True))
    why_off = f'switched off {len(off)}' + (f', no price on its first row {len(bare)}' if bare else '')
    if rep['has_status']:
        # the report greys a dish (keeps it out of the comparison) exactly when it is not
        # live — a live dish shown grey is as good as missing; one shown live that is not,
        # gets paper prices it should be asked about first
        grey = {d for d, st in rep['status'].items() if any(p.strip() in NOT_LIVE for p in st.split('+'))}
        wrong_grey = sorted(d for d in grey if d in dishes and d not in not_live)
        wrong_live = sorted(d for d in not_live if d in rep['dish_rows'] and d not in grey)
        for d in wrong_grey:
            problems.append(f"dish '{d}' is live in the system but the report lists it as not live "
                            f"({rep['status'][d]})")
        for d in wrong_live:
            why = ', '.join(w for w, hit in (('switched off', d in off),
                                             ('no price on the row Part 2 writes', d in bare)) if hit)
            problems.append(f"dish '{d}' is not live in the system ({why}) but the report lists it as live")
        shown = len([d for d in not_live if d in grey])
        lines.append((f'  not live — grey rows ({why_off})', len(not_live), shown,
                      not wrong_grey and not wrong_live and shown == len(not_live)))
    else:
        lines.append((f'  not live ({why_off})', len(not_live), None, True))

    want_groups = [g for g, ds in groups.items() if any(d in dishes for d in ds)]
    shown_groups = {g for gs in rep['dish_groups'].values() for g in gs}
    gm = [g for g in want_groups if g not in shown_groups]
    for g in gm:
        problems.append(f"dish group '{g}' has no row on Dish Item")
    lines.append(('Dish groups (with a priced dish)', len(want_groups), len(want_groups) - len(gm), not gm))
    n_list = n_list_ok = 0
    for g, ds in groups.items():
        for d in ds:
            if d not in dishes:
                continue
            n_list += 1
            if g in rep['dish_groups'].get(d, ()):
                n_list_ok += 1
            elif d in rep['dish_rows']:
                problems.append(f"dish '{d}' is not listed under its dish group '{g}'")
    for d in loose:
        n_list += 1
        if NO_GROUP in rep['dish_groups'].get(d, ()):
            n_list_ok += 1
        elif d in rep['dish_rows']:
            problems.append(f"dish '{d}' (in no dish group) is not listed under '{NO_GROUP}'")
    lines.append(('Dish listings (a dish under each of its groups)', n_list, n_list_ok, n_list == n_list_ok))

    n_price = n_price_ok = 0
    for d, x in dishes.items():
        for v, p in x['prices'].items():
            n_price += 1
            got = rep['dish_rows'].get(d, {}).get(v)
            if got is not None and abs(got - p) < 0.005:
                n_price_ok += 1
            elif d in rep['dish_rows']:
                problems.append(f"price of '{d}' [{v}] — system {p:.2f}, report "
                                f"{'nothing' if got is None else f'{got:.2f}'}")
    lines.append(('Dish prices (dish × size)', n_price, n_price_ok, n_price == n_price_ok))
    sizes = {v for x in dishes.values() for v in x['prices']}
    sm = sorted(sizes - rep['dish_sizes'])
    for v in sm:
        problems.append(f"size '{v}' has prices in the system but no column on Dish Item")
    lines.append(('Sizes with a dish price', len(sizes), len(sizes) - len(sm), not sm))

    n_code = sum(len(x['codes']) for x in dishes.values())
    if n_code:
        ok = 0
        for d, x in dishes.items():
            for v, c in x['codes'].items():
                if rep['codes'] is not None and rep['codes'].get(d, {}).get(v) == c:
                    ok += 1
                elif d in rep['dish_rows']:
                    problems.append(f"dish code of '{d}' [{v}] ('{c}') is not on the Dish Code tab")
        lines.append(('Dish codes (dish × size)', n_code, ok, n_code == ok))

    mgroups = raw['mgroups']
    # a value in some size on any of its rows ($0.00 counts); the prices checked are its first row's
    mods = OrderedDict((m, p) for m, p in raw['mods'].items() if m in raw['mods_priced'])
    m_unlisted = [m for m in raw['mods'] if m not in mods]
    extra_mods = [m for m in m_unlisted if m in rep['mod_rows']]
    mm = [m for m in mods if m not in rep['mod_rows']]
    for m in mm:
        problems.append(f"modifier '{m}' is not on Modifier Summary")
    lines.append(('Modifier items in the system with a price ($0.00 counts)', len(mods), len(mods) - len(mm),
                  not mm))
    lines.append(('  of which 0.00 today (ordinary rows)', sum(1 for p in mods.values()
                                                             if p and all(abs(v) < 0.005 for v in p.values())), None, True))
    lines.append(('  not listed — no value in any size', len(m_unlisted), None, True))
    want_mg = [g for g, items in mgroups.items() if any(i in mods for i in items)]
    shown_mg = {g for gs in rep['mod_groups'].values() for g in gs}
    mgm = [g for g in want_mg if g not in shown_mg]
    for g in mgm:
        problems.append(f"modifier group '{g}' has no row on Modifier Summary")
    lines.append(('Modifier groups (with a priced item)', len(want_mg), len(want_mg) - len(mgm), not mgm))
    n_ml = n_ml_ok = 0
    in_group = set()
    for g, items in mgroups.items():
        for m in items:
            if m not in mods:
                continue
            in_group.add(m)
            n_ml += 1
            if g in rep['mod_groups'].get(m, ()):
                n_ml_ok += 1
            elif m in rep['mod_rows']:
                problems.append(f"modifier '{m}' is not listed under its group '{g}'")
    for m in mods:
        if m not in in_group:
            n_ml += 1
            if NO_MOD_GROUP in rep['mod_groups'].get(m, ()):
                n_ml_ok += 1
            elif m in rep['mod_rows']:
                problems.append(f"modifier '{m}' (in no modifier group) is not listed under '{NO_MOD_GROUP}'")
    lines.append(('Modifier listings (an item under each of its groups)', n_ml, n_ml_ok, n_ml == n_ml_ok))
    n_mp = n_mp_ok = 0
    for m, prices in mods.items():
        for v, p in prices.items():
            n_mp += 1
            got = rep['mod_rows'].get(m, {}).get(v)
            if got is not None and abs(got - p) < 0.005:
                n_mp_ok += 1
            elif m in rep['mod_rows']:
                problems.append(f"price of modifier '{m}' [{v}] — system {p:.2f}, report "
                                f"{'nothing' if got is None else f'{got:.2f}'}")
    lines.append(('Modifier prices (item × size)', n_mp, n_mp_ok, n_mp == n_mp_ok))

    rules = raw['rules']
    if rules:
        got = rep['rules'] or set()
        rm = [k for k in rules if k not in got]
        for k in rm[:50]:
            kind, row = k.split('|')
            problems.append(f"{kind} row {row} (it carries a price) is not on the {RULES_TAB} tab")
        if len(rm) > 50:
            problems.append(f"… and {len(rm) - 50} more priced rule rows")
        lines.append(('Price rules (modifier_rule / dish_rule rows with a price)', len(rules),
                      len(rules) - len(rm), not rm))
        bad_p = [k for k in rules if k in got and rep['rule_shown'].get(k) != raw['rule_prices'].get(k)]
        for k in bad_p[:20]:
            kind, row = k.split('|')
            sh, sy = rep['rule_shown'].get(k), raw['rule_prices'].get(k)
            problems.append(f"{kind} row {row}: the {RULES_TAB} tab shows price {sh[0]} / start {sh[1]}, the "
                            f"system has {sy[0]} / {sy[1]}")
    # what the sheet shows = what its hidden copy says (see _shown)
    for p_ in rep['shown']:
        problems.append(p_)
    lines.append(('Shown as it is (names, prices, codes = their hidden copies; nothing hidden)', None,
                  'yes' if not rep['shown'] else f"{len(rep['shown'])} problem(s)", not rep['shown']))
    twins = [d for d, x in dishes.items() if x['twins']]
    later = [d for d, x in dishes.items() if x.get('later')]
    return lines, problems, {'twins': twins, 'not_live': len(not_live), 'dangling': raw.get('dangling', []),
                             'later': later, 'extra_listed': extra_listed + extra_mods}


# ── write the Summary block ─────────────────────────────────────────────────

def write_summary(wb, lines, problems, extra):
    if 'Summary' not in wb.sheetnames:
        return
    ws = wb['Summary']
    # idempotent: drop a previous block — its own rows only, from its title to
    # its "Checked …" line (price_inference may have appended after it)
    start = next((r for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=1).value == CHECK_TITLE), None)
    if start:
        end = next((r for r in range(start, ws.max_row + 1)
                    if str(ws.cell(row=r, column=1).value or '').startswith(CHECK_DONE)), ws.max_row)
        ws.delete_rows(start, end - start + 1)
    last = 0
    for row in ws.iter_rows():
        if any(c.value is not None for c in row):
            last = row[0].row
    top = ws.cell(row=2, column=1)
    if problems:
        top.value = (f'{CHECK_LINE} !! INCOMPLETE — {len(problems)} thing(s) of the system are NOT in this '
                     f'report (list at the bottom of this tab). Do not use it.')
        top.font, top.fill = BAD_FONT, BAD_FILL
    else:
        n = {label: s for label, s, _r, _ok in lines}
        top.value = (f"{CHECK_LINE} every dish ({n.get('Dishes in the system with a price ($0.00 counts)', 0)}), "
                     f"dish price ({n.get('Dish prices (dish × size)', 0)}) and modifier "
                     f"({n.get('Modifier items in the system with a price ($0.00 counts)', 0)}) the system lists "
                     f"is in this report ✔ — "
                     f"{extra['not_live']} dish(es) not live are grey (Questionnaire P-OFF). "
                     f"Details at the bottom of this tab.")
        top.font, top.fill = OK_FONT, OK_FILL
    r = last + 2
    ws.cell(row=r, column=1, value=CHECK_TITLE).font = Font(bold=True, size=12)
    r += 1
    for ci, h in enumerate(['', 'In the system', 'In this report', ''], 1):
        ws.cell(row=r, column=ci, value=h).font = Font(bold=True)
    r += 1
    for label, sys_n, rep_n, ok in lines:
        ws.cell(row=r, column=1, value=label)
        if sys_n is not None:
            ws.cell(row=r, column=2, value=sys_n)
        if rep_n is not None:
            ws.cell(row=r, column=3, value=rep_n)
            c = ws.cell(row=r, column=4, value='✔' if ok else '!! MISSING')
            c.font = OK_FONT if ok else BAD_FONT
        r += 1
    if extra['twins']:
        ws.cell(row=r, column=1, value=(f"Note: {len(extra['twins'])} name(s) are used by more than one dish in "
                                        f"the system — the report shows the first: {', '.join(extra['twins'][:10])}"))
        r += 1
    if extra.get('extra_listed'):
        ws.cell(row=r, column=1, value=(
            f"Note: {len(extra['extra_listed'])} item(s) with no value in any size (the system does not list "
            f"them) are in this report anyway: {', '.join(extra['extra_listed'][:10])}"))
        r += 1
    if extra.get('dangling'):
        ws.cell(row=r, column=1, value=(
            f"Note: {len(extra['dangling'])} name(s) are listed by a dish group but have no dish behind them in "
            f"the system (nothing to show): {', '.join(extra['dangling'][:10])}"
            + (f" … +{len(extra['dangling']) - 10} more" if len(extra['dangling']) > 10 else '')))
        r += 1
    c = ws.cell(row=r, column=1, value=(
        'RESULT: COMPLETE — nothing in the system is missing from this report.' if not problems else
        f'RESULT: !! INCOMPLETE — {len(problems)} thing(s) missing:'))
    c.font = OK_FONT if not problems else BAD_FONT
    r += 1
    for p in problems[:200]:
        ws.cell(row=r, column=1, value=f'  - {p}').font = BAD_FONT
        r += 1
    ws.cell(row=r, column=1, value=f'{CHECK_DONE}{datetime.datetime.now().strftime("%Y-%m-%d %H:%M")} '
                                   f'(report_check.py, against the raw export)').font = Font(color='808080')


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('raw', help='the raw export the report was made from (.xlsx)')
    ap.add_argument('report', help='the finished Price Comparison Report (.xlsx) — updated in place')
    ap.add_argument('--no-write', action='store_true', help='check only; leave the report untouched')
    args = ap.parse_args()

    import os
    for what, path in (('raw export', args.raw), ('report', args.report)):
        if not os.path.isfile(path):
            print(f"CANNOT CHECK: the {what} was not found: {path} — check the path and run again "
                  f"(this is not a verdict on the report).")
            return 2
    try:
        raw = read_raw(args.raw)
        wb = load_workbook(args.report)
    except SystemExit:
        raise
    except Exception as e:              # not a workbook, half-written, locked …
        print(f"CANNOT CHECK: a file could not be opened as a workbook ({type(e).__name__}: {e}) — "
              f"check both paths and run again (this is not a verdict on the report).")
        return 2
    if not raw['dishes']:
        print(f"CANNOT CHECK: no dish found in the raw's dish_item tab ({args.raw}) — the wrong file, or the "
              f"export's layout is not what this check knows (root-id column, a 'dish_item' name column). "
              f"This is not a verdict on the report.")
        return 2
    rep = read_report(wb)
    lines, problems, extra = check(raw, rep)

    print('=' * 60)
    print('  SYSTEM CHECK — is everything in the system in the report?')
    for label, sys_n, rep_n, ok in lines:
        left = f'{sys_n}' if sys_n is not None else ''
        right = '' if rep_n is None else (f'  report {rep_n}  ' + ('OK' if ok else '!! MISSING'))
        print(f'  {label + ":":62}{left:>6}{right}')
    if extra['twins']:
        print(f"  Note: name(s) used by more than one dish (the report shows the first): "
              f"{', '.join(extra['twins'][:10])}")
    if extra.get('later'):
        print(f"  Note: {len(extra['later'])} dish(es) carry prices on a later row (another version, or a "
              f"continuation row) — the cells show the first row's (the one Part 2 writes), the dish's note names "
              f"the others: {', '.join(extra['later'][:10])}")
    if extra.get('extra_listed'):
        print(f"  Note: {len(extra['extra_listed'])} item(s) with no value in any size (the system does not list "
              f"them) are in the report anyway: {', '.join(extra['extra_listed'][:10])}")
    if extra['dangling']:
        print(f"  Note: {len(extra['dangling'])} name(s) a dish group lists have no dish_item row (nothing to "
              f"show — tell the user): {', '.join(extra['dangling'][:10])}"
              + (f" … +{len(extra['dangling']) - 10} more" if len(extra['dangling']) > 10 else ''))
    if problems:
        print(f'\n  !! INCOMPLETE REPORT — {len(problems)} thing(s) of the system are NOT in the report:')
        for p in problems[:60]:
            print(f'     - {p}')
        if len(problems) > 60:
            print(f'     … and {len(problems) - 60} more')
        print('  Do NOT ship this report. Re-run Part 1 from a fresh fetch; if it repeats, send this '
              'output to the maintainer.')
    else:
        print('  RESULT: COMPLETE — nothing in the system is missing from the report.')
    print('=' * 60)

    if not args.no_write:
        write_summary(wb, lines, problems, extra)
        wb.save(args.report)
    wb.close()
    return 1 if problems else 0


if __name__ == '__main__':
    sys.exit(main())
