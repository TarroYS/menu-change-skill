#!/usr/bin/env python3
"""
part2_check.py — did EVERY change the report asks for reach the draft?
======================================================================

Standalone script. Dependencies: openpyxl only. Part 2, run right AFTER
`wsheet_xlsx_bridge.py to-tsv` and BEFORE staging the draft (and before any
change Wonka makes with its own tooling).

Usage:
    python part2_check.py <edited_report.xlsx> <raw_before.xlsx> <after> [--dir <content_dir>]

      <raw_before.xlsx>  the raw Part 2 started from (bridge to-xlsx of the fresh fetch)
      <after>            the TSV dir after to-tsv (what will be staged) — or, with
                         no wsheet, the final_raw.xlsx

Why this exists (2026-11-18):
    "Part 2 sometimes does not apply a change that is in the Excel." Every
    script reports what it holds back, but each in its own corner, and nothing
    checked the end result. This script does, on its own (it shares no code
    with action4 / action5 / apply):

      1. It lists every instruction in the edited report — a price Part 1
         changed (blue / pink / purple) or a cell the specialist edited — on
         Dish Item, Modifier Summary, Modifier Rule, the Fried Specialty price
         tables and Dish Code.
      2. For each one it looks at <after>: is the price / code there now?
      3. If not, part2_summary.json must say why (not a valid price, a guard, a
         conflict, drift, an emptied cell, a row Part 1 did not make …).
      4. It also checks the other way round: every price / code that differs
         between <raw_before> and <after> must be one the report asked for.

    It writes the result to part2_summary.json (key "check"; part2_report.py
    prints it) and prints it.

Exit codes:
    0  every instruction is applied, or listed with the reason it was not;
       nothing was changed that the report did not ask for.
    1  NOT ACCOUNTED FOR — a change is neither in <after> nor explained, or a
       cell changed that nobody asked for. Do NOT stage the draft; the list
       says which.
    2  cannot run (a file is missing, or the report has no hidden baselines).
"""
import argparse
import json
import os
import re
import sys
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation

try:
    from openpyxl import load_workbook
except ImportError:
    print("ERROR: openpyxl required. Install: pip install openpyxl")
    sys.exit(2)

MRV_TAB, FS_TAB, CODE_TAB = 'Modifier Rule', 'Fried Specialty', 'Dish Code'
DATA_TAB = 'Modifier'       # the raw modifier data behind Modifier Summary — Part 2 reads no price there
FS_TABLES = ('PRICE DIFFERENCE — ', 'ABSOLUTE PRICE — ')
FS_FULL = 'FULL PRICE — '
FS_STOPS = ('HOW THE PAPER WAS READ', 'FULL PRICE — ', 'PRICE DIFFERENCE', 'ABSOLUTE PRICE — ', 'NOTES → WONKA',
            'FRIED SPECIALTY — ', 'COLUMN → MODIFIER', 'DISH NAME MAPPING', 'PROPAGATION DETAIL')
FS_MARKERS = ('no rule', 'no price', 'several rules')
PAPER_SUFFIX = ' · paper'
REMOVED = 'x'               # an instruction to remove the price / code
INVALID = '?'               # typed, but not a price / code: must be reported, never applied


# characters an .xlsx cannot hold (openpyxl's ILLEGAL_CHARACTERS_RE): the bridge drops them
# in to-xlsx and keeps the TSV's bytes, so the menu before (.xlsx) and after (TSV) are
# compared without them
_ILLEGAL = re.compile(r'[\000-\010]|[\013-\014]|[\016-\037]')


def _s(v) -> str:
    return _ILLEGAL.sub('', str(v)).strip() if v is not None else ''


def _price(v):
    """A price cell as a number of cents-rounded dollars (half away from zero,
    like the sheet shows it), or None when it is not a plain price."""
    if v is None or isinstance(v, bool):
        return None
    t = str(v).strip().replace('$', '').replace(',', '') if not isinstance(v, (int, float)) else repr(float(v))
    if not t:
        return None
    try:
        d = Decimal(t)
    except (InvalidOperation, ValueError):
        return None
    if not d.is_finite():
        return None
    return float(d.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)) + 0.0


def _same(a, b) -> bool:
    pa, pb = _price(a), _price(b)
    if pa is not None and pb is not None:
        return abs(pa - pb) < 0.005
    return _s(a).lower() == _s(b).lower()


def _typed(v):
    """What a typed cell asks for: a price (float), REMOVED, INVALID, or None (blank)."""
    if v is None or _s(v) == '':
        return None
    if isinstance(v, str) and v.strip().lower() == 'x':
        return REMOVED
    if isinstance(v, str) and v.strip().startswith('='):
        return INVALID                  # a formula with no saved value
    if isinstance(v, str) and any(ch in v for ch in ',%'):
        return INVALID
    p = _price(v)
    return INVALID if p is None else p


def _code(v) -> str:
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return ' '.join(_s(v).split())


# ── the live menu: before and after ─────────────────────────────────────────

def load_tabs(path, tabs):
    """{tab: [[cell text]]} from a raw .xlsx or a wsheet TSV dir."""
    out = {}
    if os.path.isdir(path):
        for t in tabs:
            p = os.path.join(path, f'{t}.tsv')
            if os.path.isfile(p):
                with open(p, encoding='utf-8') as f:
                    lines = f.read().split('\n')
                if lines and lines[-1] == '':
                    lines.pop()
                out[t] = [ln.split('\t') for ln in lines]
        return out
    wb = load_workbook(path, read_only=True, data_only=True)
    for t in tabs:
        if t in wb.sheetnames:
            out[t] = [['' if c is None else str(c) for c in row] for row in wb[t].iter_rows(values_only=True)]
    wb.close()
    return out


def live_items(tabs, tab, name_hdr, marker):
    """{name: [ {size: cell text} for each root row with that name ]} for the
    row-2 columns whose path holds `marker` ('unit_price' / 'unit_code')."""
    rows = tabs.get(tab) or []
    if len(rows) < 3:
        return {}, set()
    paths, hdr = [_s(c) for c in rows[1]], [_s(c) for c in rows[2]]
    if name_hdr not in hdr:
        return {}, set()
    nc = hdr.index(name_hdr)
    cols = {}
    for i, h in enumerate(hdr):
        if h and i < len(paths) and marker in paths[i].lower() and h not in cols:
            cols[h] = i
    out = defaultdict(list)
    for r in rows[3:]:
        if not r or not _s(r[0]).startswith('{'):
            continue
        name = _s(r[nc]) if nc < len(r) else ''
        if name:
            out[name].append({v: (_s(r[i]) if i < len(r) else '') for v, i in cols.items()})
    return out, set(cols)


def live_rules(tabs):
    """{(dish_group, dish_item, variant, modifier_item): [out_unit_price text]}"""
    rows = tabs.get('modifier_rule') or []
    if len(rows) < 3:
        return {}
    hdr = [_s(c) for c in rows[2]]
    need = ('out_unit_price', 'dish_group', 'dish_item', 'variant', 'modifier_item')
    if any(k not in hdr for k in need):
        return {}
    ix = {k: hdr.index(k) for k in need}
    out = defaultdict(list)
    for r in rows[3:]:
        g = lambda k: (_s(r[ix[k]]) if ix[k] < len(r) else '')
        if not any(_s(c) for c in r):
            continue
        out[(g('dish_group'), g('dish_item'), g('variant'), g('modifier_item'))].append(g('out_unit_price'))
    return out


# ── the instructions in the report ──────────────────────────────────────────

def _rows(wb, wbc, tab):
    """Cell values of a tab; a formula counts by its saved value."""
    if tab not in wb.sheetnames:
        return None
    raw = [[c.value for c in row] for row in wb[tab].iter_rows()]
    cached = [list(r) for r in wbc[tab].iter_rows(values_only=True)]
    for ri, row in enumerate(raw):
        for ci, v in enumerate(row):
            if isinstance(v, str) and v.startswith('='):
                cv = cached[ri][ci] if ri < len(cached) and ci < len(cached[ri]) else None
                row[ci] = cv if cv is not None else v
    return raw


def _keyed(rows):
    hdr = [_s(c) for c in rows[0]]
    if '_ref_key:name' not in hdr:
        return hdr, None
    gk, nk = hdr.index('_ref_key:group'), hdr.index('_ref_key:name')
    return hdr, {(_s(r[gk]), _s(r[nk])): r for r in rows[1:] if nk < len(r) and _s(r[nk])}


def grid_instructions(wb, wbc, tab, name_hdr, with_sys):
    """Dish Item / Modifier Summary → {(name, size): {'edits': [...], 'part1': [...], 'rows': [...]}}.
    An edit = the cell differs from its hidden _ref_; a Part 1 change = it
    equals its _ref_, which differs from the hidden system price (_ref_sys_)."""
    rows = _rows(wb, wbc, tab)
    if not rows:
        return None
    hdr, hidden = _keyed(rows)
    if hidden is None:
        hidden = {}                     # no row keys: each row's own hidden columns (as action4 / action5)
    nc = hdr.index(name_hdr) if name_hdr in hdr else 1      # (renamed header: by position, as Part 2)
    refs = {h[len('_ref_'):]: i for i, h in enumerate(hdr)
            if h.startswith('_ref_') and not h.startswith(('_ref_sys_', '_ref_key:'))}
    if not refs:
        return None
    syss = {h[len('_ref_sys_'):]: i for i, h in enumerate(hdr) if h.startswith('_ref_sys_')} if with_sys else {}
    first_hidden = min(i for i, h in enumerate(hdr) if h.startswith('_ref_'))
    vis = {}
    for i, h in enumerate(hdr[:first_hidden]):
        if h in refs and h not in vis:
            vis[h] = i
    out = defaultdict(lambda: {'edits': [], 'part1': [], 'rows': [], 'cleared': False})
    for ri, r in enumerate(rows[1:], 2):
        name = _s(r[nc]) if nc < len(r) else ''
        if not name:
            continue
        hid = hidden.get((_s(r[0]), name), r)
        for v in refs:
            if v in vis or v not in syss:
                continue
            # the size's visible column was deleted: a Part 1 change in it is still an instruction
            ref = hid[refs[v]] if refs[v] < len(hid) else None
            sv = hid[syss[v]] if syss[v] < len(hid) else None
            if _price(ref) is not None and not _same(ref, sv):
                out[(name, v)]['part1'].append(_price(ref))
                out[(name, v)]['rows'].append(ri)
        for v, ci in vis.items():
            val = r[ci] if ci < len(r) else None
            ref = hid[refs[v]] if refs[v] < len(hid) else None
            if _s(val) == '':
                if _s(ref) != '':       # emptied by the specialist: held, and must be reported
                    out[(name, v)]['cleared'] = True
                    out[(name, v)]['rows'].append(ri)
                continue
            if not _same(val, ref):
                out[(name, v)]['edits'].append(_typed(val))
                out[(name, v)]['rows'].append(ri)
            elif v in syss:
                sv = hid[syss[v]] if syss[v] < len(hid) else None
                if not _same(ref, sv):
                    out[(name, v)]['part1'].append(_price(val))
                    out[(name, v)]['rows'].append(ri)
    return out


RULES_TAB = 'Price Rules'    # action3's reference list of priced rules — Part 2 writes no rule from it
RULE_WATCHED = ('Enabled', 'Price', 'Start price', 'From qty')


def rules_tab_changes(wb, wbc):
    """[(rule #, column, now, sheet row)] — cells of the Price Rules tab that no
    longer hold what Part 1 wrote (hidden _ref:<column>, looked up by the row's
    '#'). Never applied, so each must be REPORTED."""
    rows = _rows(wb, wbc, RULES_TAB)
    if not rows:
        return []
    hi = next((i for i, r in enumerate(rows) if '_ref_key' in [_s(c) for c in r]), None)
    if hi is None:
        return []
    hdr = [_s(c) for c in rows[hi]]
    col = {h: i for i, h in enumerate(hdr) if h}
    if '_ref:#' not in col or '#' not in col:
        return []
    base = {_s(r[col['_ref:#']]): r for r in rows[hi + 1:] if col['_ref:#'] < len(r) and _s(r[col['_ref:#']])}

    def norm(v):
        p = _price(v)
        return p if p is not None else _s(v).lower()
    out = []
    for ri in range(hi + 1, len(rows)):
        r = rows[ri]
        num = _s(r[col['#']]) if col['#'] < len(r) else ''
        b = base.get(num)
        if b is None:
            continue
        for h in RULE_WATCHED:
            if h in col and f'_ref:{h}' in col:
                now = r[col[h]] if col[h] < len(r) else None
                was = b[col[f'_ref:{h}']] if col[f'_ref:{h}'] < len(b) else None
                if norm(now) != norm(was):
                    out.append((num, h, now, ri + 1))
    return out


def data_tab_changes(wb, wbc):
    """[(item, size, value now, sheet row)] — cells of the raw 'Modifier' tab
    (the system's data behind Modifier Summary) that no longer hold what Part 1
    wrote, i.e. the Summary's hidden baseline for that item and size. Part 2
    never reads a price there, so each is something the specialist typed in the
    wrong place: it must be REPORTED (it is never applied)."""
    rows, ms = _rows(wb, wbc, DATA_TAB), _rows(wb, wbc, 'Modifier Summary')
    if not rows or not ms:
        return []
    mh, dh = [_s(c) for c in ms[0]], [_s(c) for c in rows[0]]
    if 'Modifier Name:Primary' not in dh:
        return []
    refs = {h[len('_ref_'):]: i for i, h in enumerate(mh)
            if h.startswith('_ref_') and not h.startswith(('_ref_sys_', '_ref_key:'))}
    if not refs:
        return []
    nk = mh.index('_ref_key:name') if '_ref_key:name' in mh else (
        mh.index('Modifier Item') if 'Modifier Item' in mh else 1)
    base = {}
    for r in ms[1:]:
        name = _s(r[nk]) if nk < len(r) else ''
        if name and name not in base:
            base[name] = {v: (r[i] if i < len(r) else None) for v, i in refs.items()}
    nc = dh.index('Modifier Name:Primary')
    cols = {}
    for i, h in enumerate(dh):
        if h in refs and h not in cols:
            cols[h] = i
    out = []
    for ri, r in enumerate(rows[1:], 2):
        name = _s(r[nc]) if nc < len(r) else ''
        if name not in base:
            continue
        for v, i in cols.items():
            val = r[i] if i < len(r) else None
            if not _same(val, base[name][v]):
                out.append((name, v, val, ri))
    return out


def code_instructions(wb, wbc):
    rows = _rows(wb, wbc, CODE_TAB)
    if not rows:
        return None
    hdr, hidden = _keyed(rows)
    if hidden is None:
        return None
    nc = hdr.index('Dish Name:Primary') if 'Dish Name:Primary' in hdr else 1
    refs = {h[len('_ref_'):]: i for i, h in enumerate(hdr)
            if h.startswith('_ref_') and not h.startswith('_ref_key:')}
    first_hidden = min(i for i, h in enumerate(hdr) if h.startswith('_ref_'))
    vis = {}
    for k, v in enumerate(refs):
        if v in hdr[:first_hidden]:
            vis[v] = hdr.index(v)
        elif 3 + k < first_hidden and hdr[3 + k] == v + PAPER_SUFFIX:
            vis[v] = 3 + k              # its paper column pasted over it, header and all
    out = defaultdict(lambda: {'edits': [], 'rows': [], 'cleared': False})
    for ri, r in enumerate(rows[1:], 2):
        name = _s(r[nc]) if nc < len(r) else ''
        if not name:
            continue
        hid = hidden.get((_s(r[0]), name), r)
        for v, ci in vis.items():
            val = r[ci] if ci < len(r) else None
            ref = hid[refs[v]] if refs[v] < len(hid) else None
            if _code(val) == '' and _code(ref) != '':
                out[(name, v)]['cleared'] = True        # emptied: no instruction, must be reported
                out[(name, v)]['rows'].append(ri)
                continue
            if _code(val) == '' or _code(val) == _code(ref):
                continue
            c = _code(val)
            bad = (any(ch in str(val) for ch in '\n\r\t') or len(str(val)) > 128 or c.startswith('=')
                   or not c.replace('#', '').replace('-', '').replace('.', '').replace(' ', ''))
            out[(name, v)]['edits'].append(REMOVED if c.lower() == 'x' else (INVALID if bad else c))
            out[(name, v)]['rows'].append(ri)
    return out


def rule_instructions(wb, wbc):
    """Modifier Rule tab + Fried Specialty price tables → {key: {'mr': …, 'fs': […], 'full': bool}};
    key = (dish_group, dish_item, variant, modifier_item)."""
    out = defaultdict(lambda: {'mr': [], 'fs': [], 'full': False, 'mr_cleared': False, 'fs_cleared': False})
    has_mr = False
    rows = _rows(wb, wbc, MRV_TAB)
    if rows:
        hi = next((i for i, r in enumerate(rows) if r and _s(r[0]) == 'out_is_enabled'), None)
        if hi is not None:
            has_mr = True
            hdr = [_s(c) for c in rows[hi]]
            ix = {k: hdr.index(k) for k in ('out_unit_price', 'dish_group', 'dish_item', 'variant',
                                            'modifier_item', '_ref_baseline', '_ref_live', '_ref_key') if k in hdr}
            by_key = {_s(r[ix['_ref_key']]): r for r in rows[hi + 1:]
                      if '_ref_key' in ix and ix['_ref_key'] < len(r) and _s(r[ix['_ref_key']])}
            for r in rows[hi + 1:]:
                g = lambda k: (_s(r[ix[k]]) if k in ix and ix[k] < len(r) else '')
                key = (g('dish_group'), g('dish_item'), g('variant'), g('modifier_item'))
                if not any(key):
                    continue
                hid = by_key.get('|'.join(key), r)
                price = r[ix['out_unit_price']] if ix['out_unit_price'] < len(r) else None
                base = hid[ix['_ref_baseline']] if '_ref_baseline' in ix and ix['_ref_baseline'] < len(hid) else None
                was = hid[ix['_ref_live']] if '_ref_live' in ix and ix['_ref_live'] < len(hid) else None
                if _s(price) == '':
                    if _price(base) is not None:
                        out[key]['mr_cleared'] = True
                    continue
                if _price(base) is None or not _same(price, base):
                    out[key]['mr'].append(('edit', _typed(price)))
                elif _price(was) is not None and not _same(base, was):
                    out[key]['mr'].append(('part1', _price(price)))
                else:
                    out[key]['mr'].append(('', _price(price)))
    rows = _rows(wb, wbc, FS_TAB)
    if rows:
        def table_rows(hi):
            res = []
            for ri in range(hi + 1, len(rows)):
                r = rows[ri]
                if r and isinstance(r[0], str) and r[0].strip().startswith(FS_STOPS):
                    break
                if r and any(_s(v) for v in r):
                    res.append(ri)
            return res

        for ti, r0 in enumerate(rows):
            title = _s(r0[0]) if r0 else ''
            if not title.startswith(FS_TABLES + (FS_FULL,)) or ti + 1 >= len(rows):
                continue
            hdr = [_s(c) for c in rows[ti + 1]]
            col = {}
            for j, h in enumerate(hdr):
                if h:
                    col.setdefault(h, j)
            if 'Dish' not in col or '_ref_key' not in col:
                continue
            absolute = title.startswith('ABSOLUTE PRICE')
            full = title.startswith(FS_FULL)
            prefix = '_full:' if full else '_ref:'
            names = {h[len(prefix):]: j for h, j in col.items() if h.startswith(prefix)}
            shared = next((json.loads(h[len('_mods:'):]) for h in col if h.startswith('_mods:')), {})
            plain_col = next((j for h, j in col.items() if h.startswith('Plain')), None)
            data = table_rows(ti + 1)
            by_key = {_s(rows[ri][col['_ref_key']]): rows[ri] for ri in data
                      if col['_ref_key'] < len(rows[ri]) and _s(rows[ri][col['_ref_key']])}
            for ri in data:
                r = rows[ri]
                dish = _s(r[col['Dish']])
                size = _s(r[col['Size']]) if 'Size' in col else ''
                hid = by_key.get(f'{dish}|{size}')
                if not dish or hid is None:
                    continue
                anchor = _s(hid[col['_ref_anchor']]) if '_ref_anchor' in col and col['_ref_anchor'] < len(hid) else ''
                for nm, hj in names.items():
                    vis = plain_col if nm == 'Plain' else col.get(nm)
                    if vis is None or vis >= len(r):
                        continue
                    if nm == 'Plain' and not (absolute or (full and anchor)):
                        continue        # the Plain of a difference-priced dish is its Dish Item price
                    v, ref = r[vis], (hid[hj] if hj < len(hid) else None)
                    mods = [anchor] if nm == 'Plain' else (shared.get(nm) or [nm])
                    if _s(v) == '':
                        if not full and _price(ref) is not None:
                            for m in mods:
                                out[('', dish, size, m)]['fs_cleared'] = True
                        continue
                    for m in mods:
                        key = ('', dish, size, m)
                        if full:
                            if not _same(v, ref):
                                out[key]['full'] = True
                            continue
                        if _s(ref) in FS_MARKERS:
                            out[key]['fs'].append(('edit', INVALID))
                            continue
                        lj = col.get(f'_live:{nm}')
                        was = hid[lj] if lj is not None and lj < len(hid) else None
                        if not _same(v, ref):
                            out[key]['fs'].append(('edit', _typed(v)))
                        elif _price(was) is not None and not _same(ref, was):
                            out[key]['fs'].append(('part1', _price(v)))
    return out, has_mr


# ── what Part 2 said about what it did not apply ────────────────────────────

class _Reason(str):
    """A reason on record, with what it is about: kind 'invalid' (this value was
    refused) or 'cleared' (a cell was emptied) — those explain a held size, never
    a VALID edit of the same item that did not land (2026-11-18)."""
    kind, value = '', None


def _r(text, kind='', value=None):
    r = _Reason(text)
    r.kind, r.value = kind, value
    return r


def reported(summary):
    """{(scope, name, size): [reason]} from part2_summary.json; scope =
    'dish' / 'mod' / 'code' / 'rule'. size '*' = the whole item."""
    rep = defaultdict(list)
    a5 = summary.get('action5') or {}
    mr = summary.get('modifier_rule') or {}
    req = summary.get('specialist_requests') or {}

    def scope_of(tab):
        return {'Dish Item': 'dish', 'Modifier Summary': 'mod', CODE_TAB: 'code',
                DATA_TAB: 'data'}.get(tab or 'Dish Item', 'dish')

    def strip_mod(name):
        name = _s(name)
        return (name[:-len(' (modifier)')], 'mod') if name.endswith(' (modifier)') else (name, None)

    for c in (a5.get('ignored_input') or {}).get('cells', []):
        rep[(scope_of(c.get('tab')), _s(c.get('name')), _s(c.get('variant')))].append(
            _r('not a valid price / code: ' + _s(c.get('why'))[:70], 'invalid', c.get('value')))
    for c in (a5.get('absolute_guard') or {}).get('cells', []):
        n, sc = strip_mod(c.get('dish'))
        rep[(sc or 'dish', n, _s(c.get('variant')))].append('held by the ABSOLUTE guard (G11)')
    for c in (a5.get('duplicates') or {}).get('conflicts', []):
        rep[(scope_of(c.get('tab')), _s(c.get('name')), _s(c.get('variant')))].append(
            'conflict: edited to different values in two rows')
    for c in a5.get('new_cell_drift') or []:
        n, sc = strip_mod(c.get('dish'))
        rep[(sc or 'dish', n, _s(c.get('variant')))].append('drift: the live cell changed since Part 1')
    for c in (a5.get('removed') or {}).get('x_on_empty_cell_ignored', []):
        n, sc = strip_mod(c.get('dish'))
        rep[('code' if c.get('what') == 'code' else (sc or 'dish'), n, _s(c.get('variant')))].append(
            'x on a cell with nothing to remove')
    for n in (a5.get('drift') or {}).get('dish_price', []):
        rep[('dish', _s(n), '*')].append('drift: the dish is not in the live menu under that name')
        rep[('code', _s(n), '*')].append('drift: the dish is not in the live menu under that name')
    for n in (a5.get('drift') or {}).get('modifier', []):
        rep[('mod', _s(n), '*')].append('drift: the modifier is not in the live menu under that name')
    for c in ((a5.get('codes') or {}).get('drift') or {}).get('items', []):
        rep[('code', _s(c.get('dish')), _s(c.get('variant')))].append('code drift: changed in wsheet since Part 1')
    for u in (req.get('unread_rows') or {}).get('rows', []):
        rep[(scope_of(u.get('tab')), _s(u.get('name')), '*')].append('a row Part 1 did not make (renamed / added)')
    for c in (a5.get('cleared_cells') or {}).get('cells', []):
        rep[(scope_of(c.get('tab')), _s(c.get('name')), _s(c.get('variant')))].append(
            _r('the cell was emptied', 'cleared'))

    def rkey(t):
        return ('rule', (_s(t.get('dish_group')), _s(t.get('dish')), _s(t.get('variant')), _s(t.get('modifier'))), '')
    for t in mr.get('ignored_input', []):
        rep[rkey(t)].append(_r('not a valid price: ' + _s(t.get('why'))[:70], 'invalid', t.get('value')))
    for t in mr.get('tab_conflicts', []):
        rep[rkey(t)].append('edited differently on the Modifier Rule and Fried Specialty tabs')
    for t in mr.get('held', []):
        rep[rkey(t)].append('held (G11): ' + _s(t.get('why'))[:60])
    for t in mr.get('no_live_price', []):
        rep[rkey(t)].append('the live rule has no price (a gate / disabled rule)')
    for t in mr.get('cleared_cells', []):
        rep[rkey(t)].append(_r('the cell was emptied', 'cleared'))
    for t in (mr.get('drift') or {}).get('triples', []):
        rep[rkey(t)].append('drift: no such rule in the live menu')
    na = mr.get('not_applied') or {}
    for t in na.get('ambiguous', []) + na.get('group_level_unkeyed', []):
        rep[rkey(t)].append('matches several live rules / no dish group')
    return rep


# ── the check ────────────────────────────────────────────────────────────────

def _fmt(w):
    if w is None:
        return 'nothing'
    if w == REMOVED:
        return 'removed (x)'
    if w == INVALID:
        return 'not a price'
    return f'{w:.2f}' if isinstance(w, float) else str(w)


def run(report, before_path, after_path, summary):
    tabs = ('dish_item', 'modifier_item', 'modifier_rule')
    before, after = load_tabs(before_path, tabs), load_tabs(after_path, tabs)
    missing = [t for t in ('dish_item', 'modifier_item') if t not in before or t not in after]
    if missing:
        print(f"ERROR: tab(s) {', '.join(missing)} not found in the before / after menu.")
        sys.exit(2)
    wb = load_workbook(report)
    wbc = load_workbook(report, read_only=True, data_only=True)
    rep = reported(summary)
    res = {'applied': 0, 'already': 0, 'not_applied_reported': 0, 'silent': 0, 'silent_lines': [],
           'unasked': 0, 'unasked_lines': [], 'by_reason': defaultdict(int), 'instructions': 0}
    asked = {'dish': {}, 'mod': {}, 'code': {}, 'rule': {}}     # the values each instruction may leave in <after>

    def why(scope, name, size):
        return rep.get((scope, name, size), []) + rep.get((scope, name, '*'), [])

    def is_(scope, cell, w):
        """Does the menu cell hold what the instruction w asks for?"""
        if w == REMOVED:
            return _s(cell) == ''
        if scope == 'code':
            return _code(cell) == w
        return isinstance(w, float) and _price(cell) is not None and abs(_price(cell) - w) < 0.005

    def judge(scope, label, accept, b, a, name, size, where):
        """accept = the values the report asks for: one (a plain instruction),
        several (typed differently on two copies / tabs), or none (not a price,
        an emptied cell: the price is held). Applied = <after> holds one of
        them. Anything else — not applied, or one of several picked — needs a
        reason in part2_summary.json."""
        res['instructions'] += 1
        asked[scope][(name, size) if scope != 'rule' else name] = set(accept)
        hit = next((w for w in accept if is_(scope, a, w)), None)
        reasons = why(scope, name, size)
        if accept:
            # a VALID value was asked for: a cell emptied, or another value refused, on
            # another copy / tab of the item does not explain why this one did not land
            def about(r):
                k = getattr(r, 'kind', '')
                if k == 'cleared':
                    return False
                if k == 'invalid':
                    v = getattr(r, 'value', None)
                    return any((_s(v).lower() == 'x') if w == REMOVED else
                               (_code(v) == w) if scope == 'code' else
                               (isinstance(w, float) and _price(v) is not None and abs(_price(v) - w) < 0.005)
                               for w in accept)
                return True
            reasons = [r for r in reasons if about(r)]
        if hit is not None and len(accept) == 1:
            res['applied' if _s(a) != _s(b) else 'already'] += 1
            return
        if hit is not None and _s(a) != _s(b):
            # two different values were typed and one of them was written: fine
            # when the other was refused by a guard (said so), never when the
            # two were reported as a conflict — a conflict writes nothing
            if reasons and not all(r.startswith(('conflict', 'edited differently')) for r in reasons):
                res['applied'] += 1
                return
        elif reasons:
            res['not_applied_reported'] += 1
            res['by_reason'][reasons[0].split(':')[0]] += 1
            return
        res['silent'] += 1
        asks = ('two different values (' + ', '.join(_fmt(w) for w in accept) + ')' if len(accept) > 1 else
                _fmt(next(iter(accept))) if accept else 'nothing usable (not a price, or an emptied cell)')
        res['silent_lines'].append(
            f"{label} — the report asks for {asks} ({where}); the menu had {_s(b) or 'nothing'} and now has "
            f"{_s(a) or 'nothing'}; nothing says why")

    # Dish Item / Modifier Summary
    for scope, tab, name_hdr, raw_tab, raw_name, with_sys in (
            ('dish', 'Dish Item', 'Dish Name:Primary', 'dish_item', 'dish_item', True),
            ('mod', 'Modifier Summary', 'Modifier Item', 'modifier_item', 'modifier_item', False)):
        ins = grid_instructions(wb, wbc, tab, name_hdr, with_sys)
        if ins is None or (tab == 'Dish Item' and not any(
                _s(c.value).startswith('_ref_sys_') for c in wb['Dish Item'][1])):
            if tab == 'Dish Item':
                print("CANNOT CHECK: this report has no hidden baselines / system-price mirror on Dish Item "
                      "(_ref_, _ref_sys_ columns) — it was made by a Part 1 older than v4.4 (cont. 3), or "
                      "saved by an app that dropped them. Without them this check cannot tell what the report "
                      "asks for. Tell the user the check did not run; prefer a report made with the current "
                      "Part 1.")
                sys.exit(2)
            if tab in wb.sheetnames:
                print(f"CANNOT CHECK: the {tab} tab has no hidden baselines (_ref_ columns) — saved by an app "
                      f"that dropped them? Without them this check cannot tell what was typed there. Tell the "
                      f"user the check did not run.")
                sys.exit(2)
            ins = {}                        # no such tab: nothing asked — but nothing may change either
        lb, _ = live_items(before, raw_tab, raw_name, 'unit_price')
        la, _ = live_items(after, raw_tab, raw_name, 'unit_price')
        for (name, size), x in sorted(ins.items()):
            b = lb[name][0].get(size, '') if name in lb else ''
            a = la[name][0].get(size, '') if name in la else ''
            valid = [e for e in dict.fromkeys(x['edits']) if e != INVALID]
            if valid:
                accept = valid              # an edited copy wins (two different edits: a conflict)
            elif x['edits'] or x['cleared']:
                accept = []                 # not a price / emptied: the size is held
            else:
                # untouched copies: Part 1's price(s) — one already live is no instruction
                moves = sorted({p for p in x['part1'] if p is not None
                                and (_price(b) is None or abs(p - _price(b)) > 0.005)})
                if not moves:
                    asked[scope][(name, size)] = {p for p in x['part1'] if p is not None}
                    res['instructions'] += 1
                    res['already'] += 1
                    continue
                accept = moves
            judge(scope, f"{tab}: {name} [{size}]", accept, b, a, name, size,
                  f"row {', '.join(str(r) for r in x['rows'][:3])}")
        # the other way round: nothing changed that was not asked for
        for name in set(lb) | set(la):
            rb, ra = lb.get(name, []), la.get(name, [])
            for k in range(max(len(rb), len(ra))):
                cb = rb[k] if k < len(rb) else {}
                ca = ra[k] if k < len(ra) else {}
                for size in set(cb) | set(ca):
                    if _s(cb.get(size)) == _s(ca.get(size)):
                        continue
                    want = asked[scope].get((name, size)) if k == 0 else None
                    if want is None or not any(is_(scope, ca.get(size), w) for w in want):
                        res['unasked'] += 1
                        res['unasked_lines'].append(
                            f"{raw_tab}: {name} [{size}] changed {_s(cb.get(size)) or 'nothing'} → "
                            f"{_s(ca.get(size)) or 'nothing'}"
                            + (' (a second row with that name)' if k else '') + ' — the report does not ask for it')

    # Every OTHER cell of the tabs Part 2 patches must be as it was: Part 2 changes
    # prices and dish codes only (to-tsv writes back any cell of these tabs that
    # differs — an availability kind, a flag, a name, a deleted row would go too).
    n_other = 0
    for t in tabs:
        rb_, ra_ = before.get(t) or [], after.get(t) or []

        def core(rows_):
            n = len(rows_)
            while n and all(_s(c) == '' for c in rows_[n - 1]):
                n -= 1
            return rows_[:n]
        rb_, ra_ = core(rb_), core(ra_)
        if len(rb_) < 3:
            continue
        paths, hdr_ = [_s(c) for c in rb_[1]], [_s(c) for c in rb_[2]]
        covered = {j for j, pth in enumerate(paths)
                   if ('unit_price' in pth.lower() or 'unit_code' in pth.lower()) and t != 'modifier_rule'}
        if t == 'modifier_rule':
            covered = {j for j, h in enumerate(hdr_) if h == 'out_unit_price'}
        if len(rb_) != len(ra_):
            n_other += 1
            res['unasked_lines'].append(f"{t}: {len(rb_) - 3} data rows before, {len(ra_) - 3} after — rows were "
                                        f"added or removed (Part 2 never adds or removes a row)")
        for i in range(min(len(rb_), len(ra_))):
            cb_, ca_ = rb_[i], ra_[i]
            for j in range(max(len(cb_), len(ca_))):
                if i >= 3 and j in covered:
                    continue                # prices / codes: judged above, cell by cell
                vb_ = cb_[j] if j < len(cb_) else ''
                va_ = ca_[j] if j < len(ca_) else ''
                if _s(vb_) != _s(va_):
                    n_other += 1
                    if n_other <= 40:
                        res['unasked_lines'].append(
                            f"{t} row {i + 1} column '{hdr_[j] if j < len(hdr_) else j + 1}' changed "
                            f"'{_s(vb_)[:40]}' → '{_s(va_)[:40]}' — Part 2 changes prices and dish codes only")
    res['unasked'] += n_other
    if n_other > 40:
        res['unasked_lines'].append(f"… and {n_other - 40} more cells that are not prices / codes")

    # The raw 'Modifier' tab: a cell changed there is never applied (Part 2 reads
    # Modifier Summary) — so it has to be on record as such, cell by cell.
    for name, size, val, ri in data_tab_changes(wb, wbc):
        res['instructions'] += 1
        if rep.get(('data', name, size)):
            res['not_applied_reported'] += 1
            res['by_reason']["changed on the 'Modifier' tab (not read)"] += 1
        else:
            res['silent'] += 1
            res['silent_lines'].append(
                f"{DATA_TAB} tab: {name} [{size}] — row {ri} now holds {_s(val) or 'nothing'}, which is not what "
                f"Part 1 wrote there; Part 2 does not read that tab, and nothing says so")

    # The Price Rules tab: a cell changed there is never applied (reference) — on record, cell by cell
    typed = {(_s(t.get('rule')), _s(t.get('column')))
             for t in ((summary.get('specialist_requests') or {}).get('rules_tab_typed') or {}).get('cells', [])}
    for num, h, now, ri in rules_tab_changes(wb, wbc):
        res['instructions'] += 1
        if (num, h) in typed:
            res['not_applied_reported'] += 1
            res['by_reason']['typed on the Price Rules tab (reference, not read)'] += 1
        else:
            res['silent'] += 1
            res['silent_lines'].append(
                f"{RULES_TAB} tab: rule #{num} [{h}] — row {ri} now holds {_s(now) or 'nothing'}, which is not what "
                f"Part 1 wrote there; Part 2 does not apply that tab, and nothing says so")

    # Dish codes
    ins = code_instructions(wb, wbc)
    lb, _ = live_items(before, 'dish_item', 'dish_item', 'unit_code')
    la, _ = live_items(after, 'dish_item', 'dish_item', 'unit_code')
    for (name, size), x in sorted((ins or {}).items()):
        b = _code(lb[name][0].get(size, '')) if name in lb else ''
        a = _code(la[name][0].get(size, '')) if name in la else ''
        accept = [e for e in dict.fromkeys(x['edits']) if e != INVALID]
        judge('code', f"Dish Code: {name} [{size}]", accept, b, a, name, size, f"row {x['rows'][0]}")
    for name in set(lb) | set(la):
        rb, ra = lb.get(name, []), la.get(name, [])
        for k in range(max(len(rb), len(ra))):
            cb = rb[k] if k < len(rb) else {}
            ca = ra[k] if k < len(ra) else {}
            for size in set(cb) | set(ca):
                if _code(cb.get(size)) == _code(ca.get(size)):
                    continue
                want = asked['code'].get((name, size)) if k == 0 else None
                if want is None or not any(is_('code', ca.get(size), w) for w in want):
                    res['unasked'] += 1
                    res['unasked_lines'].append(f"dish_item code: {name} [{size}] changed "
                                                f"{_code(cb.get(size)) or 'nothing'} → {_code(ca.get(size)) or 'nothing'}"
                                                f" — the report does not ask for it")

    # Modifier Rule / Fried Specialty
    rins, has_mr = rule_instructions(wb, wbc)
    rb, ra = live_rules(before), live_rules(after)
    for key, x in sorted(rins.items()):
        mr_edit = [w for k, w in x['mr'] if k == 'edit']
        mr_p1 = [w for k, w in x['mr'] if k == 'part1']
        fs_edit = [w for k, w in x['fs'] if k == 'edit']
        fs_p1 = [w for k, w in x['fs'] if k == 'part1']
        label = (f"Modifier Rule / Fried Specialty: {key[1] or key[0] + ' (group)'} [{key[2] or 'every size'}] "
                 f"{key[3] or '(any modifier)'}")
        b, a = rb.get(key, []), ra.get(key, [])
        valid = [w for w in dict.fromkeys(mr_edit + fs_edit) if isinstance(w, float)]
        refused = (any(not isinstance(w, float) for w in mr_edit + fs_edit) or x['full'] or x['fs_cleared']
                   or x['mr_cleared'])
        if valid:
            accept = valid                  # typed on either tab (differently on both: a conflict)
        elif refused:
            accept = []                     # refused / emptied: the rule is held
        elif mr_p1 or (fs_p1 and (not has_mr or not (x['mr'] or x['mr_cleared']))):
            # (no Modifier Rule row for it — the tab deleted, or its row deleted: the Fried
            # Specialty tab's Part 1 change is the instruction)
            accept = list(dict.fromkeys(mr_p1 or fs_p1))
        else:
            continue
        if len(a) > 1 or len(b) > 1:
            # several live rules share this key: Part 2 cannot place an edit —
            # unchanged is fine when said (or when nothing new was asked)
            res['instructions'] += 1
            asked['rule'][key] = {'*'}
            same = [_price(v) for v in a] == [_price(v) for v in b]
            if not same:
                res['applied'] += 1
            elif why('rule', key, ''):
                res['not_applied_reported'] += 1
                res['by_reason'][why('rule', key, '')[0].split(':')[0]] += 1
            elif not accept or all(w in [_price(v) for v in b] for w in accept):
                res['already'] += 1
            else:
                res['silent'] += 1
                res['silent_lines'].append(f"{label} — asks for {', '.join(_fmt(w) for w in accept)}; {len(b)} "
                                           f"live rules share this key, none changed, nothing says why")
            continue
        judge('rule', label, accept, b[0] if b else '', a[0] if a else '', key, '', 'the rule tabs')
    for key in set(rb) | set(ra):
        vb, va = rb.get(key, []), ra.get(key, [])
        if [_s(v) for v in vb] == [_s(v) for v in va]:
            continue
        want = asked['rule'].get(key)
        if want is None or ('*' not in want and not any(is_('rule', v, w) for v in va for w in want)):
            res['unasked'] += 1
            res['unasked_lines'].append(f"modifier_rule: {key} changed {vb} → {va} — the report does not ask for it")
    wb.close()
    wbc.close()
    res['by_reason'] = dict(res['by_reason'])
    return res


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('report', help='the specialist-edited Price Comparison Report (.xlsx)')
    ap.add_argument('before', help='the raw Part 2 started from (.xlsx — bridge to-xlsx of the fresh fetch)')
    ap.add_argument('after', help='the TSV dir after to-tsv, or the final raw .xlsx')
    ap.add_argument('--dir', default=None, help='content dir holding part2_summary.json '
                                                '(default: <after> if it is a dir with one, else next to it)')
    args = ap.parse_args()
    for p in (args.report, args.before, args.after):
        if not os.path.exists(p):
            print(f"ERROR: {p} not found.")
            return 2
    cands = [args.dir] if args.dir else [args.after if os.path.isdir(args.after) else os.path.dirname(os.path.abspath(args.after)),
                                         os.path.dirname(os.path.abspath(args.after.rstrip('/'))), '.']
    sdir = next((d for d in cands if d and os.path.isfile(os.path.join(d, 'part2_summary.json'))), None)
    if sdir is None:
        print("ERROR: no part2_summary.json found — run action5 (and apply) first; this check reads what "
              "they reported.")
        return 2
    spath = os.path.join(sdir, 'part2_summary.json')
    with open(spath, encoding='utf-8') as f:
        summary = json.load(f)
    if 'action5' not in summary:
        print(f"ERROR: {spath} has no action5 result — run action5 first.")
        return 2

    try:
        res = run(args.report, args.before, args.after, summary)
    except (ValueError, KeyError, IndexError, TypeError) as e:
        print(f"CANNOT CHECK: the report's layout is not what this check knows ({type(e).__name__}: {e}) — a "
              f"renamed or deleted header? Tell the user the check did not run; do not stage without their OK.")
        return 2
    summary['check'] = res
    with open(spath, 'w', encoding='utf-8') as f:
        json.dump(summary, f, indent=2, default=str)

    bad = res['silent'] or res['unasked']
    print('=' * 60)
    print('  PART 2 CHECK — every change the report asks for, against the menu to be staged')
    print(f"  Instructions in the report (Part 1 changes + specialist edits): {res['instructions']}")
    print(f"    applied:                                  {res['applied']}")
    print(f"    already so in the live menu:              {res['already']}")
    print(f"    NOT applied — reported with its reason:   {res['not_applied_reported']}")
    for k, n in sorted(res['by_reason'].items()):
        print(f"        {n:4}  {k}")
    print(f"    NOT applied and NOT explained:            {res['silent']}")
    for ln in res['silent_lines'][:60]:
        print(f"      !! {ln}")
    print(f"  Cells changed that the report did not ask for: {res['unasked']}")
    for ln in res['unasked_lines'][:40]:
        print(f"      !! {ln}")
    if bad:
        print("  RESULT: !! NOT ACCOUNTED FOR — do NOT stage this draft. Show the list above to the "
              "specialist / maintainer.")
    else:
        print("  RESULT: OK — every change is in the menu to be staged, or listed with the reason it is not.")
    print(f"  Summary JSON: {spath} (key \"check\")")
    print('=' * 60)
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())
